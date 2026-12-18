# ===================================================================================================
#                              FUNCTION: New_Tax_Store_Price_Batch
# ---------------------------------------------------------------------------------------------------
# Description:
#   VAT-inclusive store price recomputation. Stores whose total price already includes VAT only
#   carry the rate in TAX_DET / System.ini for display, so a rate change must also rescale the
#   stored prices: StorePrice = ROUND(current / OldRate * NewRate, 2). Emits the standard ADDRPL
#   batch (FINSTORE_BAT rows + HEADER_BAT header) inside one transaction, with the same guards as
#   the manual script: SYS_TAB single row, F902 counter under UPDLOCK/HOLDLOCK, numeric check,
#   batch-number collision check, taxable-only filter and existing-store-price exclusion.
#
# Parameters:
#   -Connection [SqlConnection]: open connection to the store SQL
#   -OldRate / -NewRate [decimal]: the rate conversion
#   -Ini [datetime]: store-price window start
#   -Fin [datetime]: window end; $null = open-ended
#   -Description [string]: batch description (<=50 chars)
#   -Source [string]: batch origin (store/terminal code, e.g. 006901)
#   -Target [string]: department (F1000); blank = most-used department
#   -Top [int]: 0 = all items, N = test batch with N items
#   -Preview [switch]: compute and return the impact without creating anything
#
# Returns:
#   [pscustomobject]@{ Count; Batch; Sample; Preview } - throws on guard failure.
# ===================================================================================================

function New_Tax_Store_Price_Batch
{
	param (
		[Parameter(Mandatory = $true)]
		[System.Data.SqlClient.SqlConnection]$Connection,
		[Parameter(Mandatory = $true)]
		[decimal]$OldRate,
		[Parameter(Mandatory = $true)]
		[decimal]$NewRate,
		[Parameter(Mandatory = $true)]
		[datetime]$Ini,
		[datetime]$Fin = $null,
		[Parameter(Mandatory = $true)]
		[string]$Description,
		[Parameter(Mandatory = $true)]
		[string]$Source,
		[string]$Target = '',
		[int]$Top = 0,
		[switch]$Preview
	)

	$ErrorActionPreference = 'Stop'
	if ($OldRate -eq 0) { throw 'Old rate cannot be zero.' }
	if ($Description.Length -gt 50) { $Description = $Description.Substring(0, 50) }

	$sql = @'
SET NOCOUNT ON;
IF OBJECT_ID('tempdb..#Items') IS NOT NULL DROP TABLE #Items;
IF (SELECT COUNT(*) FROM SYS_TAB) <> 1 BEGIN RAISERROR('SYS_TAB no tiene exactamente 1 fila. Abortado.',16,1); RETURN; END;
IF @Target IS NULL OR @Target = '' SELECT TOP 1 @Target = F1000 FROM PRICE_TAB GROUP BY F1000 ORDER BY COUNT(*) DESC;
SELECT TOP (CASE WHEN @Top > 0 THEN @Top ELSE 2147483647 END)
       p.F01, p.F1000, p.F126, p.F1007 AS PrecioActual,
       CAST(ROUND(p.F1007 / @OldRate * @NewRate, 2) AS decimal(12,2)) AS StorePrice,
       ISNULL(p.F1006, 1) AS Qty
INTO #Items
FROM PRICE_TAB p
JOIN POS_TAB s ON s.F01 = p.F01 AND s.F1000 = p.F1000
WHERE p.F1007 > 0
  AND (@Target IS NULL OR p.F1000 = @Target)
  AND NOT (ISNULL(p.F1133, 0) > 0 AND p.F1217 >= @Ini)
  AND ( (ISNULL(s.F106,0) = 0 AND s.F81 = 1)
     OR (s.F106 = 1 AND EXISTS (SELECT 1 FROM SDP_TAB d WHERE d.F04 = s.F04 AND d.F81 = 1)) )
ORDER BY p.F01;
DECLARE @Cnt int = (SELECT COUNT(*) FROM #Items);
SELECT 'VISTA PREVIA' AS Modo, @Source AS Source_, @Target AS Target_, @Cnt AS Items,
       @Top AS Top_, @Run AS Run_, (SELECT F902 FROM SYS_TAB) AS SYS_TAB_F902_actual;
SELECT TOP 20 * FROM #Items ORDER BY F01;
IF @Run = 0 RETURN;
IF @Cnt = 0 BEGIN RAISERROR('No hay items para el batch.',16,1); RETURN; END;
DECLARE @cur varchar(20), @next varchar(20), @Batch varchar(8);
BEGIN TRY
  BEGIN TRANSACTION;
  SELECT @cur = F902 FROM SYS_TAB WITH (UPDLOCK, HOLDLOCK);
  IF @cur IS NULL OR ISNUMERIC(@cur) = 0 OR @cur LIKE '%[^0-9]%' RAISERROR('SYS_TAB.F902 no es numerico. Abortado.',16,1);
  SET @next = CAST(CAST(@cur AS int) + 1 AS varchar(20));
  IF LEN(@cur) > LEN(@next) SET @next = RIGHT(REPLICATE('0',LEN(@cur)) + @next, LEN(@cur));
  UPDATE SYS_TAB SET F902 = @next WHERE F902 = @cur;
  IF @@ROWCOUNT <> 1 RAISERROR('No se pudo incrementar SYS_TAB.F902. Abortado.',16,1);
  SET @Batch = RIGHT('00000000' + @next, 8);
  IF EXISTS (SELECT 1 FROM HEADER_BAT   WHERE F902 = @Batch)
  OR EXISTS (SELECT 1 FROM HEADER_DCT   WHERE F902 = @Batch)
  OR EXISTS (SELECT 1 FROM FINSTORE_BAT WHERE F902 = @Batch)
     RAISERROR('El numero de batch ya existe. Abortado.',16,1);
  INSERT INTO FINSTORE_BAT (F01,F902,F1000,F126,F1001,F1133,F1134,F1194,F1195,F1216,F1217)
  SELECT F01,@Batch,F1000,F126,1,StorePrice,Qty,'1','1',@Ini,@Fin FROM #Items;
  INSERT INTO HEADER_BAT (F901,F902,F903,F904,F907,F908,F909,F910,F911,F912,F913,F915,F916,F1000)
  VALUES ('HM',@Batch,@Source,'901',@Fin,'2359',@Ini,'0000',CAST(CAST(GETDATE() AS date) AS datetime),'ADDRPL',@Desc,CAST(@Cnt AS varchar(30)),'BAT_EXE',@Target);
  COMMIT TRANSACTION;
  SELECT 'BATCH CREADO' AS Resultado, @Batch AS Batch, @Cnt AS Items;
END TRY
BEGIN CATCH
  IF @@TRANCOUNT > 0 ROLLBACK TRANSACTION;
  SELECT 'ERROR' AS Resultado, ERROR_NUMBER() AS Err, ERROR_MESSAGE() AS Msg, 0 AS Batch, 0 AS Items;
END CATCH;
'@

	$cmd = $Connection.CreateCommand()
	try
	{
		$cmd.CommandTimeout = 60
		$cmd.CommandText = $sql
		$null = $cmd.Parameters.AddWithValue('@Run', [bool](-not $Preview))
		$null = $cmd.Parameters.AddWithValue('@Top', $Top)
		$null = $cmd.Parameters.AddWithValue('@Source', $Source)
		$null = $cmd.Parameters.AddWithValue('@Target', $(if ([string]::IsNullOrWhiteSpace($Target)) { [DBNull]::Value } else { $Target }))
		$null = $cmd.Parameters.AddWithValue('@Desc', $Description)
		$null = $cmd.Parameters.AddWithValue('@Ini', $Ini)
		$null = $cmd.Parameters.AddWithValue('@Fin', $(if ($Fin) { $Fin } else { [DBNull]::Value }))
		$null = $cmd.Parameters.AddWithValue('@OldRate', $OldRate)
		$null = $cmd.Parameters.AddWithValue('@NewRate', $NewRate)
		$ds = New-Object System.Data.DataSet
		$adapter = New-Object System.Data.SqlClient.SqlDataAdapter $cmd
		$null = $adapter.Fill($ds)
	}
	finally { $cmd.Dispose() }

	$sample = ''
	if ($ds.Tables.Count -ge 2 -and $ds.Tables[1].Rows.Count)
	{
		$r = $ds.Tables[1].Rows[0]
		$sample = "$($r.F01)/$($r.F126): $($r.PrecioActual) -> $($r.StorePrice)"
	}
	$count = 0
	if ($ds.Tables.Count -ge 1 -and $ds.Tables[0].Rows.Count) { $count = [int]$ds.Tables[0].Rows[0].Items }
	$last = $ds.Tables[$ds.Tables.Count - 1]
	$batch = ''
	if (-not $Preview -and $last.Columns.Contains('Resultado'))
	{
		$lr = $last.Rows[0]
		if ([string]$lr.Resultado -eq 'ERROR') { throw "Price batch aborted: $($lr.Msg)" }
		$batch = [string]$lr.Batch
		$count = [int]$lr.Items
	}
	return [pscustomobject]@{ Count = $count; Batch = $batch; Sample = $sample; Preview = [bool]$Preview }
}