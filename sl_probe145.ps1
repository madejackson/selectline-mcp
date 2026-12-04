$query = @"
SELECT @@VERSION AS v;
"@
$dbs = @('SL_MASERA', 'SL_MTK')
function Q($conn, $sql) {
  $cmd = $conn.CreateCommand(); $cmd.CommandText = $sql
  $da = New-Object System.Data.SqlClient.SqlDataAdapter $cmd
  $dt = New-Object System.Data.DataTable
  [void]$da.Fill($dt)
  return ,$dt
}
foreach ($db in $dbs) {
  "########## $db ##########"
  $cs = "Server=dc01\SELECTLINE;Database=$db;Integrated Security=True;TrustServerCertificate=True"
  $c = New-Object System.Data.SqlClient.SqlConnection $cs
  try { $c.Open() } catch { "  OPEN FAIL: $($_.Exception.Message)"; continue }
  "=== privileges ==="
  (Q $c "SELECT IS_SRVROLEMEMBER('sysadmin') AS sysadmin, IS_ROLEMEMBER('db_owner') AS db_owner, HAS_PERMS_BY_NAME(NULL,'DATABASE','CREATE PROCEDURE') AS can_create_proc, HAS_PERMS_BY_NAME(NULL,'DATABASE','CREATE VIEW') AS can_create_view, HAS_PERMS_BY_NAME(NULL,'DATABASE','EXECUTE') AS can_exec").Rows | ForEach-Object {
    "  sysadmin=$($_.sysadmin) db_owner=$($_.db_owner) create_proc=$($_.can_create_proc) create_view=$($_.can_create_view) exec=$($_.can_exec)"
  }
  "=== journal/CRM tables ==="
  $tabs = (Q $c "SELECT name FROM sys.tables WHERE name LIKE '%JOURNAL%' OR name LIKE '%CRM%' ORDER BY name").Rows | ForEach-Object { $_.name }
  $tabs | ForEach-Object { "  " + $_ }
  "=== CRM_ADRESSEN columns ==="
  (Q $c "SELECT COLUMN_NAME, DATA_TYPE FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME='CRM_ADRESSEN' ORDER BY ORDINAL_POSITION").Rows | ForEach-Object { "  " + $_.COLUMN_NAME + " " + $_.DATA_TYPE }
  $jt = $tabs | Where-Object { $_ -like '*JOURNAL*' } | Select-Object -First 1
  if ($jt) {
    "=== journal table '$jt' columns ==="
    (Q $c "SELECT COLUMN_NAME, DATA_TYPE FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME='$jt' ORDER BY ORDINAL_POSITION").Rows | ForEach-Object { "  " + $_.COLUMN_NAME + " " + $_.DATA_TYPE }
    "=== sample journal row ==="
    $dt = Q $c "SELECT TOP 1 * FROM $jt"
    $dt.Rows | ForEach-Object { foreach ($col in $dt.Columns) { "  " + $col.ColumnName + " = " + ("" + $_[$col.ColumnName]).Substring(0, [Math]::Min(60, ("" + $_[$col.ColumnName]).Length)) } }
  }
  "=== free-address counts ==="
  try {
    (Q $c "SELECT COUNT(*) AS n FROM CRM_ADRESSEN").Rows | ForEach-Object { "  CRM_ADRESSEN total=" + $_.n }
  } catch { "  count fail: $($_.Exception.Message)" }
  $c.Close()
}
"=== dotnet on nb03 (for Data API builder) ==="
dotnet --list-runtimes 2>&1 | Select-Object -First 6
