<#
.SYNOPSIS
  Backup a SQL Server DB from one server and restore to another,
  then update LeasewaveRepository connection string in all
  \Lw.LessorPortal\ConnectionStrings.config files under the repo.

.PARAMETER BackupFromServer
  Source SQL instance (e.g., LWPRODDB-002)

.PARAMETER BackupFromDBName
  Source database name (e.g., ConsolidatedPayoff)

.PARAMETER BackupToServer
  Destination SQL instance

.PARAMETER BackupToDBName
  Destination database name

.PARAMETER BackupShare
  UNC share accessible by BOTH SQL Servers for .bak file.
  Example: \\fileserver\sqlbackups

.PARAMETER TargetDataDir
  Destination data directory for .mdf/.ldf (optional).
  If not supplied, SQL Server default locations are used.

.PARAMETER SourceUseSqlAuth / TargetUseSqlAuth
  If set, uses -SourceUser/-SourcePassword (or Target...) instead of Windows auth.

.PARAMETER ConfigRoot
  Root folder to search for \Lw.LessorPortal\ConnectionStrings.config.
  Default: auto-detect by walking up from script folder to find a .sln or .git.

.PARAMETER IsForRegression
  If set, the script will skip the backup step and use an existing quadrant backup from the current or previous run folders.
  Requires -Quadrant to be specified.

.PARAMETER Quadrant
  Specifies the quadrant (S1, S2, G1, G2) to be used when -IsForRegression is true.
#>

[CmdletBinding()]
param(
  [Parameter(Mandatory=$true)] [string] $BackupFromServer,
  [Parameter(Mandatory=$true)] [string] $BackupFromDBName,
  [Parameter(Mandatory=$true)] [string] $BackupToServer,
  [Parameter(Mandatory=$true)] [string] $BackupToDBName,

  # IMPORTANT: Local paths won't work for remote SQL backup/restore unless the SQL Server service can access it.
  # Use a UNC share accessible from both servers.
  [Parameter(Mandatory=$true)] [string] $BackupShare,

  [string] $TargetDataDir,

  [switch] $SourceUseSqlAuth,
  [string] $SourceUser,
  [string] $SourcePassword,

  [switch] $TargetUseSqlAuth,
  [string] $TargetUser,
  [string] $TargetPassword,

  [string] $ConfigRoot,
  [string] $IsServer = "false",
  [string] $IsForRegression = "false",
  [string] $Quadrant,

  # Optional override. If not supplied, credentials are chosen from IsServer.
  [string] $ForcedSqlUser,
  [string] $ForcedSqlPassword
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

function Convert-ToBooleanStrict {
  param(
    [Parameter(Mandatory=$true)][string] $Value,
    [Parameter(Mandatory=$true)][string] $ParamName
  )

  switch -Regex (($Value | Out-String).Trim().ToLowerInvariant()) {
    '^(1|true|yes|y)$' { return $true }
    '^(0|false|no|n)$' { return $false }
    default { throw "Invalid -$ParamName value [$Value]. Use true/false or 1/0." }
  }
}

$isServerBool = Convert-ToBooleanStrict -Value $IsServer -ParamName "IsServer"
$isForRegressionBool = Convert-ToBooleanStrict -Value $IsForRegression -ParamName "IsForRegression"

if ($isForRegressionBool) {
  if ([string]::IsNullOrWhiteSpace($Quadrant)) {
    throw "-Quadrant is required when -IsForRegression is true. Allowed values: S1, S2, G1, G2."
  }

  $quadrantUpper = $Quadrant.Trim().ToUpperInvariant()
  if (@("S1", "S2", "G1", "G2") -notcontains $quadrantUpper) {
    throw "Invalid -Quadrant value [$Quadrant]. Allowed values: S1, S2, G1, G2."
  }

  $Quadrant = $quadrantUpper
}

if ([string]::IsNullOrWhiteSpace($ForcedSqlUser)) {
  $ForcedSqlUser = if ($isServerBool) { "sa" } else { "sa" }
}
if ([string]::IsNullOrWhiteSpace($ForcedSqlPassword)) {
  $ForcedSqlPassword = if ($isServerBool) { "password-1" } else { "password-1" }
}

function Write-Info($msg)  { Write-Host "[INFO ] $msg" -ForegroundColor Cyan }
function Write-Warn($msg)  { Write-Host "[WARN ] $msg" -ForegroundColor Yellow }
function Write-Err ($msg)  { Write-Host "[ERROR] $msg" -ForegroundColor Red }

Write-Warn "=============================================================================="
Write-Warn "Task         : Database Back and Restore"
Write-Warn "Description  : Get Database from a Server/Path. Supports External Tools from Visual Studio, with one Click."
Write-Warn "Version      : 1.0.0"
Write-Warn "Author       : Sarath S"
Write-Warn "Help         : [More Information](https://github.com/odessa-saraths/VS-DB_Backup_Tool/tree/main)"
Write-Warn "=============================================================================="

function Get-RepoRoot([string]$start) {
  $dir = Resolve-Path $start
  while ($true) {
    if (Get-ChildItem -LiteralPath $dir -Filter "*.sln" -File -ErrorAction SilentlyContinue) { return $dir.Path }
    if (Test-Path (Join-Path $dir ".git")) { return $dir.Path }
    $parent = Split-Path $dir -Parent
    if ([string]::IsNullOrWhiteSpace($parent) -or $parent -eq $dir) { return (Resolve-Path $start).Path }
    $dir = $parent
  }
}

function New-SqlConnectionString {
  param(
    [Parameter(Mandatory=$true)][string] $Server,
    [switch] $UseSqlAuth,
    [string] $User,
    [string] $Password
  )

  if ($UseSqlAuth) {
    if ([string]::IsNullOrWhiteSpace($User) -or [string]::IsNullOrWhiteSpace($Password)) {
      throw "SQL Auth requested but user/password not provided for server $Server"
    }
    return "Server=$Server;User ID=$User;Password=$Password;TrustServerCertificate=True;Encrypt=False;"
  } else {
    return "Server=$Server;Integrated Security=True;TrustServerCertificate=True;Encrypt=False;"
  }
}

function Invoke-Tsql {
  param(
    [Parameter(Mandatory=$true)][string] $Server,
    [Parameter(Mandatory=$true)][string] $Query,
    [switch] $UseSqlAuth,
    [string] $User,
    [string] $Password,
    [string] $Database = "master"
  )

  $connStr = New-SqlConnectionString -Server $Server -UseSqlAuth:$UseSqlAuth -User $User -Password $Password
  $connStr = $connStr + "Database=$Database;"

  $conn = New-Object System.Data.SqlClient.SqlConnection $connStr
  try {
    $conn.Open()
    $cmd = $conn.CreateCommand()
    $cmd.CommandTimeout = 0
    $cmd.CommandText = $Query

    $da = New-Object System.Data.SqlClient.SqlDataAdapter $cmd
    $dt = New-Object System.Data.DataTable
    [void]$da.Fill($dt)
    Write-Output -NoEnumerate $dt
  }
  finally {
    if ($conn.State -eq "Open") { $conn.Close() }
    $conn.Dispose()
  }
}

function Get-RestoreFileList {
  param(
    [string] $Server,
    [string] $BakPath,
    [switch] $UseSqlAuth,
    [string] $User,
    [string] $Password
  )

  $q = "RESTORE FILELISTONLY FROM DISK = N'$BakPath';"
  Invoke-Tsql -Server $Server -Query $q -UseSqlAuth:$UseSqlAuth -User $User -Password $Password
}

function Ensure-UNC([string]$path) {
  if ($path -notmatch "^[\\]{2}") {
    throw "BackupShare must be a UNC path (e.g., \\fileserver\sqlbackups). Provided: $path"
  }
}

function Resolve-RegressionBakPath {
  param(
    [Parameter(Mandatory=$true)][string] $BasePath,
    [Parameter(Mandatory=$true)][string] $Quadrant
  )

  $quadrantUpper = $Quadrant.Trim().ToUpperInvariant()
  $candidateDirs = New-Object System.Collections.Generic.List[string]

  $currentRunQuadrantDir = Join-Path $BasePath $quadrantUpper
  if (Test-Path -LiteralPath $currentRunQuadrantDir) {
    $candidateDirs.Add($currentRunQuadrantDir)
  }

  $cleanDbFolderName = Split-Path -Path $BasePath -Leaf
  $currentRunFolder = Split-Path -Path $BasePath -Parent
  $runsRoot = Split-Path -Path $currentRunFolder -Parent

  if (-not [string]::IsNullOrWhiteSpace($runsRoot) -and (Test-Path -LiteralPath $runsRoot)) {
    $runFolders = Get-ChildItem -LiteralPath $runsRoot -Directory -ErrorAction SilentlyContinue |
      Sort-Object LastWriteTime -Descending

    foreach ($runFolder in $runFolders) {
      $quadrantPath = Join-Path $runFolder.FullName (Join-Path $cleanDbFolderName $quadrantUpper)
      if (Test-Path -LiteralPath $quadrantPath) {
        $candidateDirs.Add($quadrantPath)
      }
    }
  }

  $uniqueDirs = @($candidateDirs | Select-Object -Unique)

  foreach ($dir in $uniqueDirs) {
    $expectedBak = Join-Path $dir ($quadrantUpper + ".bak")
    if (Test-Path -LiteralPath $expectedBak) {
      return (Resolve-Path -LiteralPath $expectedBak).ProviderPath
    }

    $latestBak = Get-ChildItem -LiteralPath $dir -Filter "*.bak" -File -ErrorAction SilentlyContinue |
      Sort-Object LastWriteTime -Descending |
      Select-Object -First 1

    if ($null -ne $latestBak) {
      return $latestBak.FullName
    }
  }

  throw "Could not find a .bak for quadrant [$quadrantUpper]. Checked current and previous runs under [$runsRoot]."
}

function Update-LeasewaveRepositoryConnectionString {
  param(
    [Parameter(Mandatory=$true)][string] $FilePath,
    [Parameter(Mandatory=$true)][string] $NewServer,
    [Parameter(Mandatory=$true)][string] $NewDb,
    [Parameter(Mandatory=$true)][string] $ForcedUser,
    [Parameter(Mandatory=$true)][string] $ForcedPwd
  )

  [xml]$xml = Get-Content -LiteralPath $FilePath -Raw -Encoding UTF8

  $node = $xml.SelectSingleNode("/connectionStrings/add[@name='LeasewaveRepository']")
  if ($null -eq $node) {
    Write-Warn "LeasewaveRepository entry not found in: $FilePath"
    return $false
  }

  $oldConn = $node.GetAttribute("connectionString")
  if ([string]::IsNullOrWhiteSpace($oldConn)) {
    Write-Warn "LeasewaveRepository connectionString empty in: $FilePath"
    return $false
  }

  $builder = New-Object System.Data.SqlClient.SqlConnectionStringBuilder
  try {
    $builder.set_ConnectionString($oldConn)
  }
  catch {
    Write-Warn "Could not parse existing connection string in: $FilePath"
    return $false
  }

  $builder.set_DataSource($NewServer)
  $builder.set_InitialCatalog($NewDb)

  # Always apply forced SQL credentials from script
  $builder.set_IntegratedSecurity($false)
  $builder.set_UserID($ForcedUser)
  $builder.set_Password($ForcedPwd)

  $node.SetAttribute("connectionString", $builder.get_ConnectionString())
  $xml.Save($FilePath)

  Write-Info "Updated LeasewaveRepository in: $FilePath"
  return $true
}

function Get-SqlDefaultPaths {
  param(
    [Parameter(Mandatory=$true)][string] $Server,
    [switch] $UseSqlAuth,
    [string] $User,
    [string] $Password
  )

  $q = @"
SELECT
  CAST(SERVERPROPERTY('InstanceDefaultDataPath') AS nvarchar(4000)) AS DataPath,
  CAST(SERVERPROPERTY('InstanceDefaultLogPath')  AS nvarchar(4000)) AS LogPath;
"@

  $dt = Invoke-Tsql -Server $Server -Query $q -UseSqlAuth:$UseSqlAuth -User $User -Password $Password -Database "master"

  if ($null -eq $dt -or $dt.Rows.Count -lt 1) {
    throw "Could not read SQL default data/log paths from [$Server]."
  }

  return @{
    DataPath = [string]$dt.Rows[0].DataPath
    LogPath  = [string]$dt.Rows[0].LogPath
  }
}

# -------------------- MAIN --------------------

Ensure-UNC $BackupShare

if ([string]::IsNullOrWhiteSpace($ConfigRoot)) {
  $ConfigRoot = Get-RepoRoot -start $PSScriptRoot
}

Write-Info "Config search root: $ConfigRoot"

$bakPath = $null

if ($isForRegressionBool) {
  Write-Info "Regression mode enabled. Skipping source backup and using existing .bak from path."
  $bakPath = Resolve-RegressionBakPath -BasePath $BackupShare -Quadrant $Quadrant
  Write-Info "Using regression backup file: $bakPath"
}
else {
  $timestamp = Get-Date -Format "yyyyMMdd_HHmmss"
  $bakFileName = "${BackupFromDBName}_to_${BackupToDBName}_$timestamp.bak"
  $bakPath = Join-Path $BackupShare $bakFileName

  Write-Info "Backup file: $bakPath"

  # 1) BACKUP from source
  Write-Info "Starting BACKUP: $BackupFromServer/$BackupFromDBName"
  $backupQuery = @"
BACKUP DATABASE [$BackupFromDBName]
TO DISK = N'$bakPath'
WITH COPY_ONLY, INIT, COMPRESSION, STATS=10;
"@

  Invoke-Tsql -Server $BackupFromServer -Query $backupQuery `
    -UseSqlAuth:$SourceUseSqlAuth -User $SourceUser -Password $SourcePassword -Database "master" | Out-Null

  Write-Info "Backup completed."
}

# 2) RESTORE on destination
Write-Info "Reading logical file names from backup..."
$fileList = Get-RestoreFileList -Server $BackupToServer -BakPath $bakPath `
  -UseSqlAuth:$TargetUseSqlAuth -User $TargetUser -Password $TargetPassword

if ($fileList.Rows.Count -lt 1) {
  throw "RESTORE FILELISTONLY returned no rows. Cannot map files."
}

# Pick first data and log files
$dataRow = $fileList | Where-Object { $_.Type -eq "D" } | Select-Object -First 1
$logRow  = $fileList | Where-Object { $_.Type -eq "L" } | Select-Object -First 1

$logicalData = $dataRow.LogicalName
$logicalLog  = $logRow.LogicalName

Write-Info "Logical data: $logicalData"
Write-Info "Logical log : $logicalLog"

$targetDataBaseDir = $null
$targetLogBaseDir = $null

if (-not [string]::IsNullOrWhiteSpace($TargetDataDir)) {
  $targetDataBaseDir = $TargetDataDir
  $targetLogBaseDir  = $TargetDataDir
}
else {
  $defaultPaths = Get-SqlDefaultPaths -Server $BackupToServer `
    -UseSqlAuth:$TargetUseSqlAuth -User $TargetUser -Password $TargetPassword

  $targetDataBaseDir = $defaultPaths.DataPath
  $targetLogBaseDir  = $defaultPaths.LogPath

  if ([string]::IsNullOrWhiteSpace($targetDataBaseDir)) {
    $targetDataBaseDir = Split-Path -Path ([string]$dataRow.PhysicalName) -Parent
  }
  if ([string]::IsNullOrWhiteSpace($targetLogBaseDir)) {
    $targetLogBaseDir = Split-Path -Path ([string]$logRow.PhysicalName) -Parent
  }
}

$mdf = Join-Path $targetDataBaseDir ($BackupToDBName + ".mdf")
$ldf = Join-Path $targetLogBaseDir ($BackupToDBName + "_log.ldf")
$moveClause = "MOVE N'$logicalData' TO N'$mdf', MOVE N'$logicalLog' TO N'$ldf',"

Write-Info "Target MOVE paths: $mdf | $ldf"

Write-Info "Restoring to: $BackupToServer/$BackupToDBName (will overwrite if exists)"

$restoreQuery = @"
IF DB_ID(N'$BackupToDBName') IS NOT NULL
BEGIN
  ALTER DATABASE [$BackupToDBName] SET SINGLE_USER WITH ROLLBACK IMMEDIATE;
END

RESTORE DATABASE [$BackupToDBName]
FROM DISK = N'$bakPath'
WITH $moveClause REPLACE, RECOVERY, STATS=10;

ALTER DATABASE [$BackupToDBName] SET MULTI_USER;
"@

Invoke-Tsql -Server $BackupToServer -Query $restoreQuery `
  -UseSqlAuth:$TargetUseSqlAuth -User $TargetUser -Password $TargetPassword -Database "master" | Out-Null

Write-Info "Restore completed."

# 3) Update config file(s)
Write-Info "Searching for '*\Lw.LessorPortal\ConnectionStrings.config' under $ConfigRoot ..."
$configFiles = @(
  Get-ChildItem -LiteralPath $ConfigRoot -Recurse -File -ErrorAction SilentlyContinue |
    Where-Object { $_.FullName -match '\\Lw\.LessorPortal\\ConnectionStrings\.config$' }
)

if (-not $configFiles -or $configFiles.Count -eq 0) {
  Write-Warn "No ConnectionStrings.config found under: $ConfigRoot"
} else {
  foreach ($f in $configFiles) {
    Update-LeasewaveRepositoryConnectionString -FilePath $f.FullName `
      -NewServer $BackupToServer -NewDb $BackupToDBName `
      -ForcedUser $ForcedSqlUser -ForcedPwd $ForcedSqlPassword | Out-Null
  }
}

Write-Info "DONE."
