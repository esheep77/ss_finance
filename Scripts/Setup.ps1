#Set parameters
param (
  [alias("s")][string]$dbServerName
  ,[alias("d")][string]$dbDBName
  ,[alias("u")][string]$dbUser
  ,[alias("p")][string]$dbPwd
  ,[alias("f")][string]$function
  ,[string]$path
  ,[alias("fp")][string]$folderPath
  ,[switch]$help
)

function ShowFunctionOptions()
{
  Write-Host "Function Options Description:" -BackgroundColor DarkGreen
  Write-Host "'createDB' create DB structures" -foregroundcolor Green
  Write-Host "'deleteDB' delete DB structures" -foregroundcolor Green
  Write-Host "'rebuildDB' runs following in order 'deleteDB' -> 'createDB' -> 'initLoad'" -foregroundcolor Green
  Write-Host "'initLoad' is for loading a month of data from XML source file." -ForegroundColor Green
  Write-Host "'monthlyLoad' is for loading a month of data from XML source file." -ForegroundColor Green
}

function ShowHelpMessage()
{
  Write-Host "Syntax:" -BackgroundColor DarkGreen
  Write-Host "-s ServerName -d DatabaseName -u UserName -p Password -f function=setupdb/deldb/rebuild/exe_delta/rebuild_aj/init_month_data/init (-path Path) (-fp FolderPath)" -foregroundcolor Green
  Write-Host
  ShowFunctionOptions
  Write-Host
  Write-Host "Optional Parameters Description:" -BackgroundColor DarkGreen
  Write-Host "-path is an optional parameter for setting the path of the folder which contains the SetupDB.xml and the SQL scripts folders. Its default value is the SetupDB.ps1's folder path." -foregroundcolor Green
  Write-Host "-fp is an optional parameter for specifying the folder path which contains SQL script files to be executed." -foregroundcolor Green
  Write-Host
  Write-Host "Others:" -BackgroundColor DarkGreen
  Write-Host "-help is for showing help messages" -foregroundcolor Green
  Write-Host
  Write-Host "~UserSetupDB.xml" -BackgroundColor DarkGreen
  Write-Host "It is a personal configuration file to store a personal connection string." -ForegroundColor Green
  Write-Host "See 'http://goo.gl/F0Rh5Q' for more information." -ForegroundColor Green
  exit
}

function Init()
{
  if ($help)
  {
    ShowHelpMessage
    exit
  }

  if (!$script:path)
  {
    $script:path = Split-Path -Path $script:MyInvocation.MyCommand.Path -Parent
  }
  
#  while (!(Test-Path -Path "$script:path\SetupDB.xml" -PathType Leaf))
#  {
#    $script:path = Read-Host "Please enter the correct path which contains the SetupDB.xml." 
#  }
#  
#  [xml]$Script:config = Get-Content "$path\SetupDB.xml"

  if (!$script:dbServerName -and !$script:dbDBName -and !$script:dbUser -and !$script:dbPwd)
  {
    # Load the user configuration file: ~SetupDBPersonal.xml.
    if (Test-Path -Path "$script:path\~UserSetupDB.xml" -PathType Leaf)
    {
      [xml]$personalConfig = Get-Content "$script:path\~UserSetupDB.xml"
      $script:dbServerName = $personalConfig.Configuration.ConnectionString.dbServerName
       $script:dbDBName = $personalConfig.Configuration.ConnectionString.dbDBName
      $script:dbUser = $personalConfig.Configuration.ConnectionString.dbUser
      $script:dbPwd = $personalConfig.Configuration.ConnectionString.dbPwd
    }
  }

  while (!$script:dbServerName)
  {
    $script:dbServerName = Read-Host "Please enter the server name"
  }

  while (!$script:dbDBName)
  {
    $script:dbDBName = Read-Host "Please enter the database name"
  }

  while (!$script:dbUser)
  {
    $script:dbUser = Read-Host "Please enter the user ID"
  }

  while (!$script:dbPwd)
  {
    $script:dbPwd = Read-Host "Please enter the user password"
  }

  while (!$script:function)
  {
    Write-Host "Current Connection Settings" -BackgroundColor DarkGreen
    Write-Host "The current dbServerName is: $script:dbServerName" -ForegroundColor Green
    Write-Host "The current dbDBName is: $script:dbDBName" -ForegroundColor Green
    Write-Host "The current dbUser is: $script:dbUser" -ForegroundColor Green
    Write-Host "The current dbPwd is: $script:dbPwd" -ForegroundColor Green
    Write-Host
    ShowFunctionOptions
    $script:function = Read-Host "Please enter the function (createDB/deleteDB/rebuildDB/initLoad/monthlyLoad)"
  }
  
  # Check the $folderPath.
  if (($function -eq "exe_sqls"))
  {
    while (($script:folderPath.length -eq 0) -or !(Test-Path -Path $script:folderPath -PathType Container))
    {
      $script:folderPath = Read-Host "Please enter the correct folder path."
    }
  }
  
  #Add snap-ins and create parameters in the correct format
  if( (Get-PSSnapin -Name sqlserverprovidersnapin100 -ErrorAction SilentlyContinue ) -eq $null)
  {
    add-pssnapin sqlserverprovidersnapin100
  }
  if( (Get-PSSnapin -Name sqlservercmdletsnapin100 -ErrorAction SilentlyContinue ) -eq $null )
  {
    add-pssnapin sqlservercmdletsnapin100
  }
  
  # Set Default Windows ANSI Code Page
  # CP950 is for Traditional Chinese (Big-5)
  $script:ansi = 950
}

# Load the first four bytes in the file as BOM and 
# check BOM value to determine whether the file encoding is Unicode.
function IsUnicode($sqlFile) {
  # Get BOM
  [Byte[]]$byte = Get-Content -Encoding Byte -ReadCount 4 -TotalCount 4 -Path $sqlFile
  
  # If file encoding is Unicode, reture True
  if ((($byte[0] -eq 0xEF) -and ($byte[1] -eq 0xBB) -and ($byte[2] -eq 0xBF)) -or                #UTF-8
    (($byte[0] -eq 0xFE) -and ($byte[1] -eq 0xFF)) -or                             #UTF-16 BE
    (($byte[0] -eq 0xFE) -and ($byte[1] -eq 0xFF)) -or                             #UTF-16 LE
    (($byte[0] -eq 0x00) -and ($byte[1] -eq 0x00) -and ($byte[2] -eq 0xFE) -and ($byte[3] -eq 0xFF)) -or   #UTF-32 BE
    (($byte[0] -eq 0xFF) -and ($byte[1] -eq 0xFE) -and ($byte[2] -eq 0x00) -and ($byte[3] -eq 0x00)))     #UTF-32 LE
  {
    return $TRUE;
  } else
  {
    return $FALSE;
  }
}

function RunSQLFile($sqlFile)
{
  if (IsUnicode($sqlFile))
  {
    try
    {
      Invoke-Sqlcmd -Username $dbUser -Password $dbPwd -ServerInstance $dbServerName -InputFile $sqlFile -AbortOnError
    }
    catch [Exception]
    {
      Write-Host "An error happened in $sqlFile"
      Write-Host $_

      exit
    }
  }
  else
  {
    # Use $ansi as Encoding parameter in [IO.File]::ReadAllText to load $sqlFile.
    # If the Encoding parameter is not provided, [IO.File]::ReadAllText will use UTF-8 to load $sqlFile.
    $sqlQuery = [IO.File]::ReadAllText($sqlFile, [Text.Encoding]::GetEncoding($ansi));
    RunSQLQuery $sqlQuery $sqlFile
  }
}

function RunSQLFileOnDB($sqlFile)
{
  if (IsUnicode($sqlFile))
  {
    try
    {
      Invoke-Sqlcmd -Username $dbUser -Password $dbPwd -ServerInstance $dbServerName -Database $dbDBName -InputFile $sqlFile -AbortOnError
    }
    catch [Exception]
    {
      Write-Host "An error happened in $sqlFile"
      Write-Host $_
  
      exit
    }
  } 
  else 
  {
    # Use $ansi as Encoding parameter in [IO.File]::ReadAllText to load $sqlFile.
    # If the Encoding parameter is not provided, [IO.File]::ReadAllText will use UTF-8 to load $sqlFile.
    $sqlQuery = [IO.File]::ReadAllText($sqlFile, [Text.Encoding]::GetEncoding($ansi));
    RunSQLQueryOnDB $sqlQuery $sqlFile
  }
}

function RunSQLQuery ($sqlQuery, $sqlFile= "")
{
  try
  {
    Invoke-Sqlcmd -Username $dbUser -Password $dbPwd -ServerInstance $dbServerName -Query $sqlQuery -AbortOnError

  }
  catch [Exception] 
  {
    if ($sqlFile)
    {
      Write-Host "An error happened in $sqlFile"
    }
    else
    {
      Write-Host "An error happened in"
      Write-Host $sqlQuery
    }
    Write-Host $_

    exit  
  }
}

function RunSQLQueryOnDB ($sqlQuery, $sqlFile = "")
{
  try
  {
    Invoke-Sqlcmd -Username $dbUser -Password $dbPwd -ServerInstance $dbServerName -Database $dbDBName -Query $sqlQuery -AbortOnError
  }
  catch [Exception] 
  {
    if ($sqlFile)
    {
      Write-Host "An error happened in $sqlFile"
    }
    else
    {
      Write-Host "An error happened in"
      Write-Host $sqlQuery
    }
    Write-Host $_

    exit  
  }
}

# Run all SQL files in the specified folder.
# It will use RunSQLFileOnDB to run them, and it will not contain the sub folder now.
function RunSQLFilesInFolder($scriptPath)
{
  $fileList = Get-ChildItem -Path $scriptPath
  foreach ($file in $fileList) {
    if ($file.length -gt 0) {
      if ([System.IO.Path]::GetExtension($file) -eq ".sql")
      {
        RunSQLFileOnDB("$scriptPath\$file")
      }
    }
  }
}

# Run the SQL files with the specified $func defined in the SetupDB.xml.
function RunSQLFileBasedOnConfig($func)
{
  $sqlFileArray = $config.Configuration.SQLFiles.SelectNodes("SQLFile[@function='$func']")
  foreach ($sqlFile in $sqlFileArray)
  {
    if ($sqlFile.crossDB -eq "true")
    {
      RunSQLFile("$path\"+$sqlFile.path)
    }
    else
    {
      if ([System.IO.Path]::GetExtension("$path\"+$sqlFile.path) -eq ".sql")
      {
        RunSQLFileOnDB("$path\"+$sqlFile.path)
      }
      elseif (Test-Path -Path ("$path\"+$sqlFile.path) -PathType Container)
      {
        RunSQLFilesInFolder("$path\"+$sqlFile.path)
      }
    }
  }
}

function DelDB()
{
  try
  {
    # Drop db sql command.
    Invoke-Sqlcmd -ErrorAction SilentlyContinue -Username $dbUser -Password $dbPwd -ServerInstance $dbServerName -Query "USE MASTER;ALTER DATABASE $dbDBName SET SINGLE_USER WITH ROLLBACK IMMEDIATE"
    Invoke-Sqlcmd -ErrorAction SilentlyContinue -Username $dbUser -Password $dbPwd -ServerInstance $dbServerName -Query "USE MASTER;DROP DATABASE $dbDBName"
  }
  catch [Exception]
  {
    Write-Host $_

    exit
  }
}

#function InitializeDB()
#{  
#  $dbFilePath = $config.Configuration.DBFile.path
#  # Check $dbFilePath is correct
#  while (($dbFilePath.Length -eq 0) -or !(Test-Path -Path $dbFilePath -PathType Container))
#  {
#    $dbFilePath = Read-Host "Please enter the correct folder path for $dbDBName.mdf." 
#  }
#  
#  # Create db  
#  $query = "create Database $dbDBName ON PRIMARY ( NAME = $dbDBName, FILENAME = '$dbFilePath\$dbDBName.mdf', SIZE = 50MB, MAXSIZE = UNLIMITED, FILEGROWTH = 10% ) LOG ON ( NAME = '"+$dbDBName+"_log', FILENAME = '$dbFilePath\"+$dbDBName+"_log.ldf', SIZE = 5MB, MAXSIZE = UNLIMITED, FILEGROWTH = 10% )"
#  RunSQLQuery $query
#  
#  # The execution of this Invoke-Sqlcmd is a workaround for a known bug in old version (older than 3.0) of PowerShell. 
#  # If the database used is deleted by forcing connections to be closed, and then a new database with the same name is re-created, the next invocation of Invoke-Sqlcmd will throw a transport-level exception. 
#  # See the following link for detailed information. http://connect.microsoft.com/SQLServer/feedback/details/482833/invoke-sqlcmd-doesnt-release-database-connection
#  Invoke-Sqlcmd -ErrorAction SilentlyContinue -Username $dbUser -Password $dbPwd -ServerInstance $dbServerName -Database $dbDBName -Query "Use master;go"
#}

function SetupDB()
{
  #InitializeDB
  RunSQLFileBasedOnConfig("createDB")
  RunSQLFileBasedOnConfig("InitializeSystemData")
  RunSQLFileBasedOnConfig("InitializeView")
  RunSQLFileBasedOnConfig("InitializeStoredProcedure")
}

function RecreateAllTables()
{
  $sqlFileArray = $config.Configuration.SQLFiles.SelectNodes("SQLFile[@function='InitializeTableStruct']")
  $sqlFileArray = $sqlFileArray + $config.Configuration.SQLFiles.SelectNodes("SQLFile[@function='InitializeView']")
  $tableArray = @();
  $tableFunctionArray = @();
  $createTableSqlFileArray = @();
  foreach ($sqlFile in $sqlFileArray)
  {
    $sqlFilePath = $path + "\" + $sqlFile.path
    $pathSplitArray = $sqlFile.path.split("\");
    
    
    if ($sqlFile.isSchema -eq "true")
    {
      continue
    }
    
    if ([System.IO.Path]::GetExtension($sqlFilePath) -eq ".sql")
    {
      $tableName = $pathSplitArray[$pathSplitArray.count-1] -replace ".sql"
      $schema = $sqlFile.schema
      $tableArray = $tableArray + "$schema.$tableName"
      $tableFunctionArray = $tableFunctionArray + $sqlFile.function
      $createTableSqlFileArray = $createTableSqlFileArray + $sqlFilePath
    }
    elseif (Test-Path -Path $sqlFilePath -PathType Container)
    {
      $fileList = Get-ChildItem -Path $sqlFile.path
      foreach ($file in $fileList) {
        if ($file.length -gt 0) {
          if ([System.IO.Path]::GetExtension($file) -eq ".sql")
          {
            $tableName = $file -replace ".sql"
            $schema = $pathSplitArray[$pathSplitArray.count-1]
            $tableArray = $tableArray + "$schema.$tableName" 
            $tableFunctionArray = $tableFunctionArray + $sqlFile.function
            $createTableSqlFileArray = $createTableSqlFileArray + ($sqlFilePath + "\" + $file)
          }
        }
      }
    }    
  }

  for ($index = $tableArray.count-1; $index -ge 0; $index--)
  {
    if ($tableFunctionArray[$index] -eq "InitializeView")
    {
      $query = "drop view " + $tableArray[$index]
    }
    elseif ($tableFunctionArray[$index] -eq "InitializeTableStruct")
    {
      $query = "drop table " + $tableArray[$index]
    }
    RunSQLQueryOnDB $query
  }
  
  foreach ($createTableSqlFile in $createTableSqlFileArray)
  {
    RunSQLFileOnDB $createTableSqlFile
  }
}

function main()
{  
  Init
  
  $scriptPath = "D:\version_control\github"

  if( $function -eq "createDB" )
  {
    RunSQLFileOnDB($scriptPath + "\misc\finance\Database\FinanceDB.sql")
	#RunSQLFileOnDB("$scriptPath\..\Database\FinanceDB.sql")
  }
  elseif($function -eq "deleteDB")
  {
    RunSQLFileOnDB($scriptPath + "\misc\finance\Database\DropTable.sql")
  }
  elseif($function -eq "rebuildDB")
  {  
    RunSQLFileOnDB($scriptPath + "\misc\finance\Database\DropTable.sql")
    RunSQLFileOnDB($scriptPath + "\misc\finance\Database\FinanceDB.sql")
    RunSQLFileOnDB($scriptPath + "\misc\finance\Scripts\LoadInitialData.sql")
  }
  elseif($function -eq "initLoad")
  {
    RunSQLFileOnDB($scriptPath + "\misc\finance\Scripts\LoadInitialData.sql")
  }
  elseif($function -eq "monthlyLoad")
  {
	$script:snapshot = Read-Host "Please enter the Snapshot Date (YYYYMMDD, e.g., 20150523)"
	$executefile = "LoadSourceFile-exec.sql"
	$sourcefile = "skysource_" + $snapshot + ".xml"
	$targetfile = "skysource_" + $snapshot + "-big5.xml"
	
	Get-Content ..\SourceData\$sourcefile | Foreach-Object {$_ -replace 'encoding="Windows-1252"', 'encoding="Big5"'} | Set-Content ..\SourceData\$targetfile
	Get-Content .\LoadSourceFile.sql | Foreach-Object {$_ -replace "<~file name>", $targetfile} | Set-Content .\$executefile
    RunSQLFileOnDB($scriptPath + "\misc\finance\Scripts\"+$executefile)
	Remove-Item ..\SourceData\$targetfile
	Remove-Item .\$executefile
  }
  else
  {
    Throw "-f function parameter is not matched"
  }
}

main