$ErrorActionPreference = "Stop"

$workDir = Join-Path $env:TEMP "OfficeLangPack_ko-kr"
if (-not (Test-Path $workDir)) {
    New-Item -Path $workDir -ItemType Directory | Out-Null
}

Write-Host "[1/4] Checking ODT setup.exe..."
$setupPath = Join-Path $workDir "setup.exe"
if (-not (Test-Path $setupPath)) {
    $odtPath = Join-Path $workDir "odt.exe"
    if (-not (Test-Path $odtPath)) {
        Write-Host "Downloading ODT..."
        $pageUrl = "https://www.microsoft.com/en-us/download/details.aspx?id=49117"
        [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12 -bor [Net.SecurityProtocolType]::Tls13
        $response = Invoke-WebRequest -Uri $pageUrl -UseBasicParsing
        if ($response.Content -match 'https://download\.microsoft\.com/[^"''\s<>]*(?:officedeploymenttool|odt)[^"''\s<>]*\.exe') {
            $downloadUrl = $Matches[0]
        } else {
            $downloadUrl = "https://download.microsoft.com/download/6c1eeb25-cf8b-41d9-8d0d-cc1dbc032140/officedeploymenttool_20228-20124.exe"
        }
        Invoke-WebRequest -Uri $downloadUrl -OutFile $odtPath -UseBasicParsing
    }
    tar -xf $odtPath -C $workDir
}

Write-Host "[2/4] Creating Korean Language Configuration..."
$configXml = @"
<Configuration>
  <Add OfficeClientEdition="64" Channel="PerpetualVL2024">
    <Product ID="ProPlus2024Volume">
      <Language ID="ko-kr" />
    </Product>
  </Add>
  <Display Level="Full" AcceptEULA="TRUE" />
</Configuration>
"@

$configPath = Join-Path $workDir "config_ko-kr.xml"
[System.IO.File]::WriteAllText($configPath, $configXml, [System.Text.Encoding]::UTF8)
Write-Host "Configuration saved to: $configPath"

Write-Host "[3/4] Launching Office Setup with Elevation (UAC)..."
Write-Host "화면에 '사용자 계정 컨트롤(UAC)' 창이 뜨면 [예]를 눌러주세요."

$proc = Start-Process -FilePath $setupPath -ArgumentList "/configure `"$configPath`"" -Verb RunAs -PassThru
Write-Host "Setup process launched (PID: $($proc.Id)). Waiting for completion..."
$proc.WaitForExit()
Write-Host "[4/4] Installation finished with exit code: $($proc.ExitCode)"
