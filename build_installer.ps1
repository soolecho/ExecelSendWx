param(
    [string]$CertificateThumbprint = "191C64E4EC07377CA032878878D0A45F554C8146",
    [string]$TimestampServer = "http://timestamp.digicert.com"
)
$ErrorActionPreference = "Stop"
$projectRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
Set-Location $projectRoot

$installerScript = Join-Path $projectRoot "installer.iss"
$outputDir = Join-Path $projectRoot "installer_output"
$sourceDir = Join-Path $projectRoot "dist_nuitka_config\main.dist"
$iscc = Join-Path $env:LOCALAPPDATA "Programs\Inno Setup 6\ISCC.exe"
if (-not (Test-Path $iscc)) { $iscc = Join-Path ${env:ProgramFiles(x86)} "Inno Setup 6\ISCC.exe" }
if (-not (Test-Path $iscc)) { throw "ISCC not found." }
if (-not (Test-Path $installerScript)) { throw "Installer script not found: $installerScript" }

$LogDir = Join-Path $projectRoot "logs"
New-Item -ItemType Directory -Path $LogDir -Force | Out-Null
$logPath = Join-Path $LogDir ("build_installer_" + (Get-Date -Format "yyyyMMdd_HHmmss") + ".log")

function Write-Tee($msg) {
    $line = ("[{0}] {1}" -f (Get-Date -Format "HH:mm:ss"), $msg)
    Write-Host $line
    Add-Content -LiteralPath $logPath -Value $line -Encoding UTF8
}

Write-Tee "Starting build_installer"
Write-Tee ("SourceDir: {0}" -f $sourceDir)
Write-Tee ("OutputDir: {0}" -f $outputDir)
New-Item -ItemType Directory -Path $outputDir -Force | Out-Null

$running = Get-CimInstance Win32_Process | Where-Object {
    $_.ExecutablePath -and
    $_.ExecutablePath.StartsWith($sourceDir, [System.StringComparison]::OrdinalIgnoreCase)
} | Select-Object -First 1
if ($running) { throw "Please close packaged app before building: $($running.ExecutablePath)" }

$certificates = Get-ChildItem Cert:\CurrentUser\My -CodeSigningCert | Where-Object {
    $_.HasPrivateKey -and $_.NotAfter -gt (Get-Date).AddDays(30)
}
$certificate = if ($CertificateThumbprint) {
    $certificates | Where-Object Thumbprint -eq $CertificateThumbprint | Select-Object -First 1
} else {
    $certificates | Sort-Object NotAfter -Descending | Select-Object -First 1
}
if (-not $certificate) { throw "Valid code-signing certificate not found." }
Write-Tee ("Signer: {0} Thumbprint={1}" -f $certificate.Subject, $certificate.Thumbprint)

function Set-CodeSignature {
    param([Parameter(Mandatory=$true)][string]$FilePath)
    Set-AuthenticodeSignature -LiteralPath $FilePath -Certificate $certificate -HashAlgorithm SHA256 -IncludeChain All -TimestampServer $TimestampServer | Out-Null
    $check = Get-AuthenticodeSignature -LiteralPath $FilePath
    $signerOk = $check.SignerCertificate -and (
        $check.SignerCertificate.Thumbprint -eq $certificate.Thumbprint)
    if ($check.Status -eq "Valid") {
        Write-Tee ("Signed: {0}" -f [IO.Path]::GetFileName($FilePath))
        return
    }
    # CI 运行器无法把自签名证书加入受信任根（需要 UI 确认），
    # 签名已成功写入，只是链校验提示根证书不受信任，属预期状态。
    if ($signerOk -and $check.Status -eq "UnknownError") {
        Write-Tee ("Signed (untrusted root): {0}" -f [IO.Path]::GetFileName($FilePath))
        return
    }
    throw "Signing failed: $FilePath ; $($check.Status) ; $($check.StatusMessage)"
}

function Invoke-InnoCompiler {
    param([string]$Desc)
    $prev = $ErrorActionPreference
    $ErrorActionPreference = "Continue"
    $output = & $iscc /Qp $installerScript 2>&1
    $code = $LASTEXITCODE
    $ErrorActionPreference = $prev
    foreach ($line in $output) { $line = "$line"; Write-Tee ("ISCC[{0}]: {1}" -f $Desc, $line) }
    return [int]$code
}

# Stage 0: 签名主程序 exe（必须在打包前完成，签名后的文件才会进入安装包）
$mainExes = @(Get-ChildItem $sourceDir -File -Filter "*.exe" -ErrorAction Stop)
if ($mainExes.Count -eq 0) { throw "Main program exe not found in: $sourceDir" }
foreach ($exe in $mainExes) {
    $exeSig = Get-AuthenticodeSignature $exe.FullName
    if ($exeSig.Status -eq "Valid" -and $exeSig.SignerCertificate -and $exeSig.SignerCertificate.Thumbprint -eq $certificate.Thumbprint) {
        Write-Tee ("Main exe already signed: {0}" -f $exe.Name)
    } else {
        Write-Tee ("Signing main exe: {0}" -f $exe.Name)
        Set-CodeSignature -FilePath $exe.FullName
    }
}

# Stage 1: 首次编译；SignedUninstaller=yes 时 ISCC 会以 exit!=0 提示签名 uninst*.e32
Write-Tee "Stage 1: compile to generate unsigned uninstaller"
$before = @(Get-ChildItem $outputDir -File -Filter "uninst*.e32" -ErrorAction SilentlyContinue | ForEach-Object { $_.FullName })
$code = Invoke-InnoCompiler -Desc "S1"
$afterAll = @(Get-ChildItem $outputDir -File -Filter "uninst*.e32" -ErrorAction SilentlyContinue)
$newUninstallers = $afterAll | Where-Object { $before -notcontains $_.FullName }
if ($newUninstallers.Count -eq 0) {
    $newUninstallers = @($afterAll | Where-Object { (Get-AuthenticodeSignature $_.FullName).Status -ne "Valid" })
}
Write-Tee ("Stage 1 exit={0} new_uninstallers={1}" -f $code, $newUninstallers.Count)

if ($newUninstallers.Count -gt 0) {
    foreach ($u in $newUninstallers) {
        Write-Tee ("Signing uninstaller: {0}" -f $u.Name)
        Set-CodeSignature -FilePath $u.FullName
    }
}

# Stage 2: 重试编译，最多 4 次
# Stage 1 已成功且没有新生成的未签名卸载器时，说明签名卸载器已就绪并被嵌入，
# 无需再整包重编译一遍（安装包体积 200MB+，能省数分钟）
$code2 = -1
if ($code -eq 0 -and $newUninstallers.Count -eq 0) {
    Write-Tee "Stage 2: skipped (Stage 1 succeeded with signed uninstaller)"
    $code2 = 0
}
for ($i = 1; $i -le 4 -and $code2 -ne 0; $i++) {
    Start-Sleep -Seconds (2 * $i)
    Write-Tee ("Stage 2: recompile retry {0}/4" -f $i)
    $code2 = Invoke-InnoCompiler -Desc ("S2-R$i")
    Write-Tee ("Stage 2 retry {0} exit={1}" -f $i, $code2)
    if ($code2 -eq 0) { break }
}
if ($code2 -ne 0) { throw "ISCC failed with exit code $code2 after retries." }

# 版本以 installer.iss 的 MyAppVersion 为准（避免从文件名正则解析失败）
$issText = Get-Content -LiteralPath $installerScript -Raw
$verMatch = [regex]::Match($issText, '#define\s+MyAppVersion\s+"([^"]+)"')
if (-not $verMatch.Success) { throw "Cannot read MyAppVersion from installer.iss." }
$pubVersion = $verMatch.Groups[1].Value
$expectedName = "ExcelSendWx_v{0}_setup.exe" -f $pubVersion
$expectedPath = Join-Path $outputDir $expectedName
$installer = if (Test-Path -LiteralPath $expectedPath) {
    Get-Item -LiteralPath $expectedPath
} else {
    # 兜底：只在 ASCII 命名的安装包里挑最新的一个（不混入历史中文名）
    Get-ChildItem $outputDir -File -Filter "ExcelSendWx_v*_setup.exe" |
        Sort-Object LastWriteTime -Descending | Select-Object -First 1
}
if (-not $installer) { throw "Installer output not found." }
Write-Tee ("Signing installer: {0}" -f $installer.Name)
Set-CodeSignature -FilePath $installer.FullName

$publicCert = Join-Path $outputDir "code_signing_public.cer"
Export-Certificate -Cert $certificate -FilePath $publicCert -Type CERT -Force | Out-Null

$hash = Get-FileHash $installer.FullName -Algorithm SHA256
$sig = Get-AuthenticodeSignature $installer.FullName
$sigOk = $sig.SignerCertificate -and (
    $sig.SignerCertificate.Thumbprint -eq $certificate.Thumbprint)
if (-not $sigOk) { throw "Installer signature missing: $($sig.Status)" }

# 生成 GitHub Release 校验清单（供客户端自动更新时校验 SHA256）。
# 注意：文件名必须与 GitHub 发布资产名（ASCII）一致，哈希取签名后的最终安装包。
$sumsPath = Join-Path $outputDir "SHA256SUMS.txt"
$sumsLine = "{0}  ExcelSendWx_v{1}_setup.exe" -f $hash.Hash.ToLower(), $pubVersion
if ([string]::IsNullOrWhiteSpace($sumsPath)) { throw "SHA256SUMS path is empty." }
[IO.File]::WriteAllText($sumsPath, $sumsLine + "`n", [Text.Encoding]::ASCII)
Write-Tee ("SHA256SUMS: {0}" -f $sumsLine)
Write-Tee ("Publish asset: {0}" -f $installer.FullName)
Write-Tee ""
Write-Tee "Installer build completed."
Write-Tee ("Path: {0}" -f $installer.FullName)
# 重新读取尺寸：签名为追加写，FileInfo 缓存的 Length 会小于最终文件
Write-Tee ("Size: {0:N0} bytes" -f (Get-Item -LiteralPath $installer.FullName).Length)
Write-Tee ("Signed: {0}" -f $sig.Status)
Write-Tee ("Signer: {0}" -f $sig.SignerCertificate.Subject)
Write-Tee ("SHA256: {0}" -f $hash.Hash)
exit 0
