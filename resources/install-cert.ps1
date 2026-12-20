<#
SchemaAI 本机 HTTPS 证书生成脚本
------------------------------------------------------------
用途：为 https://localhost:<port> 生成一张由本机受信任根 CA 签发的证书，
      Office 加载项（WebView2）与桌面端 WebView 都会信任它，且无需管理员权限。

- 根 CA 导入到 当前用户\受信任的根证书颁发机构（CurrentUser\Root）
- 服务证书导出为 PKCS#12（.pfx）供 Rust 端 native-tls 使用
- 结果写入 <OutDir>\cert-info.json
#>
param(
    [Parameter(Mandatory = $true)][string]$OutDir
)

$ErrorActionPreference = "Stop"
$result = @{
    ok             = $false
    caThumbprint   = ""
    leafThumbprint = ""
    notAfter       = ""
    error          = ""
}

try {
    New-Item -ItemType Directory -Force -Path $OutDir | Out-Null
    $caCer = Join-Path $OutDir "schemaai-ca.cer"
    $pfxFile = Join-Path $OutDir "schemaai-localhost.pfx"
    $infoFile = Join-Path $OutDir "cert-info.json"
    $pfxPassword = "SchemaAI-Local-Key"

    # 1) 根 CA（10 年）
    $ca = New-SelfSignedCertificate `
        -Type Custom `
        -Subject "CN=SchemaAI Local Root CA" `
        -KeyUsage CertSign, CRLSign, DigitalSignature `
        -KeyExportPolicy Exportable `
        -KeyAlgorithm RSA `
        -KeyLength 2048 `
        -HashAlgorithm SHA256 `
        -NotAfter (Get-Date).AddYears(10) `
        -CertStoreLocation "Cert:\CurrentUser\My" `
        -TextExtension @("2.5.29.19={critical}{text}ca=1&pathlength=0")

    # 2) 服务证书（5 年，SAN: localhost + 127.0.0.1）
    # 注意：SAN 必须通过 -DnsName 生成，Schannel/Chromium 只认 SAN（不认 CN）。
    $leaf = New-SelfSignedCertificate `
        -Type Custom `
        -Subject "CN=localhost" `
        -DnsName "localhost", "127.0.0.1" `
        -Signer $ca `
        -KeyExportPolicy Exportable `
        -KeyAlgorithm RSA `
        -KeyLength 2048 `
        -HashAlgorithm SHA256 `
        -NotAfter (Get-Date).AddYears(5) `
        -CertStoreLocation "Cert:\CurrentUser\My" `
        -TextExtension @(
            "2.5.29.37={text}1.3.6.1.5.5.7.3.1",
            "2.5.29.19={critical}{text}ca=0"
        )

    # 3) 导出根 CA（信任导入由桌面端通过 CryptoAPI 静默完成，避免任何弹窗/对话框阻塞）
    Export-Certificate -Cert $ca -FilePath $caCer -Type CERT | Out-Null

    # 4) 导出服务证书 PFX（仅叶证书；若把根 CA 一并导出，SChannel 会错误地选择 CA 作为服务器证书）
    if (Test-Path -LiteralPath $pfxFile) { Remove-Item -LiteralPath $pfxFile -Force }
    $secure = ConvertTo-SecureString -String $pfxPassword -Force -AsPlainText
    Export-PfxCertificate -Cert $leaf -FilePath $pfxFile -Password $secure -ChainOption EndEntityCertOnly | Out-Null

    # 5) 清理“个人”证书存储中的临时证书（私钥已在 PFX 中）
    foreach ($thumb in @($leaf.Thumbprint, $ca.Thumbprint)) {
        if ($thumb) {
            Remove-Item -LiteralPath ("Cert:\CurrentUser\My\" + $thumb) -Force -ErrorAction SilentlyContinue
        }
    }

    $result.ok = $true
    $result.caThumbprint = $ca.Thumbprint
    $result.leafThumbprint = $leaf.Thumbprint
    $result.notAfter = $leaf.NotAfter.ToUniversalTime().ToString("o")
} catch {
    $result.error = $_.Exception.Message
}

$result | ConvertTo-Json -Compress | Set-Content -Path (Join-Path $OutDir "cert-info.json") -Encoding UTF8
