$certname = "Certname" 
$cert = New-SelfSignedCertificate -Subject "CN=$certname" -CertStoreLocation "Cert:\LocalMachine\My" -KeyExportPolicy Exportable -KeySpec Signature -KeyLength 2048 -KeyAlgorithm RSA -HashAlgorithm SHA256 -NotAfter (Get-Date).AddYears(5)
$thumbprint = $cert.Thumbprint
$certPath = "Cert:\LocalMachine\My\$thumbprint"
$outputDirectory = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).Path }
$cerFilePath = Join-Path -Path $outputDirectory -ChildPath "$certname.cer"

Export-Certificate -Cert $cert -FilePath $cerFilePath -Type CERT | Out-Null

Write-Host "Thumbprint: $thumbprint"
Write-Host "Cert location: $certPath"
Write-Host "CER file exported to: $cerFilePath"
