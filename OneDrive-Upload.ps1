<#
.SYNOPSIS
    Uploads files to a user's work or school OneDrive or a SharePoint document library.

.DESCRIPTION
    Authenticates to Microsoft Graph using either a client secret or certificate, then uploads
    a single file or a folder of files using Microsoft Graph. OneDrive uploads preserve
    subfolders, including empty folders, and skip existing files rather than replacing them.
    SharePoint uploads retain their existing non-recursive, replace-existing behavior.
    Displays the OneDrive root URL and, on folder resolution errors, the parent folder URL
    when returned by Microsoft Graph.
    If a destination folder has no ID, skips its source subtree and appends the skipped
    folders and files to spo-upload-errors.log beside the script. Other files continue.
    A run with skipped subtrees exits with an error so incomplete uploads are detectable.

    Requires an app registration with Microsoft Graph application permission
    Sites.ReadWrite.All and admin consent. The OneDrive must already be provisioned.

.PARAMETER appID
    The application (client) ID of the registered app in Azure AD.

.PARAMETER TenantId
    The tenant ID where the app is registered.

.PARAMETER AuthType
    The authentication type to use. Valid values: 'ClientSecret' or 'Certificate'.

.PARAMETER ClientSecret
    The client secret for the registered app (used when AuthType is 'ClientSecret').

.PARAMETER Thumbprint
    The certificate thumbprint (used when AuthType is 'Certificate').

.PARAMETER SourceFile
    Full path to a single file to upload. Leave blank if using SourceFolder.

.PARAMETER SourceFolder
    Full path to a folder whose contents will be uploaded. Leave blank if using SourceFile.

.PARAMETER UploadSite
    The SharePoint site URL (e.g., "https://contoso.sharepoint.com/sites/Reports").

.PARAMETER UploadLibrary
    The document library name (e.g., "Shared Documents").

.PARAMETER DestinationType
    'OneDrive' for a user's work or school OneDrive, or 'SharePoint' for a library.

.PARAMETER OneDriveUser
    The user's UPN (e.g., user@contoso.com) or Entra user ID. Files are placed
    at the root of this user's OneDrive, preserving the source folder's contents.

.PARAMETER ErrorLogPath
    Path to the log for folders and files skipped because a destination folder has no ID.

.EXAMPLE
    PS> .\spo-upload.ps1

.NOTES
    Author: Mike Lee
    Date: 05/26/26
    Version: 1.0
    - Does not require Microsoft Graph PowerShell SDK for authentication
    - Requires an app with Sites.ReadWrite.All permission
    - OneDrive uses create-only upload sessions to avoid overwriting existing files
    - Empty files that do not already exist are reported as failures for OneDrive
#>

#region Configuration
#############################################################
#                  CONFIGURATION SECTION                    #
#############################################################

# Authentication settings - Required
# The app must have Sites.ReadWrite.All permission
$appID = 'abc64618-283f-47ba-a185-50d935d51d57'
$TenantId = '9cfc42cb-51da-4055-87e9-b20a170b6ba3'

# Authentication type: Choose 'ClientSecret' or 'Certificate'
$AuthType = 'Certificate'  # Valid values: 'ClientSecret' or 'Certificate'

# Client Secret authentication (used when $AuthType = 'ClientSecret')
# SECURITY: Prefer environment variable GRAPH_CLIENT_SECRET instead of hardcoding.
# Example (current session): Set-Item Env:\GRAPH_CLIENT_SECRET 'your-secret'
$ClientSecret = $env:GRAPH_CLIENT_SECRET

# Certificate authentication (used when $AuthType = 'Certificate')
$Thumbprint = "B696FDCFE1453F3FBC6031F54DE988DA0ED905A9"
$CertStore = "LocalMachine"  # Valid values: 'LocalMachine' or 'CurrentUser'

# Retry / timeout settings for Graph REST calls
$MaxRetries = 10
$InitialBackoffSec = 3
$RequestTimeoutSec = 300

# Log for skipped OneDrive folders and files
$ErrorLogPath = Join-Path $PSScriptRoot "spo-upload-errors.log"

# Source - provide either a single file path or a folder path (not both)
$SourceFile = ""        # Full path to a single file (e.g., "C:\Reports\report.xlsx"). Leave blank to use SourceFolder.
$SourceFolder = ""        # Full path to a folder of files (e.g., "C:\Reports"). Leave blank to use SourceFile.

# OneDrive for work or school, or SharePoint
$DestinationType = "OneDrive"  # Valid values: 'OneDrive' or 'SharePoint'
$OneDriveUser = ""             # User principal name or Entra user ID; OneDrive must already exist

# SharePoint destination
$UploadSite = "https://m365cpi13246019.sharepoint.com/sites/CopilotReports"  # SharePoint site URL
$UploadLibrary = "Shared Documents"  # Document library name (e.g., "Reports" or "Shared Documents")

#############################################################
#                   END CONFIGURATION                       #
#############################################################
#endregion Configuration

try {

    #region Validation
    if ([string]::IsNullOrWhiteSpace($SourceFile) -and [string]::IsNullOrWhiteSpace($SourceFolder)) {
        throw "You must specify either SourceFile or SourceFolder in the configuration section."
    }
    if (-not [string]::IsNullOrWhiteSpace($SourceFile) -and -not [string]::IsNullOrWhiteSpace($SourceFolder)) {
        throw "Specify either SourceFile or SourceFolder, not both."
    }
    if ($DestinationType -notin @('OneDrive', 'SharePoint')) {
        throw "DestinationType must be 'OneDrive' or 'SharePoint'."
    }
    if ($DestinationType -eq 'OneDrive' -and [string]::IsNullOrWhiteSpace($OneDriveUser)) {
        throw "OneDriveUser must contain the destination user's UPN or Entra user ID."
    }
    if ($DestinationType -eq 'SharePoint' -and ([string]::IsNullOrWhiteSpace($UploadSite) -or [string]::IsNullOrWhiteSpace($UploadLibrary))) {
        throw "UploadSite and UploadLibrary must be configured."
    }
    if ([string]::IsNullOrWhiteSpace($ErrorLogPath)) {
        throw "ErrorLogPath must be configured."
    }
    $ErrorLogPath = [System.IO.Path]::GetFullPath($ErrorLogPath)

    # Build the list of files to upload
    $FilesToUpload = @()
    if (-not [string]::IsNullOrWhiteSpace($SourceFile)) {
        if (-not (Test-Path -LiteralPath $SourceFile -PathType Leaf)) {
            throw "SourceFile not found: $SourceFile"
        }
        $FilesToUpload = @((Get-Item -LiteralPath $SourceFile -ErrorAction Stop).FullName)
        if ([string]::Equals($FilesToUpload[0], $ErrorLogPath, [System.StringComparison]::OrdinalIgnoreCase)) {
            throw "SourceFile cannot be the upload error log: $ErrorLogPath"
        }
    }
    else {
        if (-not (Test-Path -LiteralPath $SourceFolder -PathType Container)) {
            throw "SourceFolder not found: $SourceFolder"
        }
        $SourceFolder = (Get-Item -LiteralPath $SourceFolder -ErrorAction Stop).FullName
        if ($DestinationType -eq 'OneDrive') {
            $SourceItems = @(Get-ChildItem -LiteralPath $SourceFolder -Recurse -Force -ErrorAction Stop)
            $Links = @($SourceItems | Where-Object { $_.PSIsContainer -and ($_.Attributes -band [System.IO.FileAttributes]::ReparsePoint) })
            if ($Links.Count -gt 0) {
                throw "SourceFolder contains a linked directory or directory reparse point. Remove it from the source before uploading: $($Links[0].FullName)"
            }
            $FoldersToCreate = @($SourceItems | Where-Object { $_.PSIsContainer } | Sort-Object { $_.FullName.Length })
            $FilesToUpload = @($SourceItems | Where-Object { -not $_.PSIsContainer -and -not [string]::Equals($_.FullName, $ErrorLogPath, [System.StringComparison]::OrdinalIgnoreCase) } | Select-Object -ExpandProperty FullName)
        }
        else {
            $FilesToUpload = @(Get-ChildItem -LiteralPath $SourceFolder -File -ErrorAction Stop | Where-Object { -not [string]::Equals($_.FullName, $ErrorLogPath, [System.StringComparison]::OrdinalIgnoreCase) } | Select-Object -ExpandProperty FullName)
        }
        if ($FilesToUpload.Count -eq 0 -and ($DestinationType -ne 'OneDrive' -or $FoldersToCreate.Count -eq 0)) {
            throw "No files found in folder: $SourceFolder"
        }
        Write-Host "Found $($FilesToUpload.Count) file(s) in $SourceFolder" -ForegroundColor Cyan
    }
    #endregion Validation

    #region Initialization
    $global:token = $null
    $global:tokenExpiry = $null
    #endregion Initialization

    #region Helper Functions
    function ConvertTo-Base64Url {
        [CmdletBinding()]
        param (
            [Parameter(Mandatory = $true)]
            [byte[]]$Bytes
        )
        return [Convert]::ToBase64String($Bytes).TrimEnd('=') -replace '\+', '-' -replace '/', '_'
    }

    function Test-ValidToken {
        [CmdletBinding()]
        param ()

        if ($null -eq $global:tokenExpiry -or (Get-Date) -gt $global:tokenExpiry) {
            Write-Host "Token expired or missing. Refreshing..." -ForegroundColor Yellow
            AcquireToken
        }
    }

    function Get-GraphAuthHeaders {
        [CmdletBinding()]
        param ()

        Test-ValidToken
        return @{ Authorization = "Bearer $global:token" }
    }

    function AcquireToken {
        [CmdletBinding()]
        param ()

        Write-Host "Authenticating to Microsoft Graph using $AuthType..." -ForegroundColor Cyan
        $scope = "https://graph.microsoft.com/.default"
        $tokenUri = "https://login.microsoftonline.com/$TenantId/oauth2/v2.0/token"

        if ($AuthType -eq 'ClientSecret') {
            if ([string]::IsNullOrWhiteSpace($ClientSecret)) {
                throw "ClientSecret is empty. Populate ClientSecret in configuration."
            }

            $body = @{
                grant_type    = "client_credentials"
                client_id     = $appID
                client_secret = $ClientSecret
                scope         = $scope
            }

            $response = Invoke-RestMethod -Method POST -Uri $tokenUri -Body $body -ContentType "application/x-www-form-urlencoded" -ErrorAction Stop
            $global:token = $response.access_token
            $expiresIn = if ($response.expires_in) { [int]$response.expires_in } else { 3600 }
            $global:tokenExpiry = (Get-Date).AddSeconds($expiresIn - 300)
            Write-Host "Connected via ClientSecret. Token valid until $($global:tokenExpiry)" -ForegroundColor Green
        }
        elseif ($AuthType -eq 'Certificate') {
            $cert = Get-Item -Path "Cert:\$CertStore\My\$Thumbprint" -ErrorAction Stop
            $rsa = [System.Security.Cryptography.X509Certificates.RSACertificateExtensions]::GetRSAPrivateKey($cert)
            if (-not $rsa) {
                throw "Unable to access private key for certificate $Thumbprint."
            }

            $now = [System.DateTimeOffset]::UtcNow
            $exp = $now.AddMinutes(10).ToUnixTimeSeconds()
            $nbf = $now.ToUnixTimeSeconds()
            $x5t = ConvertTo-Base64Url -Bytes $cert.GetCertHash()

            $headerJson = @{ alg = "RS256"; typ = "JWT"; x5t = $x5t } | ConvertTo-Json -Compress
            $payloadJson = @{
                aud = $tokenUri
                exp = $exp
                iss = $appID
                jti = [System.Guid]::NewGuid().ToString()
                nbf = $nbf
                sub = $appID
            } | ConvertTo-Json -Compress

            $headerEncoded = ConvertTo-Base64Url -Bytes ([System.Text.Encoding]::UTF8.GetBytes($headerJson))
            $payloadEncoded = ConvertTo-Base64Url -Bytes ([System.Text.Encoding]::UTF8.GetBytes($payloadJson))
            $unsignedJwt = "$headerEncoded.$payloadEncoded"

            $signatureBytes = $rsa.SignData(
                [System.Text.Encoding]::UTF8.GetBytes($unsignedJwt),
                [System.Security.Cryptography.HashAlgorithmName]::SHA256,
                [System.Security.Cryptography.RSASignaturePadding]::Pkcs1
            )
            $clientAssertion = "$unsignedJwt.$(ConvertTo-Base64Url -Bytes $signatureBytes)"

            $body = @{
                client_id             = $appID
                client_assertion_type = "urn:ietf:params:oauth:client-assertion-type:jwt-bearer"
                client_assertion      = $clientAssertion
                scope                 = $scope
                grant_type            = "client_credentials"
            }

            $response = Invoke-RestMethod -Method POST -Uri $tokenUri -Body $body -ContentType "application/x-www-form-urlencoded" -ErrorAction Stop
            $global:token = $response.access_token
            $expiresIn = if ($response.expires_in) { [int]$response.expires_in } else { 3600 }
            $global:tokenExpiry = (Get-Date).AddSeconds($expiresIn - 300)
            Write-Host "Connected via Certificate. Token valid until $($global:tokenExpiry)" -ForegroundColor Green
        }
        else {
            throw "Invalid AuthType '$AuthType'. Valid values are 'ClientSecret' or 'Certificate'."
        }
    }

    function Invoke-GraphRequestWithThrottleHandling {
        [CmdletBinding()]
        param (
            [Parameter(Mandatory = $true)]
            [string]$Uri,

            [Parameter(Mandatory = $true)]
            [string]$Method,

            [Parameter(Mandatory = $false)]
            [object]$Body = $null,

            [Parameter(Mandatory = $false)]
            [string]$ContentType = "application/json",

            [Parameter(Mandatory = $false)]
            [int]$MaxRetries = $script:MaxRetries,

            [Parameter(Mandatory = $false)]
            [int]$InitialBackoffSeconds = $script:InitialBackoffSec,

            [Parameter(Mandatory = $false)]
            [int]$TimeoutSeconds = $script:RequestTimeoutSec
        )

        $retryCount = 0
        $backoffSec = $InitialBackoffSeconds

        while ($retryCount -le $MaxRetries) {
            try {
                $headers = Get-GraphAuthHeaders
                $invokeParams = @{
                    Uri         = $Uri
                    Method      = $Method
                    Headers     = $headers
                    ContentType = $ContentType
                    TimeoutSec  = $TimeoutSeconds
                    ErrorAction = "Stop"
                }
                if ($null -ne $Body) {
                    $invokeParams["Body"] = $Body
                }
                return Invoke-RestMethod @invokeParams
            }
            catch {
                $statusCode = $null
                $retryAfterSec = $null

                if ($_.Exception.Response) {
                    try {
                        $statusCode = [int]$_.Exception.Response.StatusCode
                    }
                    catch {
                        $statusCode = $_.Exception.Response.StatusCode.value__
                    }

                    if ($_.Exception.Response.Headers -and $_.Exception.Response.Headers.Contains("Retry-After")) {
                        $retryAfterRaw = $_.Exception.Response.Headers.GetValues("Retry-After") | Select-Object -First 1
                        if ($retryAfterRaw -match '^\d+$') {
                            $retryAfterSec = [int]$retryAfterRaw
                        }
                        else {
                            $retryAfterDate = [datetime]::MinValue
                            if ([datetime]::TryParse($retryAfterRaw, [ref]$retryAfterDate)) {
                                $delay = [math]::Ceiling(($retryAfterDate.ToUniversalTime() - (Get-Date).ToUniversalTime()).TotalSeconds)
                                if ($delay -gt 0) {
                                    $retryAfterSec = [int]$delay
                                }
                            }
                        }
                    }
                }

                $isRetryable = $statusCode -in @(429, 502, 503, 504)
                if (-not $isRetryable -or $retryCount -ge $MaxRetries) {
                    throw
                }

                $retryCount++
                $waitSec = if ($retryAfterSec) { $retryAfterSec } else { $backoffSec }
                Write-Host "Graph request throttled/transient error ($statusCode). Retrying in $waitSec sec (attempt $retryCount/$MaxRetries)..." -ForegroundColor Yellow
                Start-Sleep -Seconds $waitSec
                $backoffSec = [Math]::Min($backoffSec * 2, 300)
            }
        }
    }

    function Invoke-ChunkUploadWithRetry {
        [CmdletBinding()]
        param (
            [Parameter(Mandatory = $true)]
            [string]$UploadUrl,

            [Parameter(Mandatory = $true)]
            [byte[]]$ChunkData,

            [Parameter(Mandatory = $true)]
            [string]$ContentRange,

            [Parameter(Mandatory = $true)]
            [int]$ContentLength,

            [Parameter(Mandatory = $false)]
            [int]$MaxRetries = $script:MaxRetries,

            [Parameter(Mandatory = $false)]
            [int]$InitialBackoffSeconds = $script:InitialBackoffSec,

            [Parameter(Mandatory = $false)]
            [int]$TimeoutSeconds = $script:RequestTimeoutSec
        )

        $retryCount = 0
        $backoffSec = $InitialBackoffSeconds

        while ($retryCount -le $MaxRetries) {
            try {
                $headers = @{
                    "Content-Length" = $ContentLength.ToString()
                    "Content-Range"  = $ContentRange
                }

                return Invoke-RestMethod -Uri $UploadUrl -Method PUT -Body $ChunkData -Headers $headers -ContentType "application/octet-stream" -TimeoutSec $TimeoutSeconds -ErrorAction Stop
            }
            catch {
                $statusCode = $null
                $retryAfterSec = $null

                if ($_.Exception.Response) {
                    try {
                        $statusCode = [int]$_.Exception.Response.StatusCode
                    }
                    catch {
                        $statusCode = $_.Exception.Response.StatusCode.value__
                    }

                    if ($_.Exception.Response.Headers -and $_.Exception.Response.Headers.Contains("Retry-After")) {
                        $retryAfterRaw = $_.Exception.Response.Headers.GetValues("Retry-After") | Select-Object -First 1
                        if ($retryAfterRaw -match '^\d+$') {
                            $retryAfterSec = [int]$retryAfterRaw
                        }
                        else {
                            $retryAfterDate = [datetime]::MinValue
                            if ([datetime]::TryParse($retryAfterRaw, [ref]$retryAfterDate)) {
                                $delay = [math]::Ceiling(($retryAfterDate.ToUniversalTime() - (Get-Date).ToUniversalTime()).TotalSeconds)
                                if ($delay -gt 0) {
                                    $retryAfterSec = [int]$delay
                                }
                            }
                        }
                    }
                }

                $isRetryable = $statusCode -in @(429, 500, 502, 503, 504)
                if (-not $isRetryable -or $retryCount -ge $MaxRetries) {
                    throw
                }

                $retryCount++
                $waitSec = if ($retryAfterSec) { $retryAfterSec } else { $backoffSec }
                Write-Host "Chunk upload transient error ($statusCode). Retrying in $waitSec sec (attempt $retryCount/$MaxRetries)..." -ForegroundColor Yellow
                Start-Sleep -Seconds $waitSec
                $backoffSec = [Math]::Min($backoffSec * 2, 300)
            }
        }
    }

    function Get-DriveChild {
        param ([string]$ParentId, [string]$Name)

        $encodedName = [uri]::EscapeDataString($Name)
        try {
            return Invoke-GraphRequestWithThrottleHandling -Uri "https://graph.microsoft.com/v1.0/drives/$DriveId/items/$ParentId`:/$encodedName" -Method GET
        }
        catch {
            if ($_.Exception.Response -and [int]$_.Exception.Response.StatusCode -eq 404) {
                return $null
            }
            throw
        }
    }

    function Write-UploadLog {
        param ([string]$Message)

        $entry = "$(Get-Date -Format o) | OneDrive user: $OneDriveUser | $Message"
        Add-Content -LiteralPath $ErrorLogPath -Value $entry -Encoding UTF8 -ErrorAction Stop
    }

    function Get-OrCreateDriveFolder {
        param ([string]$ParentId, [string]$Name)

        $responseStage = 'folder lookup'
        $child = Get-DriveChild -ParentId $ParentId -Name $Name
        if ($null -eq $child) {
            $body = @{
                name = $Name
                folder = @{}
                "@microsoft.graph.conflictBehavior" = "fail"
            } | ConvertTo-Json
            try {
                $responseStage = 'folder creation'
                $child = Invoke-GraphRequestWithThrottleHandling -Uri "https://graph.microsoft.com/v1.0/drives/$DriveId/items/$ParentId/children" -Method POST -Body $body
            }
            catch {
                if (-not $_.Exception.Response -or [int]$_.Exception.Response.StatusCode -ne 409) {
                    throw
                }
                $responseStage = 'lookup after a creation conflict'
                $child = Get-DriveChild -ParentId $ParentId -Name $Name
                if ($null -eq $child) { throw }
            }
            if ($responseStage -eq 'folder creation' -and ($null -eq $child -or [string]::IsNullOrWhiteSpace($child.id))) {
                Write-Warning "Folder creation for '$Name' returned incomplete metadata; looking it up again."
                $responseStage = 'lookup after folder creation'
                $child = Get-DriveChild -ParentId $ParentId -Name $Name
            }
        }
        if ($null -eq $child) {
            throw "Destination item '$Name' was not found during $responseStage."
        }
        if ([string]::IsNullOrWhiteSpace($child.id)) {
            $responseType = $child.GetType().FullName
            $properties = ($child.PSObject.Properties.Name | Sort-Object) -join ', '
            $errorMessage = "Destination item '$Name' has no ID during $responseStage. Response type: $responseType. Returned properties: $properties"
            $exception = [System.InvalidOperationException]::new($errorMessage)
            $exception.Data['MissingDestinationFolderId'] = $true
            throw $exception
        }
        if ($null -ne $child.remoteItem) {
            throw "Destination item '$Name' is a shortcut or remote item. The script will not upload into a location outside the user's OneDrive."
        }
        if ($null -eq $child.folder) {
            if ($null -ne $child.file) {
                throw "Destination item '$Name' is a file, but the source requires a folder with that name."
            }
            $properties = ($child.PSObject.Properties.Name | Sort-Object) -join ', '
            throw "Destination item '$Name' has no folder metadata in the Microsoft Graph response. Returned properties: $properties"
        }
        return $child
    }
    #endregion Helper Functions

    #region Authentication
    try {
        AcquireToken
    }
    catch {
        Write-Host "Authentication failed:" -ForegroundColor Red
        Write-Host $_.Exception.Message -ForegroundColor Red
        $errorDetails = $_.ErrorDetails.Message
        if ([string]::IsNullOrWhiteSpace($errorDetails) -and $_.Exception.Response -and $_.Exception.Response.PSObject.Methods['GetResponseStream']) {
            try {
                $stream = $_.Exception.Response.GetResponseStream()
                if ($null -ne $stream) {
                    $reader = [System.IO.StreamReader]::new($stream)
                    try {
                        $errorDetails = $reader.ReadToEnd()
                    }
                    finally {
                        $reader.Dispose()
                    }
                }
            }
            catch {
                Write-Warning "Could not read the authentication error response: $($_.Exception.Message)"
            }
        }
        if (-not [string]::IsNullOrWhiteSpace($errorDetails)) {
            Write-Host "Authentication response: $errorDetails" -ForegroundColor Red
        }
        throw
    }
    #endregion Authentication

    #region Destination and Upload
    Write-Host ""
    Write-Host "=========================================================="
    Write-Host "UPLOADING TO $($DestinationType.ToUpperInvariant())"
    Write-Host "=========================================================="
    try {
      if ($DestinationType -eq 'OneDrive') {
        Write-Host "OneDrive user: $OneDriveUser" -ForegroundColor Gray
        $EncodedUser = [uri]::EscapeDataString($OneDriveUser)
        $Drive = Invoke-GraphRequestWithThrottleHandling -Uri "https://graph.microsoft.com/v1.0/users/$EncodedUser/drive" -Method GET
        $DriveId = $Drive.id
        if ([string]::IsNullOrWhiteSpace($DriveId)) {
            throw "Graph did not return a OneDrive ID for '$OneDriveUser'."
        }
        $Root = Invoke-GraphRequestWithThrottleHandling -Uri "https://graph.microsoft.com/v1.0/drives/$DriveId/root" -Method GET
        if ([string]::IsNullOrWhiteSpace($Root.id)) {
            throw "Graph did not return the OneDrive root folder ID."
        }
        $RootWebUrl = if (-not [string]::IsNullOrWhiteSpace($Root.webUrl)) { $Root.webUrl } else { $Drive.webUrl }
        if ([string]::IsNullOrWhiteSpace($RootWebUrl)) {
            Write-Warning "Microsoft Graph did not return a OneDrive root URL."
        }
        else {
            Write-Host "OneDrive root URL: $RootWebUrl" -ForegroundColor Cyan
        }
        $FolderItems = @{}
        $SkippedFolderPaths = @{}
        if (-not [string]::IsNullOrWhiteSpace($SourceFolder)) {
            $FolderItems[$SourceFolder.TrimEnd('\')] = [pscustomobject]@{ id = $Root.id; webUrl = $RootWebUrl }
            foreach ($folder in $FoldersToCreate) {
                $parentPath = $folder.Parent.FullName.TrimEnd('\')
                $folderPath = $folder.FullName.TrimEnd('\')
                if ($SkippedFolderPaths.ContainsKey($parentPath)) {
                    Write-UploadLog "Skipped descendant folder: $($folder.FullName) | An ancestor has no destination folder ID."
                    $SkippedFolderPaths[$folderPath] = $true
                    continue
                }
                if (-not $FolderItems.ContainsKey($parentPath)) {
                    throw "Destination parent folder was not resolved for '$($folder.FullName)'."
                }
                $parentFolder = $FolderItems[$parentPath]
                try {
                    $FolderItems[$folderPath] = Get-OrCreateDriveFolder -ParentId $parentFolder.id -Name $folder.Name
                }
                catch {
                    if ($_.Exception.Data['MissingDestinationFolderId'] -eq $true) {
                        $reason = $_.Exception.Message
                        $parentUrl = if ([string]::IsNullOrWhiteSpace($parentFolder.webUrl)) { '(not returned by Graph)' } else { $parentFolder.webUrl }
                        Write-UploadLog "Skipped folder and its subtree: $($folder.FullName) | Destination parent URL: $parentUrl | $reason"
                        $SkippedFolderPaths[$folderPath] = $true
                        Write-Warning "Skipping folder '$($folder.FullName)' and its subtree: $reason"
                        continue
                    }
                    if ([string]::IsNullOrWhiteSpace($parentFolder.webUrl)) {
                        Write-Warning "Microsoft Graph did not return a URL for the destination parent folder. Check the OneDrive root URL above."
                    }
                    else {
                        Write-Host "Destination parent folder URL: $($parentFolder.webUrl)" -ForegroundColor Yellow
                    }
                    Write-Host "Destination item name: $($folder.Name)" -ForegroundColor Yellow
                    throw
                }
            }
        }
      }
      else {
        Write-Host "Site: $UploadSite" -ForegroundColor Gray
        Write-Host "Library: $UploadLibrary" -ForegroundColor Gray
        # Resolve site ID
        $SiteUrl = $UploadSite -replace "https://", ""
        $SiteParts = $SiteUrl -split "/"
        $HostName = $SiteParts[0]
        $SitePath = if ($SiteParts.Count -gt 1) { $SiteParts[1..($SiteParts.Count - 1)] -join "/" } else { "" }

        $SiteUri = "https://graph.microsoft.com/v1.0/sites/$HostName`:/$SitePath"
        $Site = Invoke-GraphRequestWithThrottleHandling -Uri $SiteUri -Method GET
        $SiteId = $Site.id
        Write-Host "Site ID: $SiteId" -ForegroundColor Gray

        # Resolve drive ID
        $DriveUri = "https://graph.microsoft.com/v1.0/sites/$SiteId/drives?`$filter=name eq '$UploadLibrary'"
        $DriveResponse = Invoke-GraphRequestWithThrottleHandling -Uri $DriveUri -Method GET

        if ($DriveResponse.value.Count -eq 0) {
            Write-Host "Document library '$UploadLibrary' not found. Falling back to default drive..." -ForegroundColor Yellow
            $Drive = Invoke-GraphRequestWithThrottleHandling -Uri "https://graph.microsoft.com/v1.0/sites/$SiteId/drive" -Method GET
            $DriveId = $Drive.id
        }
        else {
            $DriveId = $DriveResponse.value[0].id
        }
      }
        Write-Host "Drive ID: $DriveId" -ForegroundColor Gray
    }
    catch {
        Write-Host "Error resolving destination:" -ForegroundColor Red
        Write-Host $_.Exception.Message -ForegroundColor Red
        throw
    }

    # Upload each file
    $SuccessCount = 0
    $FailCount = 0
    $SkipCount = 0
    $SkippedUnresolvedFiles = 0

    foreach ($FileToUpload in $FilesToUpload) {
        if ($DestinationType -eq 'OneDrive' -and -not [string]::IsNullOrWhiteSpace($SourceFolder)) {
            $sourceParent = [System.IO.Path]::GetDirectoryName($FileToUpload).TrimEnd('\')
            if ($SkippedFolderPaths.ContainsKey($sourceParent)) {
                Write-UploadLog "Skipped file: $FileToUpload | Its destination folder could not be resolved."
                Write-Warning "Skipping file '$FileToUpload': its destination folder could not be resolved."
                $SkippedUnresolvedFiles++
                continue
            }
        }
        $FileName = Split-Path $FileToUpload -Leaf
        $EncodedFileName = [uri]::EscapeDataString($FileName)

        try {
            $FileInfo = Get-Item -LiteralPath $FileToUpload -ErrorAction Stop
            $FileSizeBytes = $FileInfo.Length
            $FileSizeMB = [math]::Round($FileSizeBytes / 1MB, 2)
            Write-Host ""
            Write-Host "Uploading: $FileName ($FileSizeMB MB)..." -ForegroundColor Cyan

            if ($DestinationType -eq 'OneDrive') {
                $ParentId = $Root.id
                if (-not [string]::IsNullOrWhiteSpace($SourceFolder)) {
                    $parentPath = $FileInfo.Directory.FullName.TrimEnd('\')
                    if (-not $FolderItems.ContainsKey($parentPath)) {
                        throw "Destination parent folder was not resolved for '$FileToUpload'."
                    }
                    $ParentId = $FolderItems[$parentPath].id
                }

                $existing = Get-DriveChild -ParentId $ParentId -Name $FileName
                if ($null -ne $existing) {
                    if ($null -eq $existing.file) {
                        throw "A non-file item already exists at the destination: $FileName"
                    }
                    Write-Host "  Skipped: a file with this name already exists." -ForegroundColor Yellow
                    $SkipCount++
                    continue
                }
                if ($FileSizeBytes -eq 0) {
                    throw "Cannot safely create an empty file without risking replacement. Upload this empty file separately."
                }
            }

            if ($DestinationType -eq 'SharePoint' -and $FileSizeBytes -lt 4MB) {
                # Simple upload for files under 4MB
                Write-Host "  Using simple upload method (file < 4MB)..." -ForegroundColor Gray
                $FileContent = [System.IO.File]::ReadAllBytes($FileToUpload)
                $UploadUri = "https://graph.microsoft.com/v1.0/drives/$DriveId/root:/$EncodedFileName`:/content"
                $UploadResult = Invoke-GraphRequestWithThrottleHandling -Uri $UploadUri -Method PUT -Body $FileContent -ContentType "application/octet-stream"
                Write-Host "  Uploaded successfully. URL: $($UploadResult.webUrl)" -ForegroundColor Green
            }
            else {
                # Resumable upload session for files 4MB or larger
                Write-Host "  Using upload session..." -ForegroundColor Gray
                $targetParent = if ($DestinationType -eq 'OneDrive') { "items/$ParentId" } else { "root" }
                $CreateSessionUri = "https://graph.microsoft.com/v1.0/drives/$DriveId/$targetParent`:/$EncodedFileName`:/createUploadSession"
                $conflictBehavior = if ($DestinationType -eq 'OneDrive') { "fail" } else { "replace" }
                $SessionBody = @{
                    item = @{
                        "@microsoft.graph.conflictBehavior" = $conflictBehavior
                    }
                } | ConvertTo-Json

                $UploadSession = Invoke-GraphRequestWithThrottleHandling -Uri $CreateSessionUri -Method POST -Body $SessionBody -ContentType "application/json"
                $UploadUrl = $UploadSession.uploadUrl
                if ([string]::IsNullOrWhiteSpace($UploadUrl)) {
                    throw "Graph did not return an upload URL."
                }

                $ChunkSize = 10MB
                $FileStream = [System.IO.File]::OpenRead($FileToUpload)
                $Buffer = New-Object byte[] $ChunkSize
                $BytesUploaded = 0
                $ChunkNumber = 0
                $UploadResult = $null

                try {
                    while ($true) {
                        $BytesRead = 0
                        while ($BytesRead -lt $ChunkSize) {
                            $ReadCount = $FileStream.Read($Buffer, $BytesRead, $ChunkSize - $BytesRead)
                            if ($ReadCount -eq 0) { break }
                            $BytesRead += $ReadCount
                        }
                        if ($BytesRead -eq 0) { break }
                        $ChunkNumber++
                        $StartByte = $BytesUploaded
                        $EndByte = $BytesUploaded + $BytesRead - 1

                        if ($BytesRead -lt $ChunkSize) {
                            $ChunkData = New-Object byte[] $BytesRead
                            [Array]::Copy($Buffer, $ChunkData, $BytesRead)
                        }
                        else {
                            $ChunkData = $Buffer
                        }

                        $ContentRange = "bytes $StartByte-$EndByte/$FileSizeBytes"
                        $PercentComplete = [math]::Round((($EndByte + 1) / $FileSizeBytes) * 100, 1)
                        Write-Host "  Chunk $ChunkNumber - $ContentRange ($PercentComplete%)" -ForegroundColor Gray

                        $UploadResult = Invoke-ChunkUploadWithRetry -UploadUrl $UploadUrl -ChunkData $ChunkData -ContentRange $ContentRange -ContentLength $BytesRead
                        $BytesUploaded += $BytesRead
                    }
                    if ($BytesUploaded -ne $FileSizeBytes -or [string]::IsNullOrWhiteSpace($UploadResult.id)) {
                        throw "The upload did not return a completed file; check the destination before retrying."
                    }
                    Write-Host "  Uploaded successfully. URL: $($UploadResult.webUrl)" -ForegroundColor Green
                }
                finally {
                    $FileStream.Close()
                    $FileStream.Dispose()
                }
            }
            $SuccessCount++
        }
        catch {
            if ($DestinationType -eq 'OneDrive' -and $_.Exception.Response -and [int]$_.Exception.Response.StatusCode -eq 409) {
                try {
                    $existing = Get-DriveChild -ParentId $ParentId -Name $FileName
                    if ($null -ne $existing -and $null -ne $existing.file) {
                        Write-Host "  Skipped: a file with this name now exists." -ForegroundColor Yellow
                        $SkipCount++
                        continue
                    }
                }
                catch {
                    Write-Host "  Could not verify the conflicting destination item: $($_.Exception.Message)" -ForegroundColor Red
                }
            }
            Write-Host "  ERROR uploading $FileName`: $($_.Exception.Message)" -ForegroundColor Red
            $FailCount++
        }
    }

    Write-Host ""
    Write-Host "=========================================================="
    $summaryColor = if ($FailCount -eq 0 -and ($DestinationType -ne 'OneDrive' -or $SkippedFolderPaths.Count -eq 0)) { 'Green' } else { 'Yellow' }
    Write-Host "Upload complete: $SuccessCount succeeded, $SkipCount skipped, $FailCount failed." -ForegroundColor $summaryColor
    if ($DestinationType -eq 'OneDrive' -and $SkippedFolderPaths.Count -gt 0) {
        Write-Host "Unresolved destinations: $($SkippedFolderPaths.Count) folder(s) and $SkippedUnresolvedFiles file(s) skipped. Log: $ErrorLogPath" -ForegroundColor Yellow
    }
    Write-Host "=========================================================="
    if ($FailCount -gt 0 -or ($DestinationType -eq 'OneDrive' -and $SkippedFolderPaths.Count -gt 0)) {
        throw "One or more files failed or destination folders were skipped."
    }
    #endregion Destination and Upload

}
catch {
    Write-Host "FATAL ERROR: $($_.Exception.Message)" -ForegroundColor Red
    exit 1
}
