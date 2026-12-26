#Requires -RunAsAdministrator
#Requires -Version 5.1  # Windows 10 LTSC

<#
.SYNOPSIS
    Downstall - Script for downloading and installing software on Windows
.DESCRIPTION
    Supports downloading software from various sources (GitHub, Yandex Disk, Google Drive, etc.)
    and automatic installation with customizable parameters
.PARAMETER DownloadOnly
    Download files only without installation
.PARAMETER InstallOnly
    Install only without downloading (uses already downloaded files)
.PARAMETER Install
    Array of software names for installation/download
.EXAMPLE
    .\downstall.ps1 -DownloadOnly
    .\downstall.ps1 -InstallOnly opera,firefox
.NOTES
    Author: poljik 2019-2026
#>

[CmdletBinding()]
param(
  [Parameter(HelpMessage = "Download files only without installation")]
  [Switch]$DownloadOnly,
  [Parameter(HelpMessage = "Install only without downloading")]
  [Switch]$InstallOnly
)

DynamicParam {
  $RuntimeParameterDictionary = New-Object System.Management.Automation.RuntimeDefinedParameterDictionary
  $SoftwareSet = foreach ($File in "soft.json", "soft+.json") {
    $FilePath = Join-Path $PSScriptRoot $File
    if (Test-Path $FilePath) {
      (Get-Content $FilePath -Raw | ConvertFrom-Json).SoftwareName
    }
  }

  if ($SoftwareSet.Count -gt 0) {
    $Attr = New-Object System.Management.Automation.ParameterAttribute
    $Attr.Mandatory = $false
    $Attr.Position = 1
    $ValidateSet = New-Object System.Management.Automation.ValidateSetAttribute($SoftwareSet)
    $AttrCollection = New-Object System.Collections.ObjectModel.Collection[System.Attribute]
    $AttrCollection.Add($Attr)
    $AttrCollection.Add($ValidateSet)
    $RuntimeParam = New-Object System.Management.Automation.RuntimeDefinedParameter('Install', [string[]], $AttrCollection)
    $RuntimeParameterDictionary.Add('Install', $RuntimeParam)
  }
  return $RuntimeParameterDictionary
}

begin {
  # ==========================================
  # CONFIGURATION
  # ==========================================
  function Import-EnvironmentVariables {
    $EnvPath = Join-Path $PSScriptRoot ".env"
    if (-not (Test-Path $EnvPath)) {
      return
    }
    foreach ($Line in (Get-Content -Path $EnvPath -Encoding UTF8)) {
      # Skip blank lines, comments and lines without assignment
      if ([string]::IsNullOrWhiteSpace($Line) -or $Line -match '^\s*#' -or $Line -notmatch '=') {
        continue
      }
      $Name, $Value = $Line -split '=', 2
      $Value = $Value.Trim()
      # Remove surrounding quotes only if both are present (single or double)
      if ($Value -match '^(".*"|''.*'')$') {
        $Value = $Value.Substring(1, $Value.Length - 2)
      }
      Set-Item -Path "Env:\$($Name.Trim())" -Value $Value
    }
  }

  Import-EnvironmentVariables

  [string[]]$InstallList = $PsBoundParameters['Install']

  $Script:UserAgent = if ($env:DOWNSTALL_USER_AGENT) {
    $env:DOWNSTALL_USER_AGENT
  }
  else {
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36"
  }
  $Script:TimeoutSec = 30
  # Certificate validation is skipped only where the original logic did so (PowerShell 6+, the parameter does not exist in 5.1)
  $Script:SkipCertCheck = if ($PSVersionTable.PSVersion.Major -ge 6) {
    @{ SkipCertificateCheck = $true }
  }
  else {
    @{}
  }
  # Packages that are handled only by Invoke-PostInstall (no standard install)
  $Script:CustomInstallOnly = @("imagine_plugin_*", "mas", "office365", "office*", "ventoy_linux", "platelschik_eaes_rate", "rdpwrap_ini")

  # OS-level resolution of special folders
  $Script:CommonPrograms = [Environment]::GetFolderPath([Environment+SpecialFolder]::CommonPrograms)
  $Script:CommonDesktop = [Environment]::GetFolderPath([Environment+SpecialFolder]::CommonDesktopDirectory)
  $Script:ProgramFiles = [Environment]::GetFolderPath([Environment+SpecialFolder]::ProgramFiles)
  $Script:ProgramFilesX86 = [Environment]::GetFolderPath([Environment+SpecialFolder]::ProgramFilesX86)
  $Script:LocalAppData = [Environment]::GetFolderPath([Environment+SpecialFolder]::LocalApplicationData)
  $Script:TempPath = [System.IO.Path]::GetTempPath()

  # ==========================================
  # GENERAL HELPERS
  # ==========================================
  function Format-FileSize {
    param ([long]$Bytes)
    if ($Bytes -ge 1GB) {
      return "{0:N2} GB" -f ($Bytes / 1GB)
    }
    if ($Bytes -ge 1MB) {
      return "{0:N2} MB" -f ($Bytes / 1MB)
    }
    if ($Bytes -ge 1KB) {
      return "{0:N2} KB" -f ($Bytes / 1KB)
    }
    return "$Bytes bytes"
  }

  function Get-SafeReferer {
    # Escapes non-ASCII characters (e.g. Cyrillic) so the Referer header stays valid
    param ([string]$Url)
    try {
      return ([uri]$Url).AbsoluteUri
    }
    catch {
      return $Url
    }
  }

  function Get-HttpStatusCode {
    param ([System.Management.Automation.ErrorRecord]$ErrorRecord)
    $Ex = $ErrorRecord.Exception
    if ($Ex.Response) {
      return [int]$Ex.Response.StatusCode # PS 5.1
    }
    if ($Null -ne $Ex.StatusCode) {
      return [int]$Ex.StatusCode # PS 7+
    }
    return $Null
  }

  function Get-PageLinks {
    param ([string]$Uri)
    (Invoke-WebRequest -Uri $Uri -UseBasicParsing -UserAgent $Script:UserAgent -TimeoutSec $Script:TimeoutSec).Links.href
  }

  function Test-ExecutableHeader {
    # Returns $false only when the file is readable and does not start with the MZ magic bytes
    param ([string]$Path)
    try {
      $Stream = [System.IO.File]::OpenRead($Path)
      try {
        $Header = New-Object Byte[] 2
        $Read = $Stream.Read($Header, 0, 2)
      }
      finally {
        $Stream.Close()
      }
    }
    catch {
      return $true
    }
    return ($Read -lt 2) -or ($Header[0] -eq 77 -and $Header[1] -eq 90)
  }

  function Start-Installer {
    param ([string]$FilePath, [string]$Arguments)
    $StartArgs = @{ FilePath = $FilePath; Wait = $true; ErrorAction = 'SilentlyContinue' }
    # Start-Process rejects an empty ArgumentList
    if ($Arguments) {
      $StartArgs.ArgumentList = $Arguments
    }
    Start-Process @StartArgs
  }

  function Get-AdditionalDriveRoots {
    Get-PSDrive -PSProvider FileSystem | Where-Object { $_.Root -ne "C:\" } | Select-Object -ExpandProperty Root
  }

  # ==========================================
  # DOWNLOAD FUNCTIONS
  # ==========================================
  function Start-DownloadWithProgress {
    param(
      [Parameter(Mandatory = $true)] [string]$Uri,
      [Parameter(Mandatory = $true)] [string]$OutFile,
      [string]$SoftwareName = "File"
    )
    # Enable progress bar locally (active only within this function!)
    $ProgressPreference = 'Continue'
    $Referer = Get-SafeReferer $Uri

    if ($PSVersionTable.PSVersion.Major -ge 7) {
      $Null = Invoke-WebRequest -Uri $Uri -OutFile $OutFile -UserAgent $Script:UserAgent -Headers @{ Referer = $Referer } -ErrorAction Stop
      return
    }

    $Request = [System.Net.HttpWebRequest]::Create($Uri)
    $Request.UserAgent = $Script:UserAgent
    $Request.Referer = $Referer
    $Request.Timeout = 60000
    $Request.AllowAutoRedirect = $true
    $Response = $Null
    $Stream = $Null
    $FileStream = $Null
    try {
      $Response = $Request.GetResponse()
      $TotalSize = $Response.ContentLength
      $HasSize = $TotalSize -gt 0
      $Stream = $Response.GetResponseStream()
      $FileStream = [System.IO.File]::Create($OutFile)
      $Buffer = New-Object Byte[] 65536
      $TotalRead = 0
      $SwTotal = [System.Diagnostics.Stopwatch]::StartNew()
      $SwUI = [System.Diagnostics.Stopwatch]::StartNew()

      while (($BytesRead = $Stream.Read($Buffer, 0, $Buffer.Length)) -gt 0) {
        $FileStream.Write($Buffer, 0, $BytesRead)
        $TotalRead += $BytesRead
        # Refresh interface every 500 ms only
        if ($SwUI.ElapsedMilliseconds -lt 500) {
          continue
        }
        $Elapsed = $SwTotal.Elapsed.TotalSeconds
        $SpeedBps = if ($Elapsed -gt 0) { $TotalRead / $Elapsed } else { 0 }
        $Percent = if ($HasSize) { [int](($TotalRead / $TotalSize) * 100) } else { 0 }
        $TotalMB = if ($HasSize) { "{0:N1}" -f ($TotalSize / 1MB) } else { "?" }
        $Remaining = if ($SpeedBps -gt 0 -and $HasSize) { [int](($TotalSize - $TotalRead) / $SpeedBps) } else { -1 }
        $Status = "{0:N1} / {1} MB ({2}%) | Speed: {3:N2} MB/s" -f ($TotalRead / 1MB), $TotalMB, $Percent, ($SpeedBps / 1MB)
        Write-Progress -Activity "Downloading $SoftwareName" -Status $Status -PercentComplete $Percent -SecondsRemaining $Remaining
        $SwUI.Restart()
      }
    }
    finally {
      foreach ($Item in $FileStream, $Stream, $Response) {
        if ($Item) {
          $Item.Close()
        }
      }
      Write-Progress -Activity "Downloading $SoftwareName" -Completed
    }
  }

  function Find-TargetDirectory {
    param ([String]$SearchPattern, [String]$DirectoryName)

    $FoundFiles = @($Script:AllFiles | Where-Object { $_.Name -like $SearchPattern })
    if ($FoundFiles.Count -gt 0) {
      return @{ FilePath = $FoundFiles[0].DirectoryName; FileName = $FoundFiles[0].Name }
    }
    $FoundDirectories = @($Script:AllDirs | Where-Object { $_.Name -like $DirectoryName })
    $ResultFilePath = if ($FoundDirectories.Count -gt 0) {
      $FoundDirectories[0].FullName
    }
    else {
      Join-Path -Path $PSScriptRoot -ChildPath $DirectoryName.Replace("*", " ")
    }
    return @{ FilePath = $ResultFilePath; FileName = $Null }
  }

  function Get-RemoteSizeViaRange {
    # Requests only the first byte to learn the full size without downloading the file
    param ([string]$Url, [string]$Referer)
    if ($PSVersionTable.PSVersion.Major -ge 6) {
      $Skip = $Script:SkipCertCheck
      $Response = Invoke-WebRequest -Uri $Url -Method Get -Headers @{ Referer = $Referer; Range = "bytes=0-0"; 'Accept-Encoding' = 'identity' } -UserAgent $Script:UserAgent @Skip -MaximumRedirection 5 -TimeoutSec $Script:TimeoutSec -ErrorAction Stop
      # A successful Range request returns HTTP 206 and a Content-Range header (e.g., "bytes 0-0/1234567")
      if ($Response.Headers.'Content-Range') {
        return ($Response.Headers.'Content-Range' -split '/')[-1]
      }
      if ($Response.Headers.'Content-Length') {
        return $Response.Headers.'Content-Length'
      }
      if ($Response.RawContentLength -gt 1) {
        # Server ignored Range and sent no Content-Length: use the actual body size
        return $Response.RawContentLength
      }
      return $Null
    }

    # PS 5.1: Range is a restricted header, use AddRange and close the response without reading the body
    $Request = [System.Net.HttpWebRequest]::Create($Url)
    $Request.UserAgent = $Script:UserAgent
    $Request.Referer = $Referer
    $Request.Timeout = $Script:TimeoutSec * 1000
    $Request.AddRange(0, 0)
    $Response = $Request.GetResponse()
    try {
      if ($Response.Headers['Content-Range']) {
        return ($Response.Headers['Content-Range'] -split '/')[-1]
      }
      if ($Response.ContentLength -gt 1) {
        return $Response.ContentLength
      }
      return $Null
    }
    finally {
      $Response.Close()
    }
  }

  function Get-RemoteFileSize {
    # Returns the remote size in bytes, or $Null (with a warning) when the download should be skipped
    param ([string]$Url, [string]$FileName)
    $Referer = Get-SafeReferer $Url
    $Skip = $Script:SkipCertCheck
    $HeadHeaders = @{ Referer = $Referer }
    if ($PSVersionTable.PSVersion.Major -ge 6) {
      # Compressed responses carry no Content-Length, so ask for the identity encoding
      $HeadHeaders['Accept-Encoding'] = 'identity'
    }
    $Size = $Null
    $RangeTried = $false
    try {
      $Response = Invoke-WebRequest -Uri $Url -Method Head -Headers $HeadHeaders -UserAgent $Script:UserAgent @Skip -TimeoutSec $Script:TimeoutSec -ErrorAction Stop
      if ($Response.Headers['Content-Type'] -match 'text/html') {
        Write-Warning "Server returned HTML instead of file. Download skipped."
        return $Null
      }
      $Size = $Response.Headers.'Content-Length'
      if ([string]::IsNullOrEmpty($Size)) {
        $Size = $Response.Headers.'x-identity-content-length'
      }
    }
    catch {
      $StatusCode = Get-HttpStatusCode $_
      # Fallback to GET with Range if HEAD is blocked (HTTP 4xx or 5xx)
      if ($StatusCode -notmatch "^(4|5)\d\d$") {
        # Network error (Timeout, DNS resolution failure, offline)
        Write-Warning "Test-FileUpdateRequired: Network error for '$FileName': $($_.Exception.Message)"
        Write-Warning "Skipping download - cannot verify file size."
        return $Null
      }
      Write-Warning "Test-FileUpdateRequired: HEAD failed for '$FileName' (HTTP $StatusCode), trying GET..."
      $RangeTried = $true
      try {
        $Size = Get-RemoteSizeViaRange -Url $Url -Referer $Referer
      }
      catch {
        Write-Warning "Test-FileUpdateRequired: GET fallback failed: $($_.Exception.Message)"
        return $Null
      }
    }

    if ([string]::IsNullOrEmpty($Size) -and -not $RangeTried) {
      # HEAD succeeded but returned no length: try a ranged GET before giving up
      try {
        $Size = Get-RemoteSizeViaRange -Url $Url -Referer $Referer
      }
      catch {
        Write-Warning "Test-FileUpdateRequired: GET fallback failed: $($_.Exception.Message)"
      }
    }

    if ([string]::IsNullOrEmpty($Size)) {
      Write-Warning "Test-FileUpdateRequired: Content-Length unknown for '$FileName', skipping download."
      return $Null
    }
    # IMPORTANT: Use [long] (Int64) to prevent overflow exceptions on files larger than 2GB
    if ($Size -is [Array]) {
      return [long]$Size[0]
    }
    return [long]$Size
  }

  function Test-FileUpdateRequired {
    param ([String]$LocalFilePath, [String]$DownloadUrl, [String]$SoftwareName)
    $LocalFile = Get-Item -LiteralPath $LocalFilePath -ErrorAction SilentlyContinue
    if (-not $LocalFile) {
      return $true
    }
    $RemoteSize = Get-RemoteFileSize -Url $DownloadUrl -FileName $LocalFile.Name
    if ($Null -eq $RemoteSize) {
      return $false
    }
    $LocalSize = $LocalFile.Length
    if (($LocalSize -eq $RemoteSize) -or ($RemoteSize -eq 0)) {
      Write-Host "Skip download '$($LocalFile.Name)' - Sizes match ($(Format-FileSize $LocalSize))."
      return $false
    }
    Write-Host "Size mismatch: '$SoftwareName' - local=$(Format-FileSize $LocalSize), remote=$(Format-FileSize $RemoteSize). Download required."
    return $true
  }

  function Get-AbsoluteUri {
    param ([String]$DownloadUrl, [String]$SoftwareName)
    $Skip = $Script:SkipCertCheck
    try {
      if ($PSVersionTable.PSVersion.Major -ge 6) {
        try {
          $Response = Invoke-WebRequest -Uri $DownloadUrl -Method Head @Skip -UserAgent $Script:UserAgent -TimeoutSec $Script:TimeoutSec -ErrorAction Stop
        }
        catch {
          # Some servers (e.g. Azure DevOps API) reject HEAD with 405, fall back to GET (first byte only)
          $Response = Invoke-WebRequest -Uri $DownloadUrl -Method Get -Headers @{ Range = "bytes=0-0" } @Skip -UserAgent $Script:UserAgent -TimeoutSec $Script:TimeoutSec -ErrorAction Stop
        }
      }
      else {
        $Response = Invoke-WebRequest -Uri $DownloadUrl -UseBasicParsing -UserAgent $Script:UserAgent -TimeoutSec $Script:TimeoutSec -ErrorAction Stop
      }
    }
    catch {
      Write-Warning "'$SoftwareName' - Error: $($_.Exception.Message)"
      return $Null
    }
    $ResolvedUrl = $Response.BaseResponse.RequestMessage.RequestUri.AbsoluteUri
    if (-not $ResolvedUrl) {
      $ResolvedUrl = $Response.BaseResponse.ResponseUri.AbsoluteUri
    }
    if (-not $ResolvedUrl) {
      Write-Warning "'$SoftwareName' - Could not resolve absolute URI."
      return $Null
    }
    return [string]$ResolvedUrl
  }

  function ConvertTo-AbsoluteLink {
    # A link without scheme is appended to the site root (or to the page URL if it has no slash)
    param ([string]$Link, [string]$BaseUrl)
    if ($Link.StartsWith("http")) {
      return $Link
    }
    if ($Link.Contains("/")) {
      if ($Link.StartsWith("/")) {
        return $BaseUrl.Substring(0, $BaseUrl.IndexOf("/", 8)) + $Link
      }
      return $BaseUrl.Substring(0, $BaseUrl.IndexOf("/", 8) + 1) + $Link
    }
    return $BaseUrl + $Link
  }

  # ==========================================
  # LINK RESOLVERS (return @{ Link; FileName })
  # ==========================================
  function Resolve-YandexDownload {
    param ([Object]$SoftwareItem, [string]$DownloadUrl, [string]$CurrentFileName)
    $ApiBase = "$($env:DOWNSTALL_YANDEX_API_URL)?public_key="
    $UrlToken = "/d/"
    $BeginIndex = $DownloadUrl.IndexOf($UrlToken) + $UrlToken.Length
    $EndIndex = $DownloadUrl.IndexOf("/", $BeginIndex)
    if ($EndIndex -eq -1) {
      $PublicKey = [System.Web.HttpUtility]::UrlEncode($DownloadUrl)
      $Api = Invoke-RestMethod "$ApiBase$PublicKey&limit=200" -UserAgent $Script:UserAgent -TimeoutSec $Script:TimeoutSec -ErrorAction SilentlyContinue
    }
    else {
      $PublicKey = [System.Web.HttpUtility]::UrlEncode($DownloadUrl.Substring(0, $EndIndex))
      $YandexPath = $DownloadUrl.Substring($EndIndex)
      $Api = Invoke-RestMethod "$ApiBase$PublicKey&path=$YandexPath&limit=200" -UserAgent $Script:UserAgent -TimeoutSec $Script:TimeoutSec -ErrorAction SilentlyContinue
    }

    if ($Api.type -eq "file") {
      $Link = (Invoke-RestMethod "$($env:DOWNSTALL_YANDEX_API_DL)?public_key=$PublicKey" -UserAgent $Script:UserAgent -TimeoutSec $Script:TimeoutSec).href
      $FileName = [uri]::UnescapeDataString(($Link -split "filename=")[1].Split("&")[0])
      return @{ Link = $Link; FileName = $FileName }
    }
    $LatestItem = $Api._embedded.items | Where-Object { $_.name -like $SoftwareItem.SearchPattern } | Sort-Object -Property created | Select-Object -Last 1
    if ($LatestItem) {
      return @{ Link = $LatestItem.file; FileName = $LatestItem.name }
    }
    return @{ Link = $DownloadUrl; FileName = $CurrentFileName }
  }

  function Resolve-GoogleDriveDownload {
    param ([string]$DownloadUrl, [string]$CurrentFileName)
    $Response = Invoke-WebRequest $DownloadUrl -UseBasicParsing -MaximumRedirection 0 -UserAgent $Script:UserAgent -TimeoutSec $Script:TimeoutSec -ErrorAction SilentlyContinue
    $DriveId = ($Response.Links.href | Where-Object { $_ -match "drive\.google\.com/file/d" } | Select-Object -First 1) -split "/" | Select-Object -Last 2 | Select-Object -First 1
    $FileName = $CurrentFileName
    $TitleMatch = [regex]::Match($Response.Content, 'meta property="og:title" content="(.*?)"')
    if ($TitleMatch.Success) {
      $FileName = $TitleMatch.Groups[1].Value
    }
    return @{ Link = "$($env:DOWNSTALL_GOOGLE_DRIVE_API)$DriveId"; FileName = $FileName }
  }

  function Resolve-GitHubDownload {
    param ([Object]$SoftwareItem, [string]$RepoOwner, [string]$RepoName, [string]$CurrentFileName)
    $ApiUrl = "$($env:DOWNSTALL_GITHUB_API_BASE)/repos/$RepoOwner/$RepoName/releases/latest"
    $Headers = @{ Accept = "application/vnd.github.v3+json" }
    if ($env:GITHUB_TOKEN) {
      $Headers.Add("Authorization", "Bearer $($env:GITHUB_TOKEN)")
    }
    try {
      $Release = Invoke-RestMethod -Uri $ApiUrl -Headers $Headers -TimeoutSec $Script:TimeoutSec -ErrorAction Stop
    }
    catch {
      Write-Warning "'$($SoftwareItem.SoftwareName)': GitHub API request failed: $($_.Exception.Message)"
      return @{ Link = $Null; FileName = $CurrentFileName }
    }
    $Asset = $Release.assets | Where-Object { $_.name -like $SoftwareItem.SearchPattern } | Select-Object -First 1
    if ($Asset) {
      return @{ Link = $Asset.browser_download_url; FileName = $Asset.name }
    }
    Write-Warning "'$($SoftwareItem.SoftwareName)': no release asset matches '$($SoftwareItem.SearchPattern)'."
    return @{ Link = $Null; FileName = $CurrentFileName }
  }

  function Resolve-WebPageDownload {
    # Returns $Null when the URL cannot be resolved at all (the whole deployment is then skipped)
    param ([Object]$SoftwareItem, [string]$DownloadUrl, [string]$CurrentFileName)
    $SoftwareName = $SoftwareItem.SoftwareName
    # Force strictly to string to prevent array injection
    $PageUrl = [string](Get-AbsoluteUri -DownloadUrl $DownloadUrl -SoftwareName $SoftwareName)
    if (-not $PageUrl) {
      return $Null
    }
    $Skip = $Script:SkipCertCheck
    $WebResponse = $Null
    $PageError = $Null
    # A direct file link needs no link search: fetching it would buffer the whole file in memory
    $PageLeaf = ($PageUrl | Split-Path -Leaf) -replace "[?&].*$", "" -replace "%20", " "
    if ($PageLeaf -notlike $SoftwareItem.SearchPattern) {
      try {
        $WebResponse = Invoke-WebRequest -Uri $PageUrl -UseBasicParsing -DisableKeepAlive -UserAgent $Script:UserAgent -TimeoutSec $Script:TimeoutSec @Skip -ErrorAction Stop
      }
      catch {
        $PageError = $_.Exception.Message
      }
    }
    $Pattern = if ($SoftwareName -eq "imagine") {
      "*download.php?arch=x64&unicode=1&full=0&setup=1*"
    }
    else {
      $SoftwareItem.SearchPattern
    }
    $FoundLinks = @($WebResponse.Links.href | Where-Object { $_ -like $Pattern })

    $Link = $PageUrl
    $FileName = $CurrentFileName
    if ($FoundLinks.Count -gt 0) {
      $Link = [string]$FoundLinks[0]
      if ($SoftwareName -eq "vvoddpu" -and $FoundLinks[0] -like "*0.zip") {
        $Link = [string]$FoundLinks[1]
      }
      if ($SoftwareName -eq "victoria") {
        $Link = [string]$FoundLinks[1].Substring($FoundLinks[1].LastIndexOf("https:"))
      }
      $Link = ConvertTo-AbsoluteLink -Link $Link -BaseUrl $PageUrl
    }
    elseif ($Link -match '//github\.com/') {
      $Link = $Null
    }

    if ($Link) {
      # Strip query-style suffixes (e.g. "?x=1" or "&download=true") from the file name
      $FileName = ($Link | Split-Path -Leaf) -replace "[?&].*$", "" -replace "%20", " "
    }
    if ($SoftwareName -eq "imagine" -and $FoundLinks.Count -gt 0) {
      $Version = ($FoundLinks[0] -split "version=")[1]
      $FileName = "Imagine_${Version}_x64_Unicode.exe"
    }
    if ($SoftwareName -eq "cloudflare_warp" -and $FileName) {
      $FileName = "cloudflare_warp_$FileName.msi"
    }

    # PROTECTION: the resolved name must match SearchPattern, otherwise a web page would be saved as a file
    if ($Link -and $FileName -and ($FileName -notlike $SoftwareItem.SearchPattern)) {
      $Reason = if ($PageError) { " (page request failed: $PageError)" } else { "" }
      Write-Warning "'$SoftwareName': no link matching '$($SoftwareItem.SearchPattern)' found (got '$FileName')$Reason, skipped."
      $Link = $Null
      $FileName = $CurrentFileName
    }
    return @{ Link = $Link; FileName = $FileName }
  }

  function Update-DynamicSoftwareUrls {
    param ([Array]$SoftwareArray, [Array]$ActiveInstalls)
    $IrfanViewVersion = $Null

    foreach ($Soft in $SoftwareArray) {
      if ($Soft.SoftwareName -notin $ActiveInstalls) {
        continue
      }
      switch ($Soft.SoftwareName) {
        { $_ -match "^irfanview" } {
          if (-not $IrfanViewVersion) {
            $HtmlContent = (Invoke-WebRequest -Uri $env:DOWNSTALL_IRFANVIEW_URL -UserAgent $Script:UserAgent -TimeoutSec $Script:TimeoutSec).Content
            $Match = [regex]::Match($HtmlContent, "(?i)version\s*([\d\.]+)")
            if ($Match.Success) {
              $IrfanViewVersion = $Match.Groups[1].Value.Replace(".", "")
            }
          }
          $Soft.DownloadUrl = $Soft.DownloadUrl.Replace('#irfanviewVersion', $IrfanViewVersion)
        }
        "opera" {
          $BaseUri = $env:DOWNSTALL_OPERA_URL
          $LatestVer = @(Get-PageLinks $BaseUri | Where-Object { $_ -match "^\d+\.\d+\.\d+\.\d+/?$" }) | Sort-Object -Property { [version]($_ -replace '/', '') } | Select-Object -Last 1
          $Soft.DownloadUrl = $Soft.DownloadUrl.Replace('#operaUrl', "$BaseUri$LatestVer" + "win/")
        }
        { $_ -match "^softethervpn" } {
          $BaseUri = $env:DOWNSTALL_SOFTETHER_URL
          # Filter RTM versions and sort them correctly by extracting the embedded date (YYYY.MM.DD)
          $LatestNode = @(Get-PageLinks $BaseUri | Where-Object { $_ -match "v\d+\.\d+-\d+-rtm-(\d{4}\.\d{2}\.\d{2})-tree" }) | Sort-Object -Property {
            $DateStr = [regex]::Match($_, "rtm-(\d{4}\.\d{2}\.\d{2})-tree").Groups[1].Value
            [datetime]::ParseExact($DateStr, "yyyy.MM.dd", $Null)
          } | Select-Object -Last 1

          $RootUri = ([uri]$BaseUri).GetLeftPart([System.UriPartial]::Authority) + "/"
          if ($Soft.SoftwareName -eq "softethervpn") {
            $Soft.DownloadUrl = $Soft.DownloadUrl.Replace('#softethervpnUrl', "$RootUri$LatestNode" + "Windows/SoftEther_VPN_Client/")
          }
          else {
            $Soft.DownloadUrl = $Soft.DownloadUrl.Replace('#softethervpnServerUrl', "$RootUri$LatestNode" + "Windows/SoftEther_VPN_Server_and_VPN_Bridge/")
          }
        }
      }
    }
  }

  function Sync-SoftwareFile {
    # Downloads the file when needed; returns the file name to install, or $Null if the download failed
    param (
      [Object]$SoftwareItem,
      [string]$FilePath,
      [string]$CurrentFileName,
      [string]$FileName,
      [string]$Link
    )
    if (-not $FileName) {
      Write-Warning "'$($SoftwareItem.SoftwareName)': file name not resolved (resolved URL: '$Link'), nothing to download."
      return $FileName
    }
    if (-not $Link) {
      return $FileName
    }
    if ($CurrentFileName -eq $FileName) {
      $LocalPath = Join-Path $FilePath $CurrentFileName
      if (-not (Test-FileUpdateRequired -LocalFilePath $LocalPath -DownloadUrl $Link -SoftwareName $SoftwareItem.SoftwareName)) {
        return $FileName
      }
    }

    Write-Warning "+$FileName"
    if (-not (Test-Path $FilePath)) {
      $Null = New-Item $FilePath -ItemType Directory
    }
    try {
      Start-DownloadWithProgress -Uri $Link -OutFile (Join-Path $FilePath $FileName) -SoftwareName $SoftwareItem.SoftwareName
    }
    catch {
      Write-Warning "$CurrentFileName - Error: $($_.Exception.Message)"
      return $Null # Do not try to install a failed download
    }
    if ($CurrentFileName -and ($CurrentFileName -ne $FileName)) {
      Write-Warning "-$CurrentFileName deleted!"
      Remove-Item -Path (Join-Path $FilePath $CurrentFileName) -Force -Recurse -ErrorAction SilentlyContinue
    }
    return $FileName
  }

  # ==========================================
  # OFFICE 365
  # ==========================================
  function Invoke-Office365Setup {
    param ([String]$SetupDirectory)

    if (-not ([System.Environment]::OSVersion.Platform -eq 'Win32NT')) {
      Write-Warning "Office365Setup is designed for Windows operating systems only. You are running $([System.Environment]::OSVersion.Platform). Skipping Office365 setup."
      return
    }

    $ConfigXml = @"
<Configuration>
  <Add OfficeClientEdition="64" Channel="Current">
    <Product ID="O365ProPlusRetail">
      <Language ID="MatchOS" />
      <Language ID="en-us" />
      <ExcludeApp ID="Access" />
      <ExcludeApp ID="Bing" />
      <ExcludeApp ID="Groove" />
      <ExcludeApp ID="Lync" />
      <ExcludeApp ID="OneDrive" />
      <ExcludeApp ID="OneNote" />
      <ExcludeApp ID="Outlook" />
      <ExcludeApp ID="Publisher" />
      <ExcludeApp ID="Teams" />
    </Product>
    <Product ID="ProofingTools">
      <Language ID="MatchOS" />
      <Language ID="en-us" />
    </Product>
  </Add>
  <Property Name="PinIconsToTaskbar" Value="FALSE" />
  <Property Name="FORCEAPPSHUTDOWN" Value="TRUE" />
  <Updates Enabled="TRUE" />
  <Display Level="Full" AcceptEULA="TRUE" />
  <Logging Level="Off" />
</Configuration>
"@
    # Check if setup.exe already exists
    $RootDirectory = $SetupDirectory | Split-Path -Parent | Split-Path -Parent
    if (Test-Path (Join-Path $RootDirectory "setup.exe")) {
      Write-Warning "Office Deployment Tool already exists in $RootDirectory. Skipping download."
      return
    }

    # Configure Registry for Office Experiment Configs (ECS) to prevent setup issues
    $RegPath = "HKCU:\SOFTWARE\Microsoft\Office\16.0\Common\ExperimentConfigs\Ecs"
    if (-not (Test-Path $RegPath)) {
      $Null = New-Item -Path $RegPath -ItemType Directory -Force
    }
    Set-ItemProperty -Path $RegPath -Name CountryCode -Value "std::wstring|US" -Force

    # Ensure the setup directory exists
    if (-not (Test-Path $SetupDirectory)) {
      $Null = New-Item $SetupDirectory -ItemType Directory
    }
    $ExtractPath = Join-Path $SetupDirectory "odt_temp_extract"
    Push-Location -Path $SetupDirectory
    try {
      # 1. Scrape the Microsoft download page for the latest ODT link
      $WebResult = Invoke-WebRequest -Uri $env:DOWNSTALL_OFFICE_ODT_URL -UseBasicParsing -UserAgent $Script:UserAgent -TimeoutSec $Script:TimeoutSec
      # Filter links to find the direct .exe download URL
      $DownloadUrl = $WebResult.Links | Where-Object { $_.href -like "*officedeploymenttool*.exe" } | Select-Object -ExpandProperty href -First 1
      if (-not $DownloadUrl) {
        throw "Unable to find the Office Deployment Tool download link on the page."
      }

      # 2. Download the tool
      $ExePath = Join-Path $SetupDirectory "officedeploymenttool.exe"
      Start-DownloadWithProgress -Uri $DownloadUrl -OutFile $ExePath -SoftwareName "Office Setup Tool"

      # 3. Extract into a temp folder to avoid file conflicts
      if (Test-Path $ExtractPath) {
        Remove-Item $ExtractPath -Recurse -Force
      }
      $Null = New-Item -Path $ExtractPath -ItemType Directory
      Start-Process -FilePath $ExePath -ArgumentList "/quiet /extract:`"$ExtractPath`"" -Wait

      # Move only the necessary setup.exe to the main directory
      $ExtractedSetup = Join-Path $ExtractPath "setup.exe"
      if (-not (Test-Path $ExtractedSetup)) {
        throw "Extraction failed: setup.exe not found in extracted files."
      }
      Move-Item -Path $ExtractedSetup -Destination $SetupDirectory -Force

      # 4. Generate the config.xml and begin downloading Office installation bits
      $ConfigXmlPath = Join-Path $SetupDirectory "config.xml"
      Set-Content -Path $ConfigXmlPath -Value $ConfigXml -Encoding UTF8
      $SetupExePath = Join-Path $SetupDirectory "setup.exe"
      Start-Process -FilePath $SetupExePath -ArgumentList "/download `"$ConfigXmlPath`"" -Wait
    }
    catch {
      Write-Warning "Office ODT Setup Error: $($_.Exception.Message)"
    }
    finally {
      # Cleanup: Remove installer and temp extraction folder
      Get-ChildItem -Path $SetupDirectory -Filter "officedeploymenttool*" | Remove-Item -Recurse -Force
      if (Test-Path $ExtractPath) {
        Remove-Item $ExtractPath -Recurse -Force
      }
      Pop-Location
    }
  }

  # ==========================================
  # POST-INSTALL
  # ==========================================
  function Invoke-PostInstallStep {
    param ([Object]$Step, [string]$DownloadDir)
    switch ($Step.Action) {
      "Shortcut" {
        $Src = $Null
        $Retry = 0
        while (-not $Src -and $Retry -lt 10) {
          $Src = if ($Step.From -eq "StartMenu") {
            Get-ChildItem -Path $Script:CommonPrograms -Filter $Step.File -Recurse -ErrorAction SilentlyContinue | Select-Object -First 1
          }
          else {
            Get-Item -Path (Join-Path $DownloadDir $Step.File) -ErrorAction SilentlyContinue
          }
          if (-not $Src) {
            Start-Sleep -Seconds 1; $Retry++
          }
        }
        if ($Src) {
          $DestName = if ($Step.Rename) { $Step.Rename } else { $Src.Name }
          Copy-Item -Path $Src.FullName -Destination (Join-Path $Script:CommonDesktop $DestName) -Force
        }
        else {
          Write-Warning "Invoke-PostInstall: Shortcut source '$($Step.File)' not found after 10 seconds."
        }
      }
      "Registry" {
        if (-not (Test-Path $Step.Path)) {
          $Null = New-Item -Path $Step.Path -ItemType Directory -Force -ErrorAction SilentlyContinue
        }
        Set-ItemProperty -Path $Step.Path -Name $Step.Name -Value $Step.Value -Force
      }
      "Service" {
        foreach ($ServiceName in $Step.Name) {
          Set-Service $ServiceName -StartupType $Step.State -ErrorAction SilentlyContinue
          if ($Step.Stop) {
            Stop-Service $ServiceName -Force -ErrorAction SilentlyContinue
          }
        }
      }
      "Copy" {
        # Destination may contain variables such as $Env:APPDATA
        $DestinationPath = $ExecutionContext.InvokeCommand.ExpandString($Step.Dest)
        $FoundFiles = Get-ChildItem -Path $DownloadDir -Filter $Step.Source -Recurse -Force -ErrorAction SilentlyContinue
        if ($FoundFiles) {
          if (-not (Test-Path $DestinationPath)) {
            $Null = New-Item -Path $DestinationPath -ItemType Directory -Force -ErrorAction SilentlyContinue
          }
          foreach ($File in $FoundFiles) {
            Copy-Item -Path $File.FullName -Destination $DestinationPath -Force -ErrorAction SilentlyContinue
          }
        }
      }
      "StopProcess" {
        foreach ($ProcessName in $Step.Name) {
          Get-Process -Name $ProcessName -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
        }
      }
      "Remove" {
        $RemovePath = $ExecutionContext.InvokeCommand.ExpandString($Step.Path)
        if (Test-Path $RemovePath) {
          Remove-Item -Path $RemovePath -Recurse -Force -ErrorAction SilentlyContinue
        }
      }
      "StartProcess" {
        Start-Process -FilePath $Step.FilePath -ArgumentList $Step.Arguments -Wait -ErrorAction SilentlyContinue
      }
    }
  }

  function Invoke-MasActivation {
    $OsMajor = [System.Environment]::OSVersion.Version.Major
    Write-Host "You have Windows $OsMajor"
    $Choice = Read-Host "Do you really want to download and execute the remote script? (Y/N)"
    if ($Choice -notmatch "^[yY]$") {
      Write-Host "Execution canceled by the user." -ForegroundColor Yellow
      return
    }
    Write-Host "Starting script..." -ForegroundColor Cyan
    $MasScript = [ScriptBlock]::Create((Invoke-RestMethod $env:DOWNSTALL_MAS_URL))
    if ($OsMajor -ge 10) {
      Write-Host "KMS38 windows activation and Office Ohook activation"
      & $MasScript /KMS38 /Ohook
    }
    else {
      Write-Host "KMS windows activation only"
      & $MasScript /KMS-WindowsOffice /KMS-RenewalTask
    }
  }

  function Update-EaesRate {
    param ([Object]$SoftwareItem, [string]$ArchivePath)
    $EaesPath = "${Env:ProgramFiles(x86)}\МНС\Плательщик ЕАЭС*\description"
    $SetupDir = $Null
    if (Test-Path $EaesPath) {
      $SetupDir = (Get-Item -Path $EaesPath -Force | Select-Object -First 1).FullName
    }
    else {
      foreach ($Drive in Get-AdditionalDriveRoots) {
        if ($Found = Get-ChildItem -Path "$Drive*" -Include $SoftwareItem.SetupPattern -Recurse -Force -ErrorAction Ignore) {
          $SetupDir = $Found | Select-Object -First 1 | Split-Path -Parent; break
        }
      }
    }
    if (-not $SetupDir) {
      Write-Warning "Can't find platelschik_eaes directory for rate update."
      return
    }
    Remove-Item (Join-Path $SetupDir "reduced_rate_nds.stbl") -Force -ErrorAction Ignore
    Remove-Item (Join-Path $SetupDir $SoftwareItem.SetupPattern) -Force -ErrorAction Ignore
    Write-Host "Extracting Eaes rate update to $SetupDir..."
    Expand-Archive -Path $ArchivePath -DestinationPath $SetupDir -Force -ErrorAction SilentlyContinue
  }

  function Update-RdpWrapIni {
    param ([Object]$SoftwareItem, [string]$FilePath)
    $RdpPath = Join-Path $Script:ProgramFiles "RDP Wrapper"
    $SetupDir = $Null
    if (Test-Path $RdpPath) {
      $SetupDir = $RdpPath
    }
    else {
      foreach ($Drive in Get-AdditionalDriveRoots) {
        if ($Found = Get-ChildItem -Path "$Drive*" -Directory -Recurse -Force -ErrorAction Ignore | Where-Object { $_.Name -match "RDP Wrapper" }) {
          $SetupDir = $Found.FullName | Select-Object -First 1; break
        }
      }
    }
    if (-not $SetupDir) {
      Write-Warning "Can't find RDPWrap directory."
      return
    }
    Stop-Service TermService -Force -ErrorAction SilentlyContinue
    Remove-Item (Join-Path $SetupDir $SoftwareItem.SearchPattern) -Force -ErrorAction SilentlyContinue
    Move-Item -Path $FilePath -Destination $SetupDir -Force -ErrorAction SilentlyContinue
    Start-Service TermService -ErrorAction SilentlyContinue
  }

  function Invoke-PostInstall {
    param (
      [Parameter(Mandatory = $true)] [Object]$SoftwareItem,
      [Parameter(Mandatory = $true)] [String]$DownloadDir,
      [Parameter(Mandatory = $true)] [String]$FileName
    )
    $SoftwareName = $SoftwareItem.SoftwareName
    $FullFilePath = Join-Path -Path $DownloadDir -ChildPath $FileName

    foreach ($Step in $SoftwareItem.PostInstall) {
      Invoke-PostInstallStep -Step $Step -DownloadDir $DownloadDir
    }

    # Special cases (switch -Wildcard runs every matching branch, e.g. "office365" also matches "office*")
    switch -Wildcard ($SoftwareName) {
      "mas" {
        Invoke-MasActivation
      }
      "office365" {
        $SetupPath = $DownloadDir | Split-Path -Parent | Split-Path -Parent
        Start-Process -FilePath (Join-Path $SetupPath "setup.exe") -ArgumentList "/configure `"$SetupPath\config.xml`"" -Wait
      }
      "office*" {
        foreach ($Shortcut in "Word.lnk", "Excel.lnk", "Powerpoint.lnk") {
          $ShortcutPath = Join-Path $Script:CommonPrograms $Shortcut
          if (Test-Path $ShortcutPath) {
            Copy-Item -Path $ShortcutPath -Destination $Script:CommonDesktop -Force
          }
        }
      }
      "true_image" {
        $Null = Set-Service afcdpsrv, syncagentsrv -StartupType Disabled -PassThru -Confirm:$false -ErrorAction SilentlyContinue | Stop-Service
      }
      "total_commander" {
        # Check native x64 path first, fallback to x86 path
        $Dest = Join-Path $Script:ProgramFiles "Total Commander"
        if (-not (Test-Path $Dest)) {
          $Dest = Join-Path $Script:ProgramFilesX86 "Total Commander"
        }
        $Null = Get-ChildItem -Path $DownloadDir -Include wincmd.key, TOTALCMD*.EXE -Recurse -Force -ErrorAction Ignore | Copy-Item -Destination $Dest -Force
      }
      "viber" {
        $Retry = 0
        while ((Get-Process | Where-Object Path -match "vibersetup" -ErrorAction SilentlyContinue) -and $Retry -lt 60) {
          Start-Sleep -Seconds 1; $Retry++
        }
        Get-Process | Where-Object Path -match "Viber" -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
      }
      "imagine_plugin_*" {
        $PluginDir = Join-Path $Script:LocalAppData "Imagine\Plugin"
        if (-not (Test-Path $PluginDir)) {
          $Null = New-Item -ItemType Directory -Path $PluginDir -Force -ErrorAction SilentlyContinue
        }
        Expand-Archive -Path $FullFilePath -DestinationPath $PluginDir -Force -ErrorAction SilentlyContinue
      }
      "ventoy_linux" {
        Write-Warning "$SoftwareName is just for Linux :)"
      }
      "platelschik_eaes_rate" {
        Update-EaesRate -SoftwareItem $SoftwareItem -ArchivePath $FullFilePath
      }
      "rdpwrap_ini" {
        Update-RdpWrapIni -SoftwareItem $SoftwareItem -FilePath $FullFilePath
      }
    }
  }

  # ==========================================
  # INSTALLATION
  # ==========================================
  function Expand-SoftwareArchive {
    # Returns $true when extraction was attempted with an available tool
    param ([string]$ArchivePath, [string]$DestDir, [string]$ArchiveArgs)
    switch -Regex ([System.IO.Path]::GetExtension($ArchivePath).ToLower()) {
      "\.zip$" {
        Write-Host "Extracting ZIP using built-in Expand-Archive..."
        Expand-Archive -Path $ArchivePath -DestinationPath $DestDir -Force -ErrorAction SilentlyContinue
        return $true
      }
      "\.(gz|tgz|tar)$" {
        Write-Host "Extracting GZ/TAR using built-in Windows tar.exe..."
        Start-Process -FilePath "tar.exe" -ArgumentList "-xf `"$ArchivePath`" -C `"$DestDir`"" -Wait -NoNewWindow -ErrorAction SilentlyContinue
        return $true
      }
      "\.(rar|7z)$" {
        $ProgramFilesPaths = @($env:ProgramFiles, ${env:ProgramFiles(x86)}) | Where-Object { $_ } | Select-Object -Unique
        $WinRarPath = $ProgramFilesPaths | ForEach-Object { Join-Path $_ "WinRAR\Winrar.exe" } | Where-Object { Test-Path $_ } | Select-Object -First 1
        $SevenZipPath = $ProgramFilesPaths | ForEach-Object { Join-Path $_ "7-Zip\7z.exe" } | Where-Object { Test-Path $_ } | Select-Object -First 1
        if ($WinRarPath) {
          $WinRarArgs = if ($ArchiveArgs) { "x -o+ $ArchiveArgs" } else { "x -o+" }
          Start-Process -FilePath $WinRarPath -ArgumentList "$WinRarArgs `"$ArchivePath`" `"$DestDir`"" -WindowStyle Hidden -Wait -ErrorAction SilentlyContinue
          return $true
        }
        if ($SevenZipPath) {
          Start-Process -FilePath $SevenZipPath -ArgumentList "x `"$ArchivePath`" -o`"$DestDir`" -y" -WindowStyle Hidden -Wait -ErrorAction SilentlyContinue
          return $true
        }
        Write-Warning "Cannot extract '.rar/.7z'. Please install WinRAR or 7-Zip first! (Windows 10 lacks native support)."
        return $false
      }
      default {
        Write-Warning "Unknown archive format: $([System.IO.Path]::GetExtension($ArchivePath))"
        return $false
      }
    }
  }

  function Install-ArchivePackage {
    param ([Object]$SoftwareItem, [string]$FullFilePath)
    $SoftwareName = $SoftwareItem.SoftwareName
    $ExtractSingleExe = [bool]$SoftwareItem.ExtractSingleExe
    $UseTempDir = $SoftwareItem.SetupPattern -or $ExtractSingleExe

    # Without SetupPattern/ExtractSingleExe the archive is simply unpacked to a folder on the desktop
    $DestDir = if ($UseTempDir) {
      Join-Path $Script:TempPath "temp_downstall_$SoftwareName"
    }
    else {
      Join-Path $Script:CommonDesktop $SoftwareName
    }
    $Null = New-Item -ItemType Directory -Force -Path $DestDir

    if (-not (Expand-SoftwareArchive -ArchivePath $FullFilePath -DestDir $DestDir -ArchiveArgs $SoftwareItem.ArchiveArgs)) {
      return
    }

    if ($SoftwareItem.SetupPattern) {
      $ExtractedItems = Get-ChildItem -Path (Join-Path $DestDir "*") -Include $SoftwareItem.SetupPattern -Recurse -Force
      if (-not $ExtractedItems) {
        Write-Warning "Setup pattern '$($SoftwareItem.SetupPattern)' not found in extracted archive."
      }
      else {
        $TargetFile = $ExtractedItems | Select-Object -First 1
        if ($ExtractSingleExe) {
          # Portable version: just copy to the desktop
          Copy-Item -Path $TargetFile.FullName -Destination $Script:CommonDesktop -Force -ErrorAction SilentlyContinue
          Write-Host "Copied $($TargetFile.Name) to Desktop."
        }
        else {
          Start-Installer -FilePath $TargetFile.FullName -Arguments $SoftwareItem.InstallArgs
          # Specific action for Avest
          if ($SoftwareName -eq "avest") {
            $AvestSetup = Get-ChildItem -Path (Join-Path $DestDir "*") -Include "setupAvCSPBel*.exe" -Recurse -Force | Select-Object -First 1
            if ($AvestSetup) {
              Start-Installer -FilePath $AvestSetup.FullName -Arguments "/verysilent /devices=avToken,avPass,iKey"
            }
          }
        }
      }
    }
    elseif ($ExtractSingleExe) {
      $FirstExe = Get-ChildItem $DestDir -Filter "*.exe" -Recurse | Select-Object -First 1
      if ($FirstExe) {
        Copy-Item -Path $FirstExe.FullName -Destination $Script:CommonDesktop -Force -ErrorAction SilentlyContinue
      }
    }

    if ($UseTempDir -and (Test-Path $DestDir)) {
      Remove-Item $DestDir -Recurse -Force -ErrorAction SilentlyContinue
    }
  }

  function Install-FilePackage {
    # Returns $false when the file was rejected (post-install steps are then skipped)
    param ([Object]$SoftwareItem, [string]$FullFilePath, [string]$FileName)
    if ($SoftwareItem.ExtractSingleExe) {
      if (Test-Path $FullFilePath) {
        Copy-Item -Path $FullFilePath -Destination $Script:CommonDesktop -Force -ErrorAction SilentlyContinue
      }
      return $true
    }
    # PROTECTION: Check for junk files (web pages instead of EXE)
    if ($FileName -match "\.(php|html|htm)$") {
      Write-Warning "File '$FileName' appears to be a web page, not an installer. Download failed or blocked by server."
      return $false
    }
    # PROTECTION: Strict check for the MZ magic bytes in executables
    if ($FileName -match "\.exe$" -and -not (Test-ExecutableHeader $FullFilePath)) {
      Write-Warning "File '$FileName' is not a valid executable (Missing MZ header). Download was corrupted or blocked by bot-protection."
      return $false
    }
    Start-Installer -FilePath $FullFilePath -Arguments $SoftwareItem.InstallArgs
    return $true
  }

  function Install-SoftwarePackage {
    param (
      [Parameter(Mandatory = $true)] [Object]$SoftwareItem,
      [Parameter(Mandatory = $true)] [String]$FilePath,
      [Parameter(Mandatory = $true)] [String]$FileName
    )
    $FullFilePath = Join-Path -Path $FilePath -ChildPath $FileName
    $SoftwareName = $SoftwareItem.SoftwareName
    Write-Warning "Install $SoftwareName"

    $BypassStandardInstall = [bool]($Script:CustomInstallOnly | Where-Object { $SoftwareName -like $_ })
    # Optional hook: its result decides whether the standard install is skipped
    $HookPath = Join-Path $PSScriptRoot "downstall+.ps1"
    if (Test-Path $HookPath) {
      $BypassStandardInstall = & $HookPath
    }

    if (-not $BypassStandardInstall) {
      if ($FileName -match "\.(zip|7z|rar|gz|tgz|tar)$") {
        Install-ArchivePackage -SoftwareItem $SoftwareItem -FullFilePath $FullFilePath
      }
      elseif (-not (Install-FilePackage -SoftwareItem $SoftwareItem -FullFilePath $FullFilePath -FileName $FileName)) {
        return
      }
    }
    Invoke-PostInstall -SoftwareItem $SoftwareItem -DownloadDir $FilePath -FileName $FileName
  }

  # ==========================================
  # DEPLOYMENT
  # ==========================================
  function Invoke-SoftwareDeployment {
    param ([Object]$SoftwareItem)
    $DirInfo = Find-TargetDirectory -SearchPattern $SoftwareItem.SearchPattern -DirectoryName $SoftwareItem.DirectoryName
    $FilePath = $DirInfo.FilePath
    $CurrentFileName = $DirInfo.FileName

    if ($SoftwareItem.SoftwareName -eq "office365") {
      Invoke-Office365Setup -SetupDirectory $FilePath
      $CurrentFileName = (Find-TargetDirectory -SearchPattern $SoftwareItem.SearchPattern -DirectoryName $SoftwareItem.DirectoryName).FileName
    }

    $LinkFileName = $CurrentFileName
    [string]$DownloadUrl = $SoftwareItem.DownloadUrl

    if ($DownloadUrl -and -not $InstallOnly) {
      # Resolve Yandex/Google/GitHub/web page links
      try {
        if ($DownloadUrl -match '\.yandex\.|yadi\.sk') {
          $Resolved = Resolve-YandexDownload -SoftwareItem $SoftwareItem -DownloadUrl $DownloadUrl -CurrentFileName $CurrentFileName
        }
        elseif ($DownloadUrl -match "drive\.google\.com/file/d") {
          $Resolved = Resolve-GoogleDriveDownload -DownloadUrl $DownloadUrl -CurrentFileName $CurrentFileName
        }
        elseif ($DownloadUrl -match "^https?://github\.com/([^/]+)/([^/]+)") {
          $Resolved = Resolve-GitHubDownload -SoftwareItem $SoftwareItem -RepoOwner $Matches[1] -RepoName $Matches[2].Replace(".git", "") -CurrentFileName $CurrentFileName
        }
        else {
          $Resolved = Resolve-WebPageDownload -SoftwareItem $SoftwareItem -DownloadUrl $DownloadUrl -CurrentFileName $CurrentFileName
          if (-not $Resolved) {
            return
          }
        }
      }
      catch {
        Write-Warning "'$($SoftwareItem.SoftwareName)': failed to resolve download link: $($_.Exception.Message)"
        $Resolved = @{ Link = $Null; FileName = $CurrentFileName }
      }

      $DownloadLink = $Resolved.Link
      if ($SoftwareItem.SoftwareName -eq "platelschik_eaes" -and $DownloadLink) {
        $DownloadLink = $DownloadLink.Replace(" ", "%20")
      }
      $LinkFileName = Sync-SoftwareFile -SoftwareItem $SoftwareItem -FilePath $FilePath -CurrentFileName $CurrentFileName -FileName $Resolved.FileName -Link $DownloadLink
    }

    # Install phase (with protection against empty filenames)
    if ($DownloadOnly) {
      return
    }
    if ([string]::IsNullOrWhiteSpace($LinkFileName)) {
      Write-Warning "Skipping installation of '$($SoftwareItem.SoftwareName)': File not found locally and download failed/unavailable."
    }
    else {
      Install-SoftwarePackage -SoftwareItem $SoftwareItem -FilePath $FilePath -FileName $LinkFileName
    }
  }
}

# ==========================================
# MAIN EXECUTION
# ==========================================
process {
  $Host.UI.RawUI.WindowTitle = "Downstall script 4 Windows $([char]0x00A9) poljik 2019-2026"
  # Enforce TLS 1.2 for PS 5.1 compatibility with modern HTTPS servers
  [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
  # Disable default progress bars for all native commands
  $ProgressPreference = "SilentlyContinue"

  if ($DownloadOnly -and $InstallOnly) {
    Write-Warning "ok, do nothing!"
    exit
  }

  # One-time recursive scan of the whole script root, reused by every software item
  # (avoids re-scanning the whole drive N times, once per software entry)
  $Script:AllFiles = @(Get-ChildItem -Path $PSScriptRoot -Recurse -Force -File -ErrorAction Ignore)
  $Script:AllDirs = @(Get-ChildItem -Path $PSScriptRoot -Recurse -Force -Directory -ErrorAction Ignore)

  $CheckDomain = if ($env:DOWNSTALL_CHECK_DOMAIN) { $env:DOWNSTALL_CHECK_DOMAIN } else { "google.com" }
  while (-not $InstallOnly -and -not ([System.Net.Dns]::GetHostAddresses($CheckDomain))) {
    $InstallOnly = $true
    Write-Warning "Internet is missing, -InstallOnly activated"
  }

  $SoftwareList = foreach ($FileName in "soft.json", "soft+.json") {
    $JsonPath = Join-Path $PSScriptRoot $FileName
    if (Test-Path $JsonPath) {
      Get-Content -Path $JsonPath -Raw | ConvertFrom-Json
    }
    elseif ($FileName -eq "soft.json") {
      Write-Warning "$FileName is missing"
    }
  }

  if (-not $InstallList) {
    $DownloadOnly = $true
    $InstallList = $SoftwareList.SoftwareName
  }
  if (-not $InstallOnly) {
    Update-DynamicSoftwareUrls -SoftwareArray $SoftwareList -ActiveInstalls $InstallList
  }

  foreach ($InstallName in $InstallList) {
    $TargetSoftware = $SoftwareList | Where-Object { $_.SoftwareName -eq $InstallName } | Select-Object -First 1
    if ($TargetSoftware) {
      Invoke-SoftwareDeployment -SoftwareItem $TargetSoftware
    }
  }
}
