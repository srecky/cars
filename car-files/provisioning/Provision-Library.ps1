<#
 Creates the metadata columns (and indexes) in the SharePoint document library.
 Column names, site and library are read from ../config.jsonc - single source of truth.

 Requires: PowerShell 7+, module PnP.PowerShell  (Install-Module PnP.PowerShell -Scope CurrentUser)
 Run as a user who is Owner of the site.   Usage:  ./Provision-Library.ps1
 NOTE: written against the PnP.PowerShell documentation; review and run on a test site first.
#>
param([string]$ConfigPath = (Join-Path $PSScriptRoot '..\config.jsonc'))

# strip full-line and trailing "  // comments" (config strings never contain " //")
$raw  = Get-Content $ConfigPath -Raw
$json = ($raw -split "`n" | ForEach-Object { $_ -replace '(^|\s)//.*$', '' }) -join "`n"
$cfg  = $json | ConvertFrom-Json

$siteUrl = "https://$($cfg.sharepoint.hostname)$($cfg.sharepoint.sitePath)"
$list    = $cfg.sharepoint.libraryName
$c       = $cfg.columns
Write-Host "Connecting to $siteUrl, library '$list'"
Connect-PnPOnline -Url $siteUrl -Interactive

function Add-Col($internal, $display, $type, $extra = '') {
  if (Get-PnPField -List $list -Identity $internal -ErrorAction SilentlyContinue) { Write-Host "exists: $internal"; return }
  $xml = "<Field Type=`"$type`" Name=`"$internal`" StaticName=`"$internal`" DisplayName=`"$display`" Indexed=`"TRUE`" $extra />"
  Add-PnPFieldFromXml -List $list -FieldXml $xml | Out-Null
  Write-Host "created: $internal"
}
Add-Col $c.vin                 'VIN'                       'Text'     'MaxLength="17"'
Add-Col $c.plate               'Car plate'                 'Text'     'MaxLength="20"'
Add-Col $c.serviceOrder        'Service order'             'Text'     'MaxLength="40"'
Add-Col $c.serviceOrderDate    'Service order date'        'DateTime' 'Format="DateOnly"'
Add-Col $c.serviceOrderDateKey 'Service order date (key)'  'Text'     'MaxLength="10"'
Add-Col $c.uploadDate          'Storage date'              'DateTime' 'Format="DateOnly"'

# file type: choice column, values from config.fileTypes.values
if (-not (Get-PnPField -List $list -Identity $c.fileType -ErrorAction SilentlyContinue)) {
  $vals = @($cfg.fileTypes.values); if ($vals -notcontains $cfg.fileTypes.fallback) { $vals += $cfg.fileTypes.fallback }
  $choices = ($vals | ForEach-Object { '<CHOICE>' + [System.Security.SecurityElement]::Escape($_) + '</CHOICE>' }) -join ''
  $xml = "<Field Type=`"Choice`" Name=`"$($c.fileType)`" StaticName=`"$($c.fileType)`" DisplayName=`"File type`" Format=`"Dropdown`" Indexed=`"TRUE`"><CHOICES>$choices</CHOICES></Field>"
  Add-PnPFieldFromXml -List $list -FieldXml $xml | Out-Null
  Write-Host "created: $($c.fileType)"
} else { Write-Host "exists: $($c.fileType) (manage choices in SharePoint: library settings > column; the app picks them up)" }

# show the columns in the default view
foreach ($n in @($c.vin, $c.plate, $c.serviceOrder, $c.serviceOrderDate, $c.uploadDate, $c.fileType)) {
  try { Add-PnPField -List $list -Field $n | Out-Null } catch { }   # no-op if already in the view
}
Write-Host "Done. Grant the Hedin users Contribute (upload) / Read (search only) on the site."
