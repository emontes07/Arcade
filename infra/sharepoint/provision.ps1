Param(
  [Parameter(Mandatory = $false)]
  [string]$SiteUrl
)

$ErrorActionPreference = "Stop"

$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$rootDir = Resolve-Path (Join-Path $scriptDir "../..")

if ($SiteUrl) {
  $env:SITE_URL = $SiteUrl
}

Set-Location $rootDir
node "infra/sharepoint/provision.js"
