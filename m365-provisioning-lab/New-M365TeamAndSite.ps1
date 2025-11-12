param(
  [Parameter(Mandatory)] [string] $TeamName,
  [string[]] $OwnerUpns = @(),
  [string[]] $MemberUpns = @()
)

# Auth (choose one approach)
# Connect-MgGraph -Scopes "Group.ReadWrite.All","User.Read.All","Sites.FullControl.All"
# or app-only: Connect-MgGraph -ClientId $env:GRAPH_CLIENT_ID -TenantId $env:GRAPH_TENANT_ID -CertificateThumbprint $env:GRAPH_CERT_THUMB

Select-MgProfile -Name "v1.0"

function Invoke-GraphPaged {
  param([ScriptBlock] $FirstPageBlock)
  $page = & $FirstPageBlock
  foreach ($item in $page.Value) { $item }
  while ($page.'@odata.nextLink') {
    $page = Invoke-MgGraphRequest -Method GET -Uri $page.'@odata.nextLink'
    foreach ($item in $page.Value) { $item }
  }
}

function Invoke-GraphWithRetry {
  param([string] $Method, [string] $Uri, $Body = $null)
  $maxAttempts = 6
  $attempt = 0
  do {
    try {
      if ($Body) { return Invoke-MgGraphRequest -Method $Method -Uri $Uri -Body $Body -ContentType "application/json" }
      else       { return Invoke-MgGraphRequest -Method $Method -Uri $Uri }
    } catch {
      $resp = $_.Exception.Response
      if ($resp.StatusCode -eq 429 -or $resp.StatusCode -ge 500) {
        $retryAfter = $resp.Headers["Retry-After"]
        if (-not $retryAfter) { $retryAfter = [Math]::Pow(2,[Math]::Min($attempt,5)) }
        Start-Sleep -Seconds [int]$retryAfter
        $attempt++
      } else { throw }
    }
  } while ($attempt -lt $maxAttempts)
  throw "Failed after $maxAttempts attempts"
}

# 1) Create M365 Group + Team
$groupBody = @{
  displayName = $TeamName
  mailEnabled = $true
  mailNickname = $TeamName -replace '\s',''
  securityEnabled = $false
  groupTypes = @("Unified")
} | ConvertTo-Json

$group = Invoke-GraphWithRetry -Method POST -Uri "https://graph.microsoft.com/v1.0/groups" -Body $groupBody
Write-Host "[OK] Created Microsoft 365 Group '$($group.displayName)' (id: $($group.id))"

# Teamify the group
Invoke-GraphWithRetry -Method PUT -Uri "https://graph.microsoft.com/v1.0/groups/$($group.id)/team" -Body (@{
  memberSettings = @{ allowCreateUpdateChannels = $true }
} | ConvertTo-Json)
Write-Host "[OK] Team provisioned"

# 2) Add owners/members
foreach ($upn in $OwnerUpns) {
  $user = Get-MgUser -Filter "userPrincipalName eq '$upn'"
  New-MgGroupOwnerByRef -GroupId $group.id -BodyParameter @{ "@odata.id" = "https://graph.microsoft.com/v1.0/users/$($user.Id)" } | Out-Null
}
foreach ($upn in $MemberUpns) {
  $user = Get-MgUser -Filter "userPrincipalName eq '$upn'"
  New-MgGroupMemberByRef -GroupId $group.id -BodyParameter @{ "@odata.id" = "https://graph.microsoft.com/v1.0/directoryObjects/$($user.Id)" } | Out-Null
}
Write-Host "[OK] Owners/Members added"

# 3) Pagination demo
$allUsers = @()
$first = { Invoke-MgGraphRequest -Method GET -Uri "https://graph.microsoft.com/v1.0/users?`$top=999" }
$allUsers += Invoke-GraphPaged -FirstPageBlock $first
Write-Host "[OK] Pagination demo: Enumerated $($allUsers.Count) users"

# 4) Placeholder: retention label assignment
# NOTE: Requires your own label IDs and Site/Drive context. Add your org values here.
# Write-Host "[INFO] Apply label 'Confidential' to default doc library (placeholder)"
