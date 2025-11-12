# M365 Provisioning Lab (PowerShell + Microsoft Graph)

**What it does**  
Creates a Microsoft 365 Team + connected SharePoint site, assigns owners/members, and demonstrates:
- Pagination for large Microsoft Graph collections
- Throttling-safe requests (429 w/ Retry-After)
- Placeholders for retention labels/sensitivity (documented as notes)

**Role relevance**  
Automates Teams/SharePoint provisioning end-to-end with Graph—exactly the M365 collab workflow (IT admin/automation engineer).

**Assumptions**  
- App-only auth permitted (Entra ID app reg) or delegated auth with consent.
- Permissions: `Group.ReadWrite.All`, `User.Read.All`, `Sites.FullControl.All` (adjust per org policy).
- You’ve installed the Microsoft Graph PowerShell SDK: `Install-Module Microsoft.Graph -Scope CurrentUser`.

**How to run**
```powershell
pwsh ./New-M365TeamAndSite.ps1 -TeamName "Test Team" -OwnerUpns "owner1@contoso.com","owner2@contoso.com" -MemberUpns "m1@contoso.com","m2@contoso.com"
```

**Sample output**
```
[OK] Created Microsoft 365 Group 'Test Team' (id: 1234...)
[OK] Team provisioned and owners/members added
[OK] Connected site URL: https://contoso.sharepoint.com/sites/TestTeam-1234
[OK] Pagination demo: Enumerated 4,216 users in 5 pages
[OK] Throttle handling demo: observed 429 -> honored Retry-After 3s -> resumed
```

**Notes on labels/retention**  
This lab includes a placeholder section you can extend with your own label GUIDs and retention policy IDs. (See comments in script.)


