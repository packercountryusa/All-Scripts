#   MgGraph
#   Functional
# New MgGraph (Personal Cert)
$mgGraphAppClientID = '3ab1ad98-8ae8-40f7-8f88-8d0074067f25'
$tenantId = 'a85451e1-7128-4831-bafb-5c450a529c98'
$mgGraphCertThumbPrint = "F633D921AA3FBE0F8C22B5F064C8126F033825F6"
Connect-MgGraph -ClientId $mgGraphAppClientID -TenantId $tenantId -CertificateThumbprint $mgGraphCertThumbPrint -NoWelcome

$exchAppClientID = "9de8d0a6-44eb-48c1-b685-0e4ed7a28ad8" # Application (client) ID
$exchCertThumbPrint = "CCF4A996A240657EBFD9243C004CD4AC0184FABF"
$domain = "shoptikalllc.onmicrosoft.com"
Connect-ExchangeOnline -AppID $exchAppClientID -CertificateThumbPrint $exchCertThumbPrint -Organization $domain -ShowBanner:$false

#   PnP SharePoint PowerShell App
#   Functional
$siteUrl = "https://shoptikalllc-admin.sharepoint.com"
$pnpAppClientID = "84a8263a-a70b-428e-9a6a-d45cf1ce6ceb"
$domain = "shoptikalllc.onmicrosoft.com"
$pnpAppThumbPrint = "1F1899EED4FEAC64E2AF35D72E1559ECFA69136B"
Connect-PnPOnline -Url $siteUrl -ClientId $pnpAppClientID -Thumbprint $pnpAppThumbPrint -Tenant $domain

