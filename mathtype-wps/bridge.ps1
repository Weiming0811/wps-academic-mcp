param([ValidateSet('list','insert','right','replace')][string]$Action)
# Both entry points use the same WPS session and OLE conversion safeguards.
& "$PSScriptRoot\native.ps1" -Action $Action
