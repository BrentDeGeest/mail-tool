# Lets your phone reach Mail Swipe on your home Wi-Fi. Run as administrator (Windows asks once).
# 1) Current Wi-Fi -> Private network (home networks should be Private, not Public)
# 2) Firewall: allow ONLY port 8765, ONLY python.exe, ONLY on Private networks
$wifi = (Get-NetConnectionProfile | Where-Object { $_.InterfaceAlias -like "*Wi-Fi*" } | Select-Object -First 1).Name
Set-NetConnectionProfile -Name $wifi -NetworkCategory Private
$python = (Get-Command python).Source
Remove-NetFirewallRule -DisplayName "Mail Swipe (phone)" -ErrorAction SilentlyContinue
New-NetFirewallRule -DisplayName "Mail Swipe (phone)" -Direction Inbound -Action Allow -Protocol TCP -LocalPort 8765 `
  -Program $python -Profile Private | Out-Null
"Done: '$wifi' is Private, port 8765 open for Mail Swipe."
