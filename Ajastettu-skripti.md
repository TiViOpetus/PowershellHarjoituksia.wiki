# Powershell-skriptien ajastaminen
Windows Schedulerilla voi suorittaa skriptejä aikataulun mukaan. Seuraavassa skriptissä haetaan ryhmien ja käyttjien tiedot viikoittain tiistaisin klo 11.45. 

```powershell
# Ajastettu ryhmien ja käyttäjien dokumentointi CSV-tiedostoon

# Polku ajastetusti ajettavaan skriptiin
$Skripti = "C:\Users\Administrator\Documents\DocumentGroupsAndUsers.ps1"

# Polku PowerShell-tulkiin
$PSPath = "C:\Windows\System32\WindowsPowerShell\v1.0\powershell.exe"

# Luodaan uusi suoritettava toiminto (Action)
$Toiminto = New-ScheduledTaskAction -Execute $PSPath -Argument "-NonInteractive -NoLogo -NoProfile -File $Skripti"

# Luodaan uusi aikataulu (käynnistin - trigger)
$Aloitus = New-ScheduledTaskTrigger -Weekly -DaysOfWeek Tuesday -At "11:45"

# Luodaan uusi työ (Task) ajastimen työjonoon
$Työ = New-ScheduledTask -Action $Toiminto -Trigger $Aloitus -Settings(New-ScheduledTaskSettingsSet)

# Työ on lopuksi rekisteröitävä työjonoon
$Työ | Register-ScheduledTask -TaskName "GroupDocumentation" -User "dokumentointi" -Password "Q2werty7"
```