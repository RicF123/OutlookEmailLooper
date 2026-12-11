# OutlookEmailLooper

Windows-App für Einzelmails über Outlook Classic mit BCC-Adressen aus Excel oder manueller Eingabe.

## Build und Releases

Lokal unter Windows mit .NET Framework 4.8 als Build-Umgebung:

```powershell
./build.ps1 -Version 5.0.0
```

Der Workflow erstellt bei einem Tag wie `v5.0.0` ein GitHub-Release mit `OutlookEmailLooper.exe`. Die App fragt beim Start und über **Updates prüfen** das neueste stabile Release in `RicF123/OutlookEmailLooper` ab. Beim Klick auf **Update verfügbar** kann der Download im Browser geöffnet werden. Die heruntergeladene EXE wird manuell gestartet.

Für die Abfrage ohne Anmeldung müssen Repository und Releases öffentlich erreichbar sein.
