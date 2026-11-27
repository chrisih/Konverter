# Konverter

Konverter wird von einer WPF-Anwendung zu einer selbst gehosteten Web-App mit .NET 10 migriert. Die bestehende [Desktop-Solution](./Konverter.sln) bleibt erhalten. Der neue Anwendungsteil liegt in der separaten [Web-Solution](./Konverter.Web.slnx).

## Web-App starten

Voraussetzung ist ein stabiles .NET SDK 10.0.404 entsprechend [global.json](./global.json). Auf dem bisherigen Entwicklungsrechner wurde es zusätzlich unter `%LOCALAPPDATA%/Konverter/dotnet` installiert. Das Hilfsskript bevorzugt diese lokale Installation und verwendet sonst `dotnet` aus PATH.

Aus dem Repository-Verzeichnis in PowerShell:

```powershell
./tools/Invoke-Dotnet.ps1 build Konverter.Web.slnx -c Release
./tools/Invoke-Dotnet.ps1 run --project src/Konverter.Web --no-launch-profile --urls http://127.0.0.1:5080
```

Auf anderen Systemen mit passendem SDK dieselben Argumente direkt mit `dotnet` ausführen. Die App ist danach unter <http://127.0.0.1:5080> erreichbar.

## Aktueller Funktionsumfang

- Deutsche Blazor-Web-App mit Interactive Server und lokal ausgeliefertem MudBlazor.
- Ablaufpunkte bearbeiten, hinzufügen, duplizieren, entfernen und mit Auf-/Ab-Schaltflächen umordnen.
- Manuelle Texte sowie automatische Lied- und Psalmauflösung aus dem bisherigen eingebetteten EVT-Katalog.
- Textuelle Kontrolle der Folienaufteilung für Stream und Beamer; noch keine visuelle PowerPoint-Vorschau.
- Validierung fehlender Medien, nicht vorhandener Strophen und unbekannter Layouts.

**Entwürfe bleiben nur in der aktuellen Browsersitzung.** Datenbank, Anmeldung, Medienbibliothek, Dropbox-Webanbindung und PPTX-Export sind noch nicht implementiert. Der Stand dient der lokalen Entwicklung und fachlichen Erprobung. Die Beispiel-Compose-Konfiguration bindet deshalb ausschließlich an die lokale Netzwerkschnittstelle.

## Tests und Linux-Publish

```powershell
./tools/Invoke-Dotnet.ps1 test Konverter.Web.slnx -c Release
./tools/Invoke-Dotnet.ps1 publish src/Konverter.Web -c Release -r linux-x64 --self-contained false -o artifacts/linux-x64
```

Die Tests nutzen xUnit und VSTest. Sie prüfen unter anderem echte Katalogdaten, Sonderkennungen, ungültige Auswahlbereiche, Vierergruppen bei Psalmen, zielabhängige Zeilenumbrüche, atomare Fehlerbehandlung und die unveränderten Vorlagen anhand ihrer SHA256-Werte. Ein Linux-Publish auf Windows ersetzt keinen Linux-Laufzeittest.

Das Referenzmanifest lässt sich reproduzierbar aktualisieren:

```powershell
./tools/Get-ReferenceManifest.ps1 -OutputPath tests/Fixtures/reference-templates.json
```

## Container

```shell
docker compose up --build
```

Die Beispielkonfiguration startet genau einen Container auf <http://127.0.0.1:8080>. Für den aktuellen flüchtigen Stand wird noch kein Datenvolume verwendet. Der spätere persistente Betrieb und Renderer werden gemäß M05, M09 und M13 ergänzt. Der Docker-Build wurde auf dem bisherigen Entwicklungsrechner mangels Docker-Laufzeit noch nicht ausgeführt.

## Migration fortsetzen

Der [Migrationsplan](./docs/Migrationsplan-Web-Net10.md) definiert Architektur und Abnahme. Das [Umsetzungsprotokoll](./docs/Umsetzungsprotokoll-Web.md) hält erledigte Schritte, tatsächliche Prüfungen und offene Voraussetzungen fest. Nächster Schwerpunkt ist M01: Rendering mit den realen Vorlagen im Zielcontainer nachweisen. Parallel kann M05 die Speicherung und Anmeldung vorbereiten.
