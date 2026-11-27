# Konverter

Konverter wird von einer WPF-Anwendung zu einer selbst gehosteten Web-App mit .NET 10 migriert. Die bestehende [Desktop-Solution](./Konverter.sln) bleibt erhalten. Der neue Anwendungsteil liegt in der separaten [Web-Solution](./Konverter.Web.slnx).

## Web-App starten

Voraussetzung ist ein stabiles .NET SDK 10.0.404 entsprechend [global.json](./global.json). Auf dem bisherigen Entwicklungsrechner wurde es zusätzlich unter `%LOCALAPPDATA%/Konverter/dotnet` installiert. Das Hilfsskript bevorzugt diese lokale Installation und verwendet sonst `dotnet` aus PATH.

Beim ersten Start das Administratorkonto konfigurieren. Die Passwortdatei liegt außerhalb des Repositorys und enthält nur das gewünschte Passwort (mindestens zwölf Zeichen mit Groß-/Kleinbuchstaben, Ziffer und Sonderzeichen):

```powershell
$env:BootstrapAdmin__UserName = 'admin'
$env:BootstrapAdmin__PasswordFile = 'C:/secure/konverter-admin-password.txt'
```

Alternativ unterstützt die Anwendung `BootstrapAdmin__Password` als Umgebungsvariable. Zugangsdaten nicht in versionierte Konfigurationsdateien schreiben. Sobald ein Konto existiert, wird die Bootstrap-Konfiguration ignoriert; ein Neustart setzt keine Passwörter zurück. Ohne konfigurierte Zugangsdaten startet die App mit gesperrtem Planbereich, aber ohne automatisch angelegtes Konto.

Aus dem Repository-Verzeichnis in PowerShell:

```powershell
./tools/Invoke-Dotnet.ps1 build Konverter.Web.slnx -c Release
./tools/Invoke-Dotnet.ps1 run --project src/Konverter.Web --no-launch-profile --urls http://127.0.0.1:5080
```

Auf anderen Systemen mit passendem SDK dieselben Argumente direkt mit `dotnet` ausführen. Die App ist danach unter <http://127.0.0.1:5080> erreichbar.

## Aktueller Funktionsumfang

- Deutsche Blazor-Web-App mit Interactive Server und lokal ausgeliefertem MudBlazor.
- Lokale Anmeldung mit Administrator- und Bearbeiterrolle; Administratoren können weitere Konten anlegen. Es gibt keine öffentliche Registrierung.
- Persistente Planübersicht: Pläne erstellen, kopieren und archivieren.
- Ablaufpunkte bearbeiten, hinzufügen, duplizieren, entfernen und mit Auf-/Ab-Schaltflächen umordnen.
- Namen, Datum und Einträge ausdrücklich speichern; Status „Ungespeicherte Änderungen“, „Speichert“ und „Gespeichert“. Konflikte zwischen Bearbeitern verhindern ein stilles Überschreiben. Eingaben können bewusst verworfen werden.
- Manuelle Texte sowie automatische Lied- und Psalmauflösung aus dem bisherigen eingebetteten EVT-Katalog.
- Textuelle Kontrolle der Folienaufteilung für Stream und Beamer; noch keine visuelle PowerPoint-Vorschau.
- Validierung fehlender Medien, nicht vorhandener Strophen und unbekannter Layouts.
- Medienbibliothek mit unveränderlichen Versionen für PNG/JPEG, PPT/PPTX und POTX/PPTX-Vorlagen; geschützte Downloads und konkrete Zuordnung im Plan.
- Vorlagenprüfung direkt aus Open XML: Folienmaße, Layouts, Platzhalter und Schriftarten. Beide Originalvorlagen werden beim ersten Start übernommen.
- Exportaufträge je Ablauf vorbereiten, anzeigen und abbrechen. Ein Auftrag speichert die konkrete Planrevision, bereits aufgelöste Texte und Dateiversionen dauerhaft. Die automatische Verarbeitung und Ergebnisdownloads sind noch nicht angebunden.

**Speichern erfolgt über „Ablauf speichern“; Auto-Speichern ist noch nicht aktiv.** Noch nicht gespeichert eingegebene Änderungen können beim Schließen der Sitzung verloren gehen; beim Verlassen wird gewarnt. Dropbox-Webanbindung und PPTX-Export aus der Oberfläche fehlen noch. Die Beispiel-Compose-Konfiguration bindet ausschließlich an die lokale Netzwerkschnittstelle; die vollständige Betriebsabnahme steht noch aus.

## Daten und Migrationen

SQLite-Datenbank und Data-Protection-Schlüssel liegen standardmäßig im nicht versionierten `App_Data`-Verzeichnis des Webprojekts. `Storage__DataPath` setzt einen anderen absoluten Datenpfad. Pro Datenverzeichnis ist eine App-Instanz vorgesehen. Schlüssel und Datenbank müssen gemeinsam erhalten bleiben, damit bestehende Anmeldungen nach einem Neustart funktionieren.

Die Anwendung wendet vorhandene EF-Core-Migrationen beim Start an. Vor späteren Schema-Upgrades und jedem Restore die App stoppen und das gesamte Datenverzeichnis einschließlich eventuell vorhandener SQLite-WAL-/SHM-Dateien und Schlüssel konsistent sichern. Container-Daten liegen im benannten Volume; ein Imagewechsel löscht dieses nicht. Der vollständige Backup-/Restore-Nachweis gehört weiterhin zu M13.

Für neue Migrationen sind die EF-Werkzeuge festgelegt:

```powershell
./tools/Invoke-Dotnet.ps1 tool restore
./tools/Invoke-Dotnet.ps1 ef migrations add NAME --project src/Konverter.Infrastructure --output-dir Storage/Migrations
```

Die Design-Time-Factory verwendet keinen laufenden Benutzer-Datenbestand. Für normale Starts ist die EF-CLI nicht erforderlich.

Die Auftragsverwaltung ist über „Exportaufträge“ im Ablauf erreichbar. Vor dem Vorbereiten den Ablauf speichern. Beide Vorlagen und gültige Folieninhalte sind erforderlich; veraltete Revisionen und archivierte Pläne werden abgewiesen. Wartende Aufträge bleiben nach einem Neustart erhalten. Ein Abbruch beendet einen wartenden Auftrag sofort; für einen laufenden Auftrag wird ein Abbruchwunsch gespeichert. Die bereits vorhandenen Worker-Schnittstellen verwenden atomare Reservierungen mit Ablaufzeit. Ein abgelaufener Auftrag wird bei der späteren Worker-Wiederherstellung als unterbrochen markiert und nicht automatisch erneut gestartet. Der RenderWorker führt derzeit weiterhin ausschließlich die separate Renderingprobe aus.

## Tests und Linux-Publish

```powershell
./tools/Invoke-Dotnet.ps1 test Konverter.Web.slnx -c Release
./tools/Invoke-Dotnet.ps1 publish src/Konverter.Web -c Release -r linux-x64 --self-contained false -o artifacts/linux-x64
```

Die Tests nutzen xUnit und VSTest. Neben Katalogdaten und Folienregeln prüfen sie echte SQLite-Migrationen, Reihenfolge und Metadaten beim Wiederöffnen, konkurrierende Schreibzugriffe und Transaktionsrollback. HTTP-Integrationstests prüfen Anmeldung, Rollen, CSRF-Schutz, Lockout, Kontenerstellung und Neustarts mit erhaltenen Cookies und Daten. Ein Linux-Publish auf Windows ersetzt keinen Linux-Laufzeittest.

Das Referenzmanifest lässt sich reproduzierbar aktualisieren:

```powershell
./tools/Get-ReferenceManifest.ps1 -OutputPath tests/Fixtures/reference-templates.json
```

## Container

```shell
export KONVERTER_ADMIN_PASSWORD_FILE=/absoluter/pfad/admin-password.txt
docker compose up --build
```

Die Beispielkonfiguration startet genau einen Container auf <http://127.0.0.1:8080>. Sie bindet die Passwortdatei als Secret ein und speichert Daten und Schlüssel im Volume `konverter-data` unter `/data`. Der initiale Benutzername ist `admin` und lässt sich mit `KONVERTER_ADMIN_USER` ändern. Der Renderer wird gemäß M01/M08 ergänzt. Der Docker-Build wurde auf dem bisherigen Entwicklungsrechner mangels Docker-Laufzeit noch nicht ausgeführt.

## Migration fortsetzen

Der [Migrationsplan](./docs/Migrationsplan-Web-Net10.md) definiert Architektur und Abnahme. Das [Umsetzungsprotokoll](./docs/Umsetzungsprotokoll-Web.md) hält erledigte Schritte, tatsächliche Prüfungen und offene Voraussetzungen fest. Nächster Schwerpunkt ist M01: Rendering mit den realen Vorlagen im Zielcontainer nachweisen. Danach folgen dauerhafte Renderaufträge und Export/Vorschau in der Weboberfläche.

## Rendering ohne Office erproben

Der separate RenderWorker erprobt Aspose.Slides 26.11 für alle zehn Layouttypen, Lied-/Psalmtexte und importierte PPTX/PPT/PNG-Dateien. Die Web-App enthält diese Engine noch nicht. Ohne Lizenz läuft die Probe mit Einschränkungen und Wasserzeichen; eine Produktionsentscheidung ist damit nicht getroffen.

```powershell
./tools/Invoke-Dotnet.ps1 run --project src/Konverter.RenderWorker -c Release -- probe . artifacts/render-probe
```

Pro Lauf entsteht ein eigenes Verzeichnis mit zwei Präsentationen, PNG-Vorschauen und einem JSON-Bericht mit Laufzeit, Speicherhöchststand und Schriftartersetzungen. Unter Windows wurden je 17 Folien und Vorschauen erfolgreich erzeugt. Der visuelle Vergleich mit Office und die Linux-Abnahme stehen aus. Insbesondere fehlte bei der Probe „KG Broken Vessels Sketch“.

Für die noch ausstehende Linux-Probe gibt es ein separates [Dockerfile](./Dockerfile.render-probe):

```shell
docker build -f Dockerfile.render-probe -t konverter-render-probe .
docker volume create konverter-render-probe
docker run --rm -v konverter-render-probe:/out konverter-render-probe
```

Erforderliche Schriftdateien können schreibgeschützt nach `/fonts` gemountet und über `KONVERTER_FONT_DIRECTORY=/fonts` geladen werden. Eine vorhandene passende Lizenz lässt sich schreibgeschützt einbinden und über `KONVERTER_ASPOSE_LICENSE=/license/Aspose.Slides.lic` laden. Rechte zur Nutzung der Schriftdateien und Lizenz müssen vorliegen. Der Probecontainer ist noch nicht lokal gebaut oder ausgeführt worden.

Uploads sind auf 32 MiB begrenzt. Vorlagen und PPTX werden auf Paketstruktur, Makros und externe Beziehungen geprüft; Bilder auf Signatur, Header und Größenbegrenzung. Das ersetzt keine vollständige Bilddecodierung. Legacy-PPT wird beim Upload zunächst auf den OLE-Dateirahmen geprüft und erst durch den Renderer vollständig geöffnet. Hochgeladene Dateien liegen gemeinsam mit der Datenbank und den Schlüsseln im Datenverzeichnis und gehören ins Backup. Neue Dateiversionen ändern bestehende Pläne nicht; eine Löschfunktion gibt es bisher nicht.
