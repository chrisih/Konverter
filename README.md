# Konverter

Konverter wird von einer WPF-Anwendung zu einer selbst gehosteten Web-App mit .NET 10 migriert. Die bestehende [Desktop-Solution](./Konverter.sln) bleibt erhalten. Der neue Anwendungsteil liegt in der separaten [Web-Solution](./Konverter.Web.slnx).

## Web-App starten

Das per [global.json](./global.json) festgelegte .NET SDK muss installiert sein. Das Hilfsskript verwendet die private Installation unter `%LOCALAPPDATA%/Konverter/dotnet`, wenn dort genau die gepinnte SDK-Version verfügbar ist; andernfalls verwendet es `dotnet` aus PATH, sodass `global.json` dessen Roll-forward-Regel anwendet.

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
- Textuelle Kontrolle der Folienaufteilung für Stream und Beamer; nach Rendering zusätzlich PNG-Vorschauen der erzeugten Präsentationen.
- Validierung fehlender Medien, nicht vorhandener Strophen und unbekannter Layouts.
- Medienbibliothek mit unveränderlichen Versionen für PNG/JPEG, PPT/PPTX und POTX/PPTX-Vorlagen; geschützte Downloads und konkrete Zuordnung im Plan.
- Vorlagenprüfung direkt aus Open XML: Folienmaße, Layouts, Platzhalter und Schriftarten. Beide Originalvorlagen werden beim ersten Start übernommen.
- Exportaufträge je Ablauf erstellen, anzeigen und abbrechen. Bei aktiviertem Rendering verarbeitet ein getrennter Workerprozess beide Ziele; geschützte PPTX-Downloads und PNG-Vorschauen stehen nach erfolgreichem Abschluss bereit. Ein Auftrag speichert Planrevision, aufgelöste Texte und Dateiversionen dauerhaft.

**Speichern erfolgt über „Ablauf speichern“ oder zuschaltbares Autosave nach 1,5 Sekunden Eingabepause.** Konflikte stoppen Autosave und erhalten die Eingaben. Rückgängig/Wiederholen behält bis zu 50 Bearbeitungsstände in der Sitzung. Ablaufpunkte lassen sich ziehen oder mit den Pfeilschaltflächen umordnen. Die Liedsuche findet Titel und EG-Nummern; die Strophenauswahl bleibt bearbeitbar. Ungespeicherte Eingaben werden beim Verlassen geschützt. Die vollständige fachliche Abnahme steht noch aus.

Excel-Altpläne lassen sich über „Excel-Plan importieren“ prüfen und als neue Pläne übernehmen. Dropbox-Dateien können nach administrativer Verbindung als feste lokale Dateiversionen übernommen werden. Einzelheiten und Betriebsverfahren stehen in der [Betriebsanleitung](./docs/Betrieb-Web.md).

## Daten und Migrationen

SQLite-Datenbank und Data-Protection-Schlüssel liegen standardmäßig im nicht versionierten `App_Data`-Verzeichnis des Webprojekts. `Storage__DataPath` setzt einen anderen absoluten Datenpfad. Pro Datenverzeichnis ist eine App-Instanz vorgesehen. Schlüssel und Datenbank müssen gemeinsam erhalten bleiben, damit bestehende Anmeldungen nach einem Neustart funktionieren.

Die Anwendung wendet vorhandene EF-Core-Migrationen beim Start an. Vor späteren Schema-Upgrades und jedem Restore die App stoppen und das gesamte Datenverzeichnis einschließlich eventuell vorhandener SQLite-WAL-/SHM-Dateien und Schlüssel konsistent sichern. Container-Daten liegen im benannten Volume; ein Imagewechsel löscht dieses nicht. Ein Linux-Test mit Wegwerf-Volume hat Plan, Anmeldung und Schlüssel über Neustart und einen vollständigen Archiv-Restore in ein frisches Volume erhalten. Das ersetzt keine dokumentierte Produktions-Backup-Prozedur; deren Betriebsabnahme bleibt Teil von M13.

Für neue Migrationen sind die EF-Werkzeuge festgelegt:

```powershell
./tools/Invoke-Dotnet.ps1 tool restore
./tools/Invoke-Dotnet.ps1 ef migrations add NAME --project src/Konverter.Infrastructure --output-dir Storage/Migrations
```

Die Design-Time-Factory verwendet keinen laufenden Benutzer-Datenbestand. Für normale Starts ist die EF-CLI nicht erforderlich.

Die Auftragsverwaltung ist über „Exportaufträge“ im Ablauf erreichbar. Vor dem Export den Ablauf speichern. Beide Vorlagen und gültige Folieninhalte sind erforderlich; veraltete Revisionen und archivierte Pläne werden abgewiesen. Wartende Aufträge bleiben nach einem Neustart erhalten. „Aktualisieren“ lädt den aktuellen Status und fertige Ergebnisse. Ein Abbruch beendet einen wartenden Auftrag sofort und stoppt einen laufenden Worker bei der nächsten Prüfung. Abgelaufene Reservierungen werden als unterbrochen markiert und nicht automatisch erneut gestartet.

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

Die Beispielkonfiguration startet genau einen Container auf <http://127.0.0.1:8080>. Sie bindet die Passwortdatei als Secret ein und speichert Daten und Schlüssel im Volume `konverter-data` unter `/data`. Der initiale Benutzername ist `admin` und lässt sich mit `KONVERTER_ADMIN_USER` ändern. Das Dockerfile verwendet das per `global.json` gepinnte SDK 11 zum Bauen; Web-App und Worker zielen weiterhin auf .NET 10 und laufen auf ASP.NET Core 10. Das Build-only-Paket `Microsoft.AspNetCore.App.Internal.Assets` stellt sicher, dass auch das Blazor-Frameworkskript im Linux-Image enthalten ist. Das Image enthält Web-App und separaten Worker; Rendering ist standardmäßig deaktiviert. `KONVERTER_RENDERING_ENABLED=true` aktiviert den Dispatcher. Ein ausdrücklich gewünschter Evaluierungsbetrieb lässt sich mit `KONVERTER_RENDERING_ALLOW_EVALUATION=true` aktivieren. Ohne diese Option benötigt der Worker eine passende Lizenz. Der Linux-Test mit temporärem benanntem Volume hat Planerstellung, Containerneustart ohne Bootstrap-Zugangsdaten sowie Backup und Restore in ein separates Testvolume geprüft. Secret-Handling und Produktionsabnahme bleiben offen.

## Migration fortsetzen

Der [Migrationsplan](./docs/Migrationsplan-Web-Net10.md) definiert Architektur und Abnahme. Das [Umsetzungsprotokoll](./docs/Umsetzungsprotokoll-Web.md) hält Prüfungen und offene Voraussetzungen fest. Offen bleiben insbesondere die echte Dropbox-Anmeldung mit der vorgesehenen App, historische Office-Referenzen, Font-/Lizenzfreigabe und die fachliche Abnahme auf dem Zielserver.

## Rendering ohne Office erproben

Der separate RenderWorker verwendet Aspose.Slides 26.11 für alle zehn Layouttypen, Lied-/Psalmtexte und importierte PPTX/PPT/PNG-Dateien. Die Engine wird ausschließlich im Worker geladen. Ohne Lizenz läuft die Probe mit Einschränkungen und Wasserzeichen; eine Produktionsentscheidung ist damit nicht getroffen.

```powershell
./tools/Invoke-Dotnet.ps1 run --project src/Konverter.RenderWorker -c Release -- probe . artifacts/render-probe
```

Pro Lauf entsteht ein eigenes Verzeichnis mit zwei Präsentationen, PNG-Vorschauen und einem JSON-Bericht mit Laufzeit, Speicherhöchststand, benötigten Fonts und Schriftartersetzungen. Der Worker lädt die mitgelieferten Google-Fonts Montserrat und Arimo; Arimo ersetzt Arial nur, wenn Arial nicht verfügbar ist. Für KG Broken Vessels Sketch wird Montserrat als expliziter Ersatz verwendet, da es nicht zu den mitgelieferten Google-Fonts gehört. Beide Fonts stehen unter OFL 1.1; die Lizenztexte liegen bei den Fontdateien. Unter Linux wurden beide Ziele mit je 17 Folien und Vorschauen gerendert. Der frühere PowerPoint-Pixelvergleich wurde noch ohne diese Fonts ausgeführt und ist kein aktueller Font-Nachweis. Historische Office-Ausgaben, der exakte KG-Font und eine lizenzierte Aspose-Engine fehlen weiterhin; daher bleibt M01 offen.

Fehlende Originalfonts werden vor jedem Export automatisch aus dem offiziellen Google-Fonts-Repository nachgeladen, soweit dort verfügbar. Alle Schriftschnitte und Lizenztexte werden persistent unter `/data/fonts/google-cache` gespeichert und anschließend auch offline verwendet. Nicht verfügbare Fonts und Downloadfehler bleiben als Warnungen sichtbar; vorhandene Ersatzfonts bleiben nutzbar. Konfiguration und Grenzen sind in der [Betriebsanleitung](./docs/Betrieb-Web.md#fehlende-schriftarten-automatisch-laden) beschrieben.

Neue Exportdiagnosen im ZIP dokumentieren zusätzlich die Laufzeitumgebung und SHA-256-Prüfsummen der bereitgestellten Fontdateien, ohne interne Serverpfade auszugeben. Dadurch lassen sich unterschiedliche Fontstände bei der Präsentationsabnahme nachvollziehen.

Für die wiederholbare Linux-Probe gibt es ein separates [Dockerfile](./Dockerfile.render-probe):

```shell
docker build -f Dockerfile.render-probe -t konverter-render-probe .
docker volume create konverter-render-probe
docker run --rm -v konverter-render-probe:/out konverter-render-probe
```

Die Google-Fonts Montserrat und Arimo werden mit dem Worker veröffentlicht und standardmäßig geladen. Ein eigenes Fontverzeichnis kann schreibgeschützt nach `/fonts` gemountet und für die Probe über `KONVERTER_FONT_DIRECTORY=/fonts` angegeben werden; der exakte KG-Font kann damit ebenfalls ergänzt werden. Eine vorhandene passende Aspose-Lizenz lässt sich schreibgeschützt einbinden und über `KONVERTER_ASPOSE_LICENSE=/license/Aspose.Slides.lic` laden. Am 27. November 2026 wurde die Probe unter Ubuntu 24.04.5 im Docker-Container erneut mit den gebündelten Fonts ausgeführt: beide Ziele erzeugten je 17 Folien und PNG-Vorschauen. Arial und Montserrat benötigten laut Aspose keine Fallback-Ersetzung; KG Broken Vessels Sketch wurde planmäßig durch Montserrat ersetzt. Die Probe lief unlizenziert; das M01-Abnahmegate bleibt offen.

Uploads sind auf 32 MiB begrenzt. Vorlagen und PPTX werden auf Paketstruktur, Makros und externe Beziehungen geprüft; Bilder auf Signatur, Header und Größenbegrenzung. Das ersetzt keine vollständige Bilddecodierung. Legacy-PPT wird beim Upload zunächst auf den OLE-Dateirahmen geprüft und erst durch den Renderer vollständig geöffnet. Hochgeladene Dateien liegen gemeinsam mit der Datenbank und den Schlüsseln im Datenverzeichnis und gehören ins Backup. Neue Dateiversionen ändern bestehende Pläne nicht; eine Löschfunktion gibt es bisher nicht.

## Automatisches Rendering lokal aktivieren

Zuerst den Worker bauen. Beispiel für einen ausdrücklich aktivierten Evaluierungsbetrieb unter PowerShell:

```powershell
./tools/Invoke-Dotnet.ps1 build src/Konverter.RenderWorker -c Release
$env:Rendering__Enabled = 'true'
$env:Rendering__AllowEvaluation = 'true'
$env:Rendering__WorkerPath = Join-Path (Get-Location) 'src/Konverter.RenderWorker/bin/Release/net10.0/Konverter.RenderWorker.dll'
$env:Rendering__DotnetPath = Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'Konverter/dotnet/dotnet.exe'
./tools/Invoke-Dotnet.ps1 run --project src/Konverter.Web -c Release --no-launch-profile --urls http://127.0.0.1:5080
```

Bei einer normalen SDK-Installation `Rendering__DotnetPath` auf den installierten dotnet-Host setzen oder für die PATH-Auflösung weglassen. `Rendering__LicensePath` und `Rendering__FontDirectory` zeigen auf eine vorhandene Lizenzdatei bzw. ein Schriftverzeichnis; im Container diese schreibgeschützt einbinden. Die Renderingkonfiguration ist getrennt von den Umgebungsvariablen der eigenständigen Probe.

Ein Dispatcher verarbeitet jeweils einen Auftrag; jedes Ausgabeziel läuft nacheinander in einem frischen Workerprozess, damit native Caches zwischen Stream und Beamer freigegeben werden. Vor dem Start werden referenzierte Versionen kopiert und Länge/SHA-256 geprüft. Standardgrenzen: insgesamt 180 Sekunden einschließlich Bereitstellung und 3072 MiB je Worker (`Rendering__TimeoutSeconds` / `Rendering__MaxMemoryMiB`). Die Speichergrenze wird periodisch geprüft. Compose begrenzt den gesamten Container zusätzlich auf 4 GiB, zwei CPUs und 128 Prozesse. Diese Werte sind auf dem Zielserver zu prüfen. Ein importierter Plan mit je 31 Folien wurde innerhalb dieser Grenzen erfolgreich gerendert; die Container-Speicherspitze betrug rund 2,8 GiB. Der bisherige Standard von 1536 MiB reichte für diesen Plan nicht. Abbruch und Reservierung werden alle fünf Sekunden geprüft. Exportdiagnosen enthalten den gemessenen Worker-Spitzenarbeitssatz.

Ergebnisse werden nur bei erfolgreichem Auftragsstatus ausgeliefert; die Statusseite aktualisiert sich automatisch und bietet beide Präsentationen auch als ZIP an. Einzelne Arbeitskopien werden nach Auftragsende entfernt. `Storage__ExportRetentionDays` aktiviert optional die stündliche Bereinigung abgelaufener Exportdateien; Standard `0` behält Ergebnisse. Quellmedien, Pläne und Auftragsprotokolle werden dabei erhalten. Der Healthcheck prüft Datenbank und Schreibzugriff. Neue Uploads und Renderstarts benötigen mindestens 512 MiB Reserve. Der RenderWorker läuft unter demselben Betriebssystembenutzer wie die Web-App und ist keine Dokument-Sandbox. Renderingtreue und Betrieb auf dem tatsächlichen Zielserver bleiben abzunehmen.
