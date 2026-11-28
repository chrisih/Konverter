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

Die Beispielkonfiguration startet genau einen Container auf <http://127.0.0.1:8080>. Sie bindet die Passwortdatei als Secret ein und speichert Daten und Schlüssel im Volume `konverter-data` unter `/data`. Der initiale Benutzername ist `admin` und lässt sich mit `KONVERTER_ADMIN_USER` ändern. Das Dockerfile verwendet das per `global.json` gepinnte SDK 11 zum Bauen; Web-App und Worker zielen weiterhin auf .NET 10 und laufen auf ASP.NET Core 10. Das Build-only-Paket `Microsoft.AspNetCore.App.Internal.Assets` stellt sicher, dass auch das Blazor-Frameworkskript im Linux-Image enthalten ist. Das Image enthält Web-App und separaten Worker; Rendering ist standardmäßig deaktiviert. `KONVERTER_RENDERING_ENABLED=true` aktiviert den Dispatcher. Der Export verwendet ausschließlich kostenlose Komponenten; eine Renderinglizenz oder Evaluierungsoption ist nicht erforderlich. Der Linux-Test mit temporärem benanntem Volume hat Planerstellung, Containerneustart ohne Bootstrap-Zugangsdaten sowie Backup und Restore in ein separates Testvolume geprüft. Secret-Handling und Produktionsabnahme bleiben offen.

## Migration fortsetzen

Der [Migrationsplan](./docs/Migrationsplan-Web-Net10.md) definiert Architektur und Abnahme. Das [Umsetzungsprotokoll](./docs/Umsetzungsprotokoll-Web.md) hält Prüfungen und offene Voraussetzungen fest. Offen bleiben insbesondere die echte Dropbox-Anmeldung mit der vorgesehenen App, historische Office-Referenzen, Fontfreigabe und die fachliche Abnahme auf dem Zielserver.

## Rendering mit kostenlosen Komponenten

Der Worker verwendet **Open XML SDK 3.5.1** zum Erzeugen bearbeitbarer PPTX-Dateien aus den vorhandenen POTX-Layouts. **LibreOffice Impress** rendert Präsentationen zu PDF und konvertiert alte PPT-Dateien; **Poppler** erzeugt daraus PNG-Vorschauen. Es gibt keine kostenpflichtige Renderingkomponente, Lizenzdatei, Wasserzeichen oder Evaluierungsbegrenzung mehr. Das vollständige Rendering wird im Linux-Docker-Image unterstützt; Webentwicklung und die verwalteten Tests funktionieren weiterhin unter Windows.

Alle zehn Layouttypen, Lied-/Psalmtexte, PNG/JPEG-Bilder und importierte PPTX/PPT werden verarbeitet. Importierte Präsentationen werden wie bisher als Bilder in das Ziellayout eingebunden. Die ursprünglichen Master und Layouts bleiben erhalten. LibreOffice und PowerPoint können Textumbruch und einzelne Effekte unterschiedlich darstellen; historische Office-Referenzen und die fachliche Abnahme bleiben erforderlich.

Fehlende Originalfonts werden vor jedem Export automatisch aus dem offiziellen Google-Fonts-Repository nachgeladen, soweit dort verfügbar. Alle Schriftschnitte und Lizenztexte werden persistent unter `/data/fonts/google-cache` gespeichert und anschließend auch offline verwendet. Montserrat und Arimo sind mitgeliefert. Nicht verfügbare Fonts und Downloadfehler bleiben als Warnungen sichtbar; Fontconfig verwendet verfügbare Ersatzfonts. Konfiguration und Grenzen beschreibt die [Betriebsanleitung](./docs/Betrieb-Web.md#fehlende-schriftarten-automatisch-laden).

Exportdiagnosen im ZIP enthalten Engineversion, Laufzeitumgebung, gemessenen Speicherverbrauch einschließlich nativer Unterprozesse und SHA-256-Prüfsummen der bereitgestellten Fontdateien. Bestehende Exporte bleiben lesbar; das historische Manifestfeld `Licensed` ist bei neuen Exporten immer `true` (keine Evaluierungsbeschränkung).

Für die wiederholbare Linux-Probe gibt es ein separates [Dockerfile](./Dockerfile.render-probe):

```shell
docker build -f Dockerfile.render-probe -t konverter-render-probe .
docker volume create konverter-render-probe
docker run --rm --memory 4g --cpus 2 --pids-limit 128 -v konverter-render-probe:/out konverter-render-probe
```

Pro Lauf entsteht ein eigenes Verzeichnis mit zwei Präsentationen, PNG-Vorschauen und einem JSON-Bericht. Ein eigenes Fontverzeichnis kann schreibgeschützt nach `/fonts` gemountet und für die Probe über `KONVERTER_FONT_DIRECTORY=/fonts` angegeben werden. Der exakte KG-Font kann damit ebenfalls ergänzt werden.

Uploads sind auf 32 MiB begrenzt. Vorlagen und PPTX werden auf Paketstruktur, Makros und externe Beziehungen geprüft; Bilder auf Signatur, Header und Größenbegrenzung. Legacy-PPT wird beim Upload auf den OLE-Dateirahmen geprüft, anschließend mit deaktivierten Makros und ohne Aktualisierung verknüpfter Inhalte in PPTX konvertiert und erneut validiert. Der Worker ist keine Dokument-Sandbox. Hochgeladene Dateien gehören ins Datenbackup; neue Dateiversionen ändern bestehende Pläne nicht.

## Automatisches Rendering in Docker aktivieren

Nach dem Update das Image neu bauen; bestehende App-Daten vorher wie in der [Betriebsanleitung](./docs/Betrieb-Web.md) sichern. Administrator- und gegebenenfalls Dropbox-Konfiguration weiterverwenden.

```powershell
$env:KONVERTER_RENDERING_ENABLED = 'true'
docker compose up --build -d
# Mit Dropbox stattdessen:
# docker compose -f compose.yaml -f compose.dropbox.yaml up --build -d
```

`KONVERTER_RENDERING_ALLOW_EVALUATION`, `Rendering__AllowEvaluation`, `Rendering__LicensePath` und `KONVERTER_ASPOSE_LICENSE` entfallen. Alte Werte werden ignoriert und können aus eigener Konfiguration entfernt werden. Eigene Fonts lassen sich weiterhin schreibgeschützt einbinden und über `Rendering__FontDirectory` konfigurieren.

Ein Dispatcher verarbeitet jeweils einen Auftrag; Stream und Beamer laufen nacheinander in frischen Workerprozessen. Referenzierte Versionen werden vorab kopiert und anhand von Länge/SHA-256 geprüft. Standardgrenzen: insgesamt 180 Sekunden und 3072 MiB je Worker samt Unterprozessen (`Rendering__TimeoutSeconds` / `Rendering__MaxMemoryMiB`). Die Linux-Speicherprüfung summiert RSS-Werte, kann gemeinsam genutzte Seiten mehrfach zählen und ist eine periodische Prüfung. Compose begrenzt den ganzen Container zusätzlich auf 4 GiB, zwei CPUs und 128 Prozesse. Abbruch und Reservierung werden alle fünf Sekunden geprüft.

Ergebnisse werden nur bei erfolgreichem Auftragsstatus ausgeliefert; die Statusseite aktualisiert sich automatisch und bietet beide Präsentationen auch als ZIP an. Arbeitskopien und temporäre Konvertierungsprofile werden nach Auftragsende entfernt. `Storage__ExportRetentionDays` aktiviert optional die Bereinigung abgelaufener Exportdateien; Standard `0` behält Ergebnisse. Quellmedien, Pläne und Auftragsprotokolle bleiben erhalten. Der Healthcheck prüft Datenbank und Schreibzugriff. Neue Uploads und Renderstarts benötigen mindestens 512 MiB Reserve.

Lizenzen und Quellen der neuen Komponenten sind in der [Betriebsanleitung](./docs/Betrieb-Web.md#kostenlose-renderingkomponenten) aufgeführt.
