# Webbetrieb und Umstieg

## Vor dem produktiven Umstieg

Die Web-App und der Worker laufen auf .NET 10; der aktuelle Build verwendet das im Repository festgelegte SDK 11. Der Desktopteil bleibt als Rückfallmöglichkeit erhalten. Seit dem 28. November 2026 ersetzt Open XML SDK mit LibreOffice und Poppler den Aspose-Adapter; es gibt keine Evaluierungsbeschränkungen oder benötigte Renderinglizenz. Historische Office-Referenzen, exakter KG-Font bzw. freigegebener Ersatz und die fachliche Präsentationsabnahme sind weiterhin nötig. Rendering bleibt standardmäßig ausgeschaltet.

Ein Container benötigt in der mitgelieferten Compose-Konfiguration bis zu 4 GiB RAM, zwei CPUs und maximal 128 Prozesse. Ein Worker erhält standardmäßig 3072 MiB und insgesamt 180 Sekunden pro Auftrag. Beide Ausgabeziele laufen nacheinander in separaten Prozessen. Die Werte wurden mit dem importierten Beispielplan unter Linux geprüft; sie garantieren keine Obergrenze für jeden künftigen Plan. Zu große Aufträge scheitern kontrolliert. Der Worker ist keine Sicherheits-Sandbox.

## Abläufe und Ablaufvorlagen

Der Editor zeigt jeden Ablaufpunkt als kompakte Tabellenzeile mit Typ, direkt bearbeitbarem Titel, Inhalts-/Lied-/Medienübersicht und Aktionen. „Bearbeiten“ öffnet die vollständigen Felder unter der jeweiligen Zeile; „Schließen“ klappt sie wieder zu. Reihenfolge ändern, duplizieren, entfernen und Rückgängig/Wiederholen bleiben verfügbar. Auf schmalen Bildschirmen lässt sich die Tabelle seitlich scrollen.

Für einen wiederkehrenden Gottesdienst den Ablauf zuerst speichern, dann „Als Ablaufvorlage speichern“ öffnen, einen Namen eingeben und „Ablaufvorlage erstellen“ wählen. Übernommen werden Reihenfolge, Texte, Lied-/Psalmauswahl sowie konkrete Medien- und PowerPoint-Vorlagenversionen. In der Übersicht beim Erstellen eines Gottesdienstes Name, Datum und Ablaufvorlage auswählen. Jeder neue Gottesdienst erhält eigene IDs und ist unabhängig von seiner Vorlage. Änderungen wirken nicht rückwirkend auf andere Gottesdienste. Über „Ablaufvorlagen anzeigen“ lassen sich Vorlagen bearbeiten, duplizieren und archivieren. Archivierte Vorlagen werden nicht mehr zur Neuanlage angeboten.

Ablaufvorlagen bestimmen die Reihenfolge und Inhalte; die bestehenden PowerPoint-Vorlagen für Stream und Beamer bestimmen weiterhin die Foliengestaltung. Die Datenbankmigration ergänzt lediglich die Vorlagenkennzeichnung; bestehende Gottesdienste bleiben erhalten. Vor Updates weiterhin den gesamten Datenbestand sichern.

## Konfiguration und Erststart

1. Administrator-Passwortdatei außerhalb des Repositorys anlegen; `KONVERTER_ADMIN_PASSWORD_FILE` wie in der [README](../README.md) setzen.
2. `docker compose up --build -d` ausführen. Der erste Administrator wird nur angelegt, solange noch kein Konto existiert. Spätere Passwortänderungen erfolgen nicht über Bootstrap.
3. `docker compose ps` und `http://127.0.0.1:8080/health` prüfen. Der Docker-Healthcheck verlangt erreichbare Datenbank und beschreibbares Datenverzeichnis.
4. Anmeldung, Konten, Plan, Medienupload und Export testen. Öffentliche Erreichbarkeit über einen TLS-Reverseproxy mit WebSocket-Unterstützung einrichten. `AllowedHosts` auf die tatsächlichen Hostnamen setzen.
5. Rendering mit `KONVERTER_RENDERING_ENABLED=true` einschalten. Eine Lizenzdatei ist nicht erforderlich. Frühere Evaluierungs-/Lizenzvariablen werden ignoriert und können entfernt werden. Eigene Fonts über `Rendering__FontDirectory` einbinden.

SQLite, Schlüssel, lokale Medien und Exporte liegen gemeinsam unter `/data`. Ein Datenverzeichnis darf nur von einer App-Instanz verwendet werden. Die Konfiguration enthält keine produktiven Zugangsdaten. Administrator-Passwort und Dropbox-App-Secret als separate schreibgeschützte Dateien einbinden. Schlüssel und Backups vor unberechtigtem Zugriff schützen.

## Fehlende Schriftarten automatisch laden

Vor jedem Export prüft der Worker fehlende Originalfonts in den Vorlagen und allen importierten PowerPoint-Dateien. Er versucht automatisch, die exakte Familie aus dem offiziellen [Google-Fonts-Repository](https://github.com/google/fonts) zu laden. Alle dort für die Familie angegebenen TTF-Dateien, Metadaten und Lizenztexte werden gemeinsam gespeichert. Fontconfig prüft die lokal verfügbaren Familien einschließlich eigener Fonts, gebündelter Fonts und verifiziertem Cache. Das eigene Fontverzeichnis ergänzt die mitgelieferten Fonts. Eingebettete Dokumentfonts verarbeitet LibreOffice; die Fontconfig-Diagnose erfasst diese nicht und kann deshalb zusätzlich eine Ersetzungswarnung ausgeben.

Der persistente Cache liegt standardmäßig unter `/data/fonts/google-cache` und ist damit im gemeinsamen Datenbackup enthalten. `Rendering__GoogleFontCacheDirectory` kann ihn verlegen; bei direkten Worker-/Probeläufen heißt die Variable `KONVERTER_GOOGLE_FONT_CACHE`. Erfolgreiche Downloads werden mit SHA-256 geprüft und erst nach vollständigem Download freigegeben. Bereits gespeicherte Familien benötigen keine Internetverbindung und werden nicht automatisch aktualisiert. Für einen bewussten Fontwechsel den betroffenen Cacheeintrag bei gestoppter App entfernen, anschließend erneut exportieren und die Ausgabe prüfen.

Nur der Server lädt herunter; Browser der Nutzer kontaktieren Google dafür nicht. Für neue Familien ist ausgehendes HTTPS zu `raw.githubusercontent.com` erforderlich. Dokumente können keine eigenen Downloadadressen angeben. Der Worker begrenzt Nachladen auf 25 Sekunden und 32 fehlende Familien pro Ziel; einzelne Requests haben acht Sekunden Timeout. Fonts über 16 MiB je Datei oder 64 MiB je Familie werden nicht geladen. Der gesamte Auftrag behält sein Rendering-Zeitlimit.

Nicht bei Google Fonts vorhandene Schriften (etwa proprietäre Officefonts), Netzfehler und gescheiterte Downloads bleiben als Warnungen in den Exportdiagnosen sichtbar. In diesen Fällen rendert der Worker weiterhin mit verfügbaren Ersatzfonts. Auch automatisch geladene Fonts ersetzen die fachliche Kontrolle von Umbruch und Darstellung nicht.

Neue Exportberichte und die Datei `export-info.json` im ZIP enthalten je Ziel die Engineversion, Lizenzstatus, .NET-Laufzeit, Betriebssystem, Architektur sowie die Dateinamen und SHA-256-Prüfsummen der bereitgestellten Fontdateien. Die Herkunft unterscheidet mitgelieferte Fonts, das eigene Fontverzeichnis und den Google-Fonts-Cache. Serverpfade und Zugangsdaten werden dabei nicht ausgegeben. Die Prüfsumme identifiziert den konkreten Dateistand auch bei gleichbleibendem Familiennamen; sie ist keine Aussage über die tatsächlich ausgewählte Schrift pro Textstelle. Systemfonts und eingebettete Dokumentfonts sind in dieser Dateiliste nicht vollständig erfasst; Ersetzungen bleiben separat dokumentiert. Ältere Exporte ohne diese Zusatzdaten bleiben herunterladbar.

## Excel-Altimport

Auf der Planübersicht „Excel-Plan importieren“ auswählen. XLSX/XLSM bis 8 MiB werden als Open-XML-Pakete direkt mit begrenztem ZIP-/XML-Parser gelesen; Office, Makroausführung und Formelberechnung sind nicht beteiligt. Das Blatt muss „Ablauf“ heißen. Zuordnung: B Typ, C Inhalt/Medienreferenz, D Titel, E Untertitel/EG-Angabe, F Autor, G Copyright. Die ursprüngliche Zeilennummer bleibt in der Vorschau sichtbar.

Alle nicht leeren Zeilen ab Zeile 4 werden angeboten, einschließlich Zeilen nach 199. Unbekannte Typen und Formeln ohne gespeicherten Wert blockieren die Übernahme, bis die Zeile ausdrücklich ausgeschlossen wurde. XLS-Binärdateien werden abgewiesen. Externe Daten werden nicht nachgeladen. Lokale Medienpfade sind nur Hinweise; Medien separat hochladen und eine konkrete Version auswählen. Der Import öffnet diese Pfade niemals auf dem Server.

Ausgeschriebene Lieder und Psalmen bleiben standardmäßig manuell. Automatische Auflösung kann je Zeile bewusst gewählt werden; dann ausgeschriebene Folgezeilen ausschließen. Beide mitgelieferten XLSM-Dateien enthalten bereits ausgeschriebene Inhalte. Der neue Plan wird atomar mit allen ausgewählten Zeilen angelegt; vorhandene Pläne bleiben erhalten. Anschließend Datum, Vorlagen, Texte und Aufteilung im Editor prüfen und speichern.

## Dropbox

Für Docker gibt es das optionale Overlay [compose.dropbox.yaml](../compose.dropbox.yaml). Das normale Compose-Setup funktioniert weiterhin ohne Dropbox. App-Secret als Textdatei außerhalb des Repositorys ablegen, anschließend zum Beispiel in PowerShell konfigurieren:

```powershell
$env:KONVERTER_DROPBOX_APP_KEY = 'APP-KEY-AUS-DER-DROPBOX-CONSOLE'
$env:KONVERTER_DROPBOX_APP_SECRET_FILE = 'C:/Secrets/Konverter/dropbox-app-secret'
$env:KONVERTER_DROPBOX_ROOT_PATH = '/Gemeindelieder'
docker compose -f compose.yaml -f compose.dropbox.yaml config --quiet
docker compose -f compose.yaml -f compose.dropbox.yaml up --build -d
```

Die Administrator-Passwortdatei aus dem Basissetup bleibt erforderlich. Für die gesamte App-Wurzel `KONVERTER_DROPBOX_ROOT_PATH` leer lassen. Das Overlay mountet das Secret schreibgeschützt nach `/run/secrets/dropbox_app_secret`; der Inhalt gehört weder ins Repository noch in Kommandozeilenargumente. Ein vorhandener Desktop-App-Key kann weiterverwendet werden, sofern du die zugehörige App in der Dropbox App Console verwalten und dort Redirect URI und Rechte anpassen kannst. Ein App-Key allein erlaubt noch keinen Zugriff.

Die Administrationsseite zeigt die Callback-Adresse passend zur aufgerufenen Hostadresse an. Vor der Anmeldung über die tatsächliche HTTPS-Adresse aufrufen. Auch im lokalen Test benötigt das sichere Korrelationscookie HTTPS; bei reinem HTTP bleibt die Anmeldeschaltfläche deaktiviert. Bereits vorhandene Dropbox-Tokens werden nicht aus der Desktopanwendung übernommen.

Der Administrator registriert eine Dropbox-App und konfiguriert `Dropbox__AppKey`, `Dropbox__AppSecretFile` sowie optional `Dropbox__RootPath` (leer für die App-Wurzel, sonst z.B. `/Gemeindelieder`). Die Callback-Adresse der Anwendung lautet `https://DEIN-HOST/signin-dropbox` und muss exakt in der Dropbox-App eingetragen werden. Die Anwendung muss beim OAuth-Callback das richtige öffentliche HTTPS-Schema erkennen. Dafür `ReverseProxy__KnownProxies__0` auf die tatsächlich verbundene Proxy-IP setzen; weitere bekannte Proxies über weitere Indizes konfigurieren. Nur diese IPs dürfen `X-Forwarded-Proto` und `X-Forwarded-For` liefern, höchstens einen Hop. Der Proxy muss den öffentlichen Hostnamen weiterreichen. Ohne diese Konfiguration werden keine Weiterleitungsheader ausgewertet. Die Anmeldung fordert ausschließlich `files.metadata.read` und `files.content.read` an.

Unter „Medien und Vorlagen → Dropbox-Verbindung verwalten“ verbindet sich ein Administrator. Verwendet werden Authorization Code, PKCE, geschützter State und ein Korrelationscookie. Der Callback erfordert weiterhin dasselbe gültige Administratorkonto. Refresh-Token werden mit ASP.NET Data Protection verschlüsselt in SQLite gespeichert; Zugriffstoken bleiben nur serverseitig im Speicher. Daher sind die Data-Protection-Schlüssel auch für die Wiederherstellung der Verbindung erforderlich. Tokens gehen nicht an Blazor-Komponenten oder Worker.

Die Suche liest den konfigurierten Stammordner rekursiv mit Pagination, begrenzt die Bibliothek auf 10.000 Einträge und zeigt höchstens 100 Titel-Treffer. Mehrere Treffer bleiben zur ausdrücklichen Auswahl sichtbar. Die Übernahme fordert die ausgewählte Revision an, prüft Datei-ID/Revision und speichert eine lokale, geprüfte Dateiversion. Bereits übernommene Revisionen werden wiederverwendet; neue Revisionen überschreiben keine alten Pläne. Nach dem Trennen bleiben lokale Versionen exportierbar. „Lokale Verbindung entfernen“ löscht die lokale Berechtigung; die App-Freigabe kann zusätzlich im Dropbox-Konto widerrufen werden.

Die automatisierten Tests verwenden simulierte Dropbox-Antworten einschließlich OAuth-Callback, State-Manipulation, Refresh, Pagination, Mehrdeutigkeit, falscher Revision und entzogener Berechtigung. Eine echte App-Anmeldung ist ohne die vorgesehene App-Konfiguration noch nicht abgenommen. Grundlage: [Dropbox OAuth](https://docs.dropboxapi.com/dropbox-api/docs/oauth), [Dateirevisionen](https://docs.dropboxapi.com/dropbox-api/docs/file-access).

## Aufbewahrung, Speicher und Diagnose

`Storage__ExportRetentionDays=14` entfernt beispielsweise stündlich die generierten Dateien abgeschlossener Aufträge nach 14 Tagen. Standard `0` deaktiviert die Frist. Pläne, Originalmedien, Dateiversionen und Auftragsprotokolle werden nicht gelöscht. Alte Links zeigen nicht mehr verfügbare Ergebnisse an. Symlinks/Junctions werden bei der Bereinigung nicht verfolgt. Nicht referenzierte Quellmedien werden nicht automatisch gelöscht.

Arbeitskopien im eigenen Auftragsverzeichnis werden nach Verarbeitung entfernt; Teilausgaben bleiben bis zur aktivierten Aufbewahrungsbereinigung erhalten. Mindestens 512 MiB freier Speicher sind für neue Uploads/Renderstarts erforderlich. Für eine harte Gesamtspeicherquote zusätzlich das Dateisystem des Volumes begrenzen. Containerlogs werden in Compose auf drei Dateien zu je 10 MiB begrenzt. ZIP-Downloads entstehen in einer temporären Datei, die nach Auslieferung geschlossen und entfernt wird; auch dafür muss ausreichend temporärer Speicher vorhanden sein.

## Konsistentes Backup

Immer den gesamten Datenbestand einschließlich SQLite-WAL/SHM, `keys`, `assets` und `jobs` sichern. Das folgende PowerShell-Beispiel stoppt die Compose-App für die Sicherung. Es liest das tatsächliche `/data`-Volume aus dem bestehenden Container aus; vorher das richtige Projekt und den Zielpfad kontrollieren.

```powershell
$containerId = docker compose ps -aq konverter
$volumeName = docker inspect --format '{{range .Mounts}}{{if eq .Destination "/data"}}{{.Name}}{{end}}{{end}}' $containerId
$imageId = docker compose images -q konverter
$backupRoot = 'C:/Backups/Konverter/2026-11-27'
New-Item -ItemType Directory -Path $backupRoot -ErrorAction Stop
docker compose stop konverter
try {
    docker run --rm --user 0 --entrypoint tar --mount "type=volume,source=$volumeName,target=/source,readonly" --mount "type=bind,source=$backupRoot,target=/backup" $imageId -C /source -czf /backup/konverter-data.tar.gz .
    if ($LASTEXITCODE -ne 0) { throw 'Backup fehlgeschlagen' }
} finally { docker compose start konverter }
Get-FileHash (Join-Path $backupRoot 'konverter-data.tar.gz') -Algorithm SHA256
```

Das Archiv und den Hash getrennt und geschützt aufbewahren. Bei einem Fehler während der Sicherung gilt das Archiv nicht als erfolgreiches Backup. Unter Linux entsprechend einen absoluten Backup-Pfad verwenden. Ein laufender nativer Export kann durch das Stoppen unterbrochen werden und muss danach neu angelegt werden.

## Restore, Update und Rollback

Restore immer in ein **neues benanntes Volume** durchführen. Vorhandene produktive Volumes nicht überschreiben oder löschen. Beispiel mit bereits geprüftem Archiv und dem gesicherten Image:

```powershell
$restoreVolume = 'konverter-restore-2026-11-27'
docker volume inspect $restoreVolume 2>$null
if ($LASTEXITCODE -eq 0) { throw 'Restore-Volume existiert bereits' }
docker volume create $restoreVolume
docker run --rm --user 0 --entrypoint sh --mount "type=volume,source=$restoreVolume,target=/data" --mount "type=bind,source=$backupRoot,target=/backup,readonly" $imageId -c 'tar -C /data -xzf /backup/konverter-data.tar.gz && chown -R 1654:1654 /data'
if ($LASTEXITCODE -ne 0) { throw 'Restore fehlgeschlagen' }
```

Vor dem App-Start Dateihashes mit der gesicherten Quelle vergleichen. Das Restore-Volume über einen Compose-Override als `konverter-data` einbinden, auf einem separaten lokalen Port starten und Healthcheck, Anmeldung, Plan, Medien und Downloads prüfen. Der Benutzer 1654 entspricht dem aktuellen App-Image; bei einem eigenen Image dessen Benutzer berücksichtigen.

Vor jedem Update stoppen, vollständiges Backup erstellen und den bisherigen Image-Digest sichern. Schema-Upgrades werden beim App-Start ausgeführt und können SQLite-Tabellen umbauen. Rollback bedeutet deshalb **altes Image plus dazu passendes Backup-Volume**; ein älteres Image nicht ungeprüft gegen eine bereits migrierte Datenbank starten. Die Erstinstallation mit Secret-Datei und ein Volume-Restore wurden im Migrationsprotokoll geprüft; das tatsächliche Produktionsverfahren auf dem Zielserver bleibt abzunehmen.

## Reproduzierbare Prüfungen

```shell
docker build -f Dockerfile.tests -t konverter-tests .
docker build -t konverter-web .
```

Das Testimage enthält SDK 11 und die .NET-10-/ASP.NET-Core-10-Laufzeit. Der GitHub-Workflow baut ausschließlich die Web-Solution und das Webimage unter Linux; ein echter GitHub-Lauf setzt einen Push voraus. Rendervergleiche mit historischen Office-Ausgaben und die fachliche Freigabe lassen sich durch diese Tests nicht ersetzen.

## Kostenlose Renderingkomponenten

- [Open XML SDK](https://github.com/dotnet/Open-XML-SDK): MIT, Paket `DocumentFormat.OpenXml` 3.5.1. Erstellt PPTX aus den originalen POTX-Layouts mit bearbeitbaren Texten und eingebetteten Bildern.
- [LibreOffice](https://www.libreoffice.org/licenses/): MPL 2.0 und mitgelieferte Fremdkomponentenlizenzen. Das Docker-Image installiert die Ubuntu-Pakete `libreoffice-impress` und `python3-uno`. Pro Konvertierung wird eine private lokale UNO-Pipe mit eigenem temporärem Profil verwendet. Makros sind über `MacroExecMode.NEVER_EXECUTE` deaktiviert, verknüpfte Inhalte werden mit `UpdateDocMode.NO_UPDATE` nicht aktualisiert. Dialoge werden abgebrochen.
- [Poppler](https://poppler.freedesktop.org/): GPL, separates Kommandozeilenprogramm `pdftoppm` aus `poppler-utils`. Wandelt die PDF-Ausgabe in PNG um. Die Programme werden als unveränderte Distributionspakete installiert. Lizenz-/Copyrighttexte liegen im Image unter `/usr/share/doc`; bei Weitergabe eines Images sind die jeweiligen Lizenz- und Quellcodepflichten zu beachten.

Alle Komponenten laufen im selben Linux-Container, als nicht privilegierter App-Benutzer. Nur die Fontbeschaffung benötigt optional Internet. Für Konvertierung werden keine Cloud-Dienste verwendet. Der neue Export benötigt keine Datenbankmigration. Alte Ergebnisse bleiben unverändert; neue Aufträge verwenden automatisch die neue Engine. Das Manifestfeld `Licensed=true` bezeichnet aus Kompatibilitätsgründen den uneingeschränkten Betrieb, keine kommerzielle Lizenz.

Ausgabegrößen entsprechen bisherigem Rendering: Stream 1920×1080, Beamer 1440×1080 für die Originalvorlagen. Importierte Folien werden weiterhin auf die Zielfläche gerendert und in den Bildplatzhalter gestreckt. Grenzen: höchstens 1000 Folien und 32 Millionen Pixel je Folienfläche. Für neue Layouts und lange Texte Umbruch, AutoFit, Bilder und Effekte gegen PowerPoint kontrollieren. Die native Konvertierung wird ausschließlich unter Linux unterstützt; für Windows-Entwicklung Docker verwenden.

Das Image legt die Basis über den Docker-Digest fest; LibreOffice/Poppler kommen aus den Ubuntu-Paketquellen zum Buildzeitpunkt. Für einen exakt wiederholbaren Rollout den fertigen Image-Digest aufbewahren. Engineversion und Fontdateihashes sind im Exportbericht enthalten.