# Umsetzungsprotokoll der Webmigration

## Implementierungsstand vom 27. November 2026

Branch: `feature/web-migration-net10`. Grundlage ist der [Migrationsplan](./Migrationsplan-Web-Net10.md). Die bisherige WPF-Anwendung einschließlich ihrer Quellen und Binärvorlagen wurde nicht geändert.

### Arbeitspakete

| Paket | Stand | Ergebnis und verbleibende Abnahme |
| --- | --- | --- |
| M00 | Teilweise umgesetzt | Reproduzierbare Inventarisierung beider POTX-Dateien mit Hashes, Abmessungen, Fonts, Layouts und Platzhaltern. Automatischer Abgleich mit den Originalen. Reale Office-Referenzbilder, alte PPT-Testdatei und vollständiger visueller Referenzsatz fehlen noch. |
| M01 | Windows-Probe umgesetzt, Gate offen | Isolierter Aspose.Slides-Adapter und RenderWorker erzeugen aus beiden Originalvorlagen je 17 Folien und PNG-Vorschauen. Alle zehn Layouttypen und synthetische PPTX/PPT/PNG-Importe erprobt. Linux-Probecontainer vorbereitet; Office-Vergleich, Fonts und Lizenzentscheidung stehen aus. |
| M02 | Implementiert, Containerabnahme offen | Separate .NET-10-Web-Solution, Interactive Server, MudBlazor, SDK-Festlegung, zentrale Paketversionen, Dockerfile und ein App-Service in Compose. Core, Web und Infrastructure vorhanden. Build und Linux-x64-Publish erfolgreich; Docker-Build noch nicht ausgeführt. RenderWorker für die reproduzierbare Probe vorhanden; dauerhafte Aufträge folgen. |
| M03 | Implementiert, Linux-Laufprüfung offen | Bestehender Parser als portabler, instanzbasierter Katalog extrahiert; eingebettete dekodierte EVT-ZIP weiterverwendet. Windows-Pfade und WindowsBase-Fehlertypen entfernt. Separate Quellpfade/Caches je Instanz. Reale Lieder, Psalm und Sonderkennungen getestet. |
| M04 | Implementiert, Linux-Laufprüfung offen | Herstellerunabhängiger Compiler für Texte, Lieder, Psalmen und Medienreferenzen. Fehler pro Eintrag, keine Teillieder bei ungültigen Strophen. Zielabhängige Textaufbereitung nutzt konkrete Layoutbreiten. Medienreferenzen werden erst vom späteren Adapter in einzelne Bildfolien expandiert. |
| M05 | Implementiert, Linux-/Betriebsabnahme offen | SQLite mit initialer EF-Migration, atomarer Revisionsprüfung, Transaktionen, Metadaten und geordneten Einträgen. Lokale Identity-Konten, Rollen, einmaliges Administrator-Bootstrap und persistente Schlüssel. Erstellen, Speichern, Kopieren und Archivieren sind angebunden und unter Windows mit echten Datenbanken und HTTP geprüft. |
| M06 | Implementiert, Betriebsabnahme offen | Unveränderliche Dateiversionen mit Hashes, Metadaten und Open-XML-Vorlagenmanifest. Upload und geschützter Download; beide Originalvorlagen werden einmalig importiert. Pläne speichern konkrete Vorlagen- und Medienversionen mit Datenbankbeziehungen. |
| M07 | Teilweise umgesetzt | Editor mit Speicherung, Medien-/Vorlagenauswahl, Konfliktanzeige, Navigationsschutz und bewusstem Verwerfen. Drag-and-drop, Undo und Auto-Speichern fehlen noch. |
| M08 | Prototyp | Herstellerunabhängige Render-Schnittstelle und isolierter Aspose-Adapter. Platzhalter über Layout/Name; importierte Präsentationen werden wie bisher in Bildfolien aufgelöst. Noch keine Verbindung zur Web-App. |
| M09 | Teilweise umgesetzt | Persistente Aufträge mit konsistentem Plansnapshot, kompilierten Texten beider Ziele, Vorlagen-/Medienversionen und Hashes. Atomare Übernahme, Verlängerung, Abbruch, Abschluss und Behandlung abgelaufener Reservierungen als Store-Operationen getestet. Geschützte Weboberfläche zum Vorbereiten/Anzeigen/Abbrechen. Automatischer Dispatcher, Workerprozess und Ressourcenlimits fehlen noch. |
| M10–M14 | Offen | Noch keine Dropbox-Webintegration, Altimport, gerenderte Web-Vorschau oder Betriebsabnahme. |

### Ausgeführte Prüfungen

- Stabiles SDK 10.0.404 in einer lokalen Benutzerinstallation installiert; keine vorhandenen SDKs entfernt.
- Release-Build der Web-Solution: erfolgreich, keine Warnungen oder Fehler.
- `dotnet test Konverter.Web.slnx -c Release`: 63 Tests bestanden, keine übersprungen (31 Core-/Referenztests und 32 Integrationsprüfungen).
- `dotnet publish src/Konverter.Web -c Release -r linux-x64 --self-contained false`: erfolgreich.
- Browser auf lokalem Webserver: Startseite und interaktive Komponenten geladen; Beispielablauf ergibt fünf Folieninhalte; Wechsel zu Beamer zeigt den Liedtitel zusätzlich als Inhalt der Einleitung; nicht vorhandene Strophe meldet den betroffenen Eintrag, ohne Teillied auszugeben. Duplizieren und Umordnen eines Ablaufpunkts ebenfalls geprüft.
- Neue Browserprüfung mit eigener temporärer Datenbank: Anmeldung, Planerstellung, Liedauswahl und Speichern; zweiter Tab mit veralteter Revision erhält eine Konfliktmeldung und behält seine Eingaben. Nach Prozessneustart ohne Bootstrap-Zugangsdaten bleiben Anmeldung und gespeicherter Plan erhalten.
- Der Editor verhindert interne Navigation mit ungespeicherten Eingaben. Zweistufiges Verwerfen lädt den letzten gespeicherten Stand zurück; im Browser geprüft.
- EF-Migrationsprüfung: keine nicht erfassten Modelländerungen. Die initiale Migration ist Bestandteil der Infrastructure-Assembly und wird beim Start angewendet.
- Echte SQLite-Tests: Wiederöffnen, Reihenfolge/Metadaten, unabhängige Kopien, Archivierung, zwei gleichzeitige Schreiber und vollständiger Transaktionsrollback bei einem fehlschlagenden Eintrag.
- HTTP-Tests mit ASP.NET-Testhost: anonyme Zugriffe gesperrt, Login-CSRF und externe Rücksprungadresse abgewehrt, Lockout aktiv, Kontenerstellung nur für Administratoren, Bearbeiterzugriff eingeschränkt. Ein abgemeldeter Cookie und ein widerrufener Circuit-Principal werden abgewiesen. Bootstrap setzt beim Neustart kein Passwort zurück; Schlüssel und Planinhalt bleiben erhalten.
- Keine Office-/COM-/WPF-Abhängigkeit im neuen Core-/Web-Laufzeitpfad.
- Die im Dockerfile festgelegten SDK-/Runtime-Image-Digests sind über die Microsoft-Registry auflösbar. Dies ersetzt keinen Docker-Build.
- Renderingprobe unter Windows/.NET 10: beide Ziele mit je 17 Folien und 17 PNG-Vorschauen, einschließlich PPTX/PPT/PNG-Importen. Ausgaben erneut geöffnet. Trial-Wasserzeichen vorhanden; bei Beamer wurde KG Broken Vessels Sketch durch Montserrat ersetzt. Kein visueller Office-Vergleich.
- Linux-x64-Publish auch für den RenderWorker erfolgreich. Nicht ausgeführt: Linux-Laufzeit, Dockerbuild oder Vergleich mit Office-Ausgaben. Ein Linux-Publish belegt diese Punkte nicht.
- Neue Tests prüfen Dateiversionen, reale Vorlagenmanifeste, falsche Dateitypen, Größenbegrenzung, Abbruch, Paketpfade, externe Beziehungen, geschützte Downloads und Datenbankbeziehungen.
- Browser mit Wegwerfdatenbank: PNG-Upload erfolgreich, Bild im Ablauf ausgewählt, konkrete Vorlagen und Medium gespeichert und nach Neuladen erhalten. Dabei dauerhaft deaktiviertes Uploadfeld und fehlende statische Dateien beim lokalen Release-Start behoben.
- Acht neue Auftragsprüfungen mit echten SQLite-Datenbanken: eingefrorene Plan-/Text-/Dateiversionen trotz späterer Änderungen, ungültige/veraltete/archivierte Pläne, konkurrierende Worker, Abbruch, Verlängerung, abgelaufene Reservierung und Schutz referenzierter Dateien. Neue Store-Instanzen öffnen denselben persistenten Bestand.
- Browser: Auftrag aus gespeichertem Plan vorbereitet; nach echtem Prozessneustart weiterhin vorhanden; anschließend abgebrochen. Anmeldung bleibt erhalten. Die Oberfläche weist auf die noch fehlende automatische Verarbeitung hin.

### Fachliche Befunde und bewusste Änderungen

- Der Katalogtitel zu EG 161 ist länger als die abgekürzte Überschrift im Excel-Beispiel. Es wird wie im bisherigen Parser der Katalogtitel verwendet.
- `EG 177.1` ist als Sonderkennung mit Text verwendbar. `EG 178.2` existiert als Datensatz, liefert aber im bisherigen Parser keinen unterstützten Liedtext. Dieser Fehler wird erhalten und verständlich weitergegeben; keine erfundenen Ersatztexte.
- Der Auswahlparser lehnt Null, leere oder überlange Angaben, Integer-Überläufe, Strophe 0 und Bereiche über Strophe 1000 ab. Damit können Browserangaben keine praktisch unbegrenzten Expansionsschleifen verursachen. Normale Auswahlsyntax und Sortierung bleiben erhalten.
- Manuell erfasste Liedtexte werden nicht automatisch anhand einer zusätzlichen EG-Angabe expandiert. Das verhindert die im Plan beschriebene Verdopplung beim späteren Altimport.
- Die Inhaltskontrolle ist ausdrücklich keine gerenderte PPTX-Vorschau. Layoutmaße stammen jetzt aus dem Open-XML-Manifest der konkret ausgewählten Vorlagenversion.
- Gespeicherte Änderungen sind persistent. Auto-Speichern ist noch nicht aktiv: Benutzer speichern ausdrücklich. Während des Speicherns neu eingegebene Änderungen bleiben lokal erhalten und werden weiterhin als ungespeichert markiert. Ein Konflikt lädt keine fremden Änderungen ungefragt über lokale Eingaben.
- SQLite und Data-Protection-Schlüssel liegen gemeinsam im konfigurierten Datenverzeichnis bzw. im Container-Volume. Es gibt keine globale DbContext-Instanz über die Lebensdauer eines Blazor-Circuits; jede Planoperation erzeugt ihren eigenen Kontext.
- Planoperationen prüfen Rolle und Security Stamp bei jedem Aufruf, auch innerhalb bereits geöffneter Circuits. Abmeldung ist eine CSRF-geschützte POST-Aktion und widerruft auch andere Sitzungen desselben Kontos. Die Anmeldung wird zusätzlich periodisch im Circuit revalidiert.
- Im Browser-Test wurden ausschließlich Wegwerfkonten und ein temporäres Datenverzeichnis verwendet. Es wurden keine produktiven Zugangsdaten angelegt oder in Konfigurationsdateien committed.

### Grenzen der aktuellen Renderingprobe

Aspose.Slides 26.11 ist ein Evaluierungskandidat und ausschließlich im separaten RenderWorker enthalten. Der Web-Laufzeitpfad bleibt ohne Aspose. Die Probe erzeugt Quelldateien synthetisch und ersetzt keine realen Office-Referenzdateien. Laufzeit und Prozess-Speicherhöchststand werden im JSON-Bericht protokolliert; eine belastbare Lastmessung fehlt. Ohne passende Lizenz gelten Wasserzeichen und Einschränkungen beim Lesen von Texten. Die Produktionsentscheidung bleibt im M01-Gate. Befehle und Containeranleitung stehen in der [README](../README.md#rendering-ohne-office-erproben).

Uploads prüfen Bildheader und Auflösungsgrenzen, decodieren Bilder noch nicht vollständig. Legacy-PPT wird zunächst als OLE-Datei erkannt; vollständiges Öffnen und Ablehnen von Makros bzw. externen Ressourcen erfolgen im RenderWorker. Ein Auftragsprozess braucht zusätzlich Zeit-, Speicher- und Prozessgrenzen. Die aktuelle Kommandozeilenprobe ist noch kein solcher Auftragsprozess.

Neue Dateiversionen verschieben keine bestehenden Planreferenzen. Es gibt noch keine Löschfunktion. Nach einem unklaren Commit-Ausgang kann eine nicht referenzierte Datei zurückbleiben; Bereinigung und Wiederherstellungsprüfung gehören zu M13. SQLite-Schemaänderungen mit Tabellenumbau sind nicht vollständig transaktional; vor Updates ist ein konsistentes Backup des gesamten Datenverzeichnisses erforderlich.

### Nächste Schritte

1. M00 um freigegebene Office-Ausgaben, Quelldateien und vollständige Referenzpläne ergänzen.
2. M01 auf der vorgesehenen Linux-/CPU-Plattform mit beiden Vorlagen und den benötigten Fonts ausführen; Engine anhand der Ergebnisse und des Lizenzbudgets festlegen.
3. M05 auf Linux prüfen; die spätere Betriebsabnahme muss insbesondere Backup/Restore und Volume-Berechtigungen nachweisen. Auto-Speichern und restliche Editorfunktionen in M07 ergänzen.
4. M09 vervollständigen: Dispatcher mit Wiederherstellung abgelaufener Reservierungen, getrenntem Workerprozess und Zeit-/Speichergrenzen implementieren. Die vorhandenen Plansnapshots und atomaren Store-Operationen verwenden; Dateihashes beim Bereitstellen prüfen. Ergebnisse erst nach erfolgreichem Abschluss veröffentlichen und Worker-/Engineversion protokollieren. Anschließend M08/M12 für beide Zielpräsentationen und geschützte Web-Vorschauen anbinden.
