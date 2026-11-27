# Umsetzungsprotokoll der Webmigration

## Implementierungsstand vom 27. November 2026

Branch: `feature/web-migration-net10`. Grundlage ist der [Migrationsplan](./Migrationsplan-Web-Net10.md). Die bisherige WPF-Anwendung einschließlich ihrer Quellen und Binärvorlagen wurde nicht geändert.

### Arbeitspakete

| Paket | Stand | Ergebnis und verbleibende Abnahme |
| --- | --- | --- |
| M00 | Teilweise umgesetzt | Reproduzierbare Inventarisierung beider POTX-Dateien mit Hashes, Abmessungen, Fonts, Layouts und Platzhaltern. Automatischer Abgleich mit den Originalen. Reale Office-Referenzbilder, alte PPT-Testdatei und vollständiger visueller Referenzsatz fehlen noch. |
| M01 | Windows-Probe umgesetzt, Gate offen | Isolierter Aspose.Slides-Adapter und RenderWorker erzeugen aus beiden Originalvorlagen je 17 Folien und PNG-Vorschauen. Alle zehn Layouttypen und synthetische PPTX/PPT/PNG-Importe erprobt. Linux-Probecontainer vorbereitet; Office-Vergleich, Fonts und Lizenzentscheidung stehen aus. |
| M02 | Implementiert, Containerabnahme offen | Separate .NET-10-Web-Solution, Interactive Server, MudBlazor, SDK-Festlegung, zentrale Paketversionen, Dockerfile und ein App-Service in Compose. Core, Web und Infrastructure vorhanden. Build und Linux-x64-Publish erfolgreich; Docker-Build noch nicht ausgeführt. RenderWorker für Probe und dauerhafte Exportaufträge vorhanden; Web und Worker werden in einem Image veröffentlicht. |
| M03 | Implementiert, Linux-Laufprüfung offen | Bestehender Parser als portabler, instanzbasierter Katalog extrahiert; eingebettete dekodierte EVT-ZIP weiterverwendet. Windows-Pfade und WindowsBase-Fehlertypen entfernt. Separate Quellpfade/Caches je Instanz. Reale Lieder, Psalm und Sonderkennungen getestet. |
| M04 | Implementiert, Linux-Laufprüfung offen | Herstellerunabhängiger Compiler für Texte, Lieder, Psalmen und Medienreferenzen. Fehler pro Eintrag, keine Teillieder bei ungültigen Strophen. Zielabhängige Textaufbereitung nutzt konkrete Layoutbreiten. Medienreferenzen werden erst vom späteren Adapter in einzelne Bildfolien expandiert. |
| M05 | Implementiert, Linux-/Betriebsabnahme offen | SQLite mit initialer EF-Migration, atomarer Revisionsprüfung, Transaktionen, Metadaten und geordneten Einträgen. Lokale Identity-Konten, Rollen, einmaliges Administrator-Bootstrap und persistente Schlüssel. Erstellen, Speichern, Kopieren und Archivieren sind angebunden und unter Windows mit echten Datenbanken und HTTP geprüft. |
| M06 | Implementiert, Betriebsabnahme offen | Unveränderliche Dateiversionen mit Hashes, Metadaten und Open-XML-Vorlagenmanifest. Upload und geschützter Download; beide Originalvorlagen werden einmalig importiert. Pläne speichern konkrete Vorlagen- und Medienversionen mit Datenbankbeziehungen. |
| M07 | Teilweise umgesetzt | Editor mit Speicherung, Medien-/Vorlagenauswahl, Konfliktanzeige, Navigationsschutz und bewusstem Verwerfen. Drag-and-drop, Undo und Auto-Speichern fehlen noch. |
| M08 | Angebunden, M01-Gate offen | Aspose-Adapter über getrennten Workerprozess an die Web-App angebunden. Rendering standardmäßig deaktiviert; ausdrücklicher Evaluierungsbetrieb oder vorhandene Lizenz erforderlich. Platzhalter über Layout/Name; importierte Präsentationen werden in Bildfolien aufgelöst. |
| M09 | Implementiert, Betriebsabnahme offen | Persistente Plansnapshots, kompilierte Texte, Versionen und Hashes. Serieller Dispatcher mit atomarer Reservierung, Heartbeat, Abbruch, Wiederherstellung abgelaufener Aufträge und getrenntem Workerprozess. Zeitlimit und periodische Speicherprüfung; harte OS-Grenzen und Linux-Störungsabnahme offen. |
| M12 | Teilweise umgesetzt | Geschützte PPTX-Downloads für beide Ziele und PNG-Vorschauen mit Warnungen. Nur erfolgreiche, vollständige Ausgaben werden angeboten. Statusaktualisierung manuell. |
| M10/M11/M13/M14 | Offen | Dropbox-Webintegration, Altimport und Betriebs-/Gesamtabnahme stehen aus. |

### Ausgeführte Prüfungen

- Stabiles SDK 10.0.404 in einer lokalen Benutzerinstallation installiert; keine vorhandenen SDKs entfernt.
- Release-Build der Web-Solution: erfolgreich, keine Warnungen oder Fehler.
- `dotnet test Konverter.Web.slnx -c Release`: 76 Tests bestanden, keine übersprungen (31 Core-/Referenztests und 45 Integrationsprüfungen).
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
- Browser: Auftrag aus gespeichertem Plan vorbereitet; nach echtem Prozessneustart weiterhin vorhanden; anschließend abgebrochen. Zusätzlich echter Evaluierungsexport aus der Web-App über den getrennten Worker: beide Originalvorlagen mit einem Bild, Auftrag abgeschlossen. Nach erneutem Prozessneustart beide PPTX-Downloads und ein PNG über authentifizierte HTTP-Anfragen geprüft: Status 200, erwartete MIME-Typen und ZIP-/PNG-Signaturen. Kein visueller Office-Vergleich.
- Sieben Prozesstests: Erfolg mit großen stdout-/stderr-Daten, nativer Fehler, Windows-Schriftumgebung, Zeitüberschreitung, Speicherüberschreitung, verlorene Reservierung und Host-Abbruch. Worker werden vor Rückkehr beendet. Sechs Ausgabeprüfungen: Daten werden bei wartenden/laufenden/fehlgeschlagenen/abgebrochenen Jobs nicht ausgeliefert; feste Dateipfade und Foliengrenzen; unvollständige Ergebnisse gesperrt. Anonyme Exportzugriffe werden zur Anmeldung umgeleitet.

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

Uploads prüfen Bildheader und Auflösungsgrenzen, decodieren Bilder noch nicht vollständig. Legacy-PPT wird zunächst als OLE-Datei erkannt; vollständiges Öffnen und Ablehnen von Makros bzw. externen Ressourcen erfolgen im RenderWorker. Der Dispatcher kopiert referenzierte Dateien, prüft SHA-256 und Länge und startet den Worker mit reduziertem Umgebungsvariablensatz ohne Bootstrap-Zugangsdaten. Standardwerte: 180 Sekunden einschließlich Bereitstellung, 1536 MiB periodisch überwachter Worker-Arbeitsspeicher; Heartbeat alle fünf Sekunden. Speicherüberwachung ist keine harte Betriebssystemgrenze. Der Worker läuft unter demselben Betriebssystemkonto und ist keine Dokument-Sandbox. Harte Containergrenzen und Linux-Störungstests bleiben offen.

Ausgabemanifeste erfassen Engineversion, Lizenzstatus, Folienzahl, Warnungen und Laufzeit. Ausgabe wird vor erfolgreichem Status vollständig geprüft und danach ausschließlich über feste, aus Job-ID, Ziel und Foliennummer gebildete Pfade ausgeliefert. Ein fehlgeschlagener oder abgebrochener Job veröffentlicht auch vorhandene Teilausgaben nicht. Der erste Browser-Test deckte eine fehlerhafte Groß-/Kleinschreibung beim Übernehmen der Windows-Schriftumgebung auf; korrigiert und durch Prozesstest abgesichert. Ein weiterer Test deckte die Fehlerbehandlung bei fehlenden Vorschauen auf; diese liefert nun kontrolliert keine Ausgabe.

Arbeitskopien und Teilausgaben bleiben vorläufig im Datenverzeichnis. Automatische Bereinigung, Speicherplatzüberwachung und Aufbewahrung gehören zu M13. Die standardmäßige Aktivierung bleibt aus, solange das M01-Gate offen ist; Evaluierung wurde nur für den lokalen Wegwerfbestand ausdrücklich in der Startkonfiguration aktiviert.

Neue Dateiversionen verschieben keine bestehenden Planreferenzen. Es gibt noch keine Löschfunktion. Nach einem unklaren Commit-Ausgang kann eine nicht referenzierte Datei zurückbleiben; Bereinigung und Wiederherstellungsprüfung gehören zu M13. SQLite-Schemaänderungen mit Tabellenumbau sind nicht vollständig transaktional; vor Updates ist ein konsistentes Backup des gesamten Datenverzeichnisses erforderlich.

### Nächste Schritte

1. M00 um freigegebene Office-Ausgaben, Quelldateien und vollständige Referenzpläne ergänzen.
2. M01 auf der vorgesehenen Linux-/CPU-Plattform mit beiden Vorlagen und den benötigten Fonts ausführen; Engine anhand der Ergebnisse und des Lizenzbudgets festlegen.
3. M05 auf Linux prüfen; die spätere Betriebsabnahme muss insbesondere Backup/Restore und Volume-Berechtigungen nachweisen. Auto-Speichern und restliche Editorfunktionen in M07 ergänzen.
4. M09/M12 auf Linux abnehmen und um harte Containergrenzen, Speicherplatzüberwachung, Arbeitsverzeichnisbereinigung und automatische Statusaktualisierung ergänzen. Dann Altimport und verbleibende Editorfunktionen bearbeiten.
