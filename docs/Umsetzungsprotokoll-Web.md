# Umsetzungsprotokoll der Webmigration

## Erster Implementierungsstand vom 27. November 2026

Branch: `feature/web-migration-net10`. Grundlage ist der [Migrationsplan](./Migrationsplan-Web-Net10.md). Die bisherige WPF-Anwendung einschließlich ihrer Quellen und Binärvorlagen wurde nicht geändert.

### Arbeitspakete

| Paket | Stand | Ergebnis und verbleibende Abnahme |
| --- | --- | --- |
| M00 | Teilweise umgesetzt | Reproduzierbare Inventarisierung beider POTX-Dateien mit Hashes, Abmessungen, Fonts, Layouts und Platzhaltern. Automatischer Abgleich mit den Originalen. Reale Office-Referenzbilder, alte PPT-Testdatei und vollständiger visueller Referenzsatz fehlen noch. |
| M01 | Offen | Keine Rendering-Engine festgelegt oder eingebaut. Linux-Container mit realen Vorlagen, Fonts und ggf. geeigneter Testlizenz muss erprobt werden. Lizenzbudget und Serverarchitektur sind noch nicht bestätigt. |
| M02 | Implementiert, Containerabnahme offen | Separate .NET-10-Web-Solution, Interactive Server, MudBlazor, SDK-Festlegung, zentrale Paketversionen für die neuen Projekte, Dockerfile und ein App-Service in Compose. Build und Linux-x64-Publish erfolgreich; Docker-Build noch nicht ausgeführt. Infrastructure/RenderWorker werden erst mit ihren tatsächlichen Aufgaben angelegt. |
| M03 | Implementiert, Linux-Laufprüfung offen | Bestehender Parser als portabler, instanzbasierter Katalog extrahiert; eingebettete dekodierte EVT-ZIP weiterverwendet. Windows-Pfade und WindowsBase-Fehlertypen entfernt. Separate Quellpfade/Caches je Instanz. Reale Lieder, Psalm und Sonderkennungen getestet. |
| M04 | Implementiert, Linux-Laufprüfung offen | Herstellerunabhängiger Compiler für Texte, Lieder, Psalmen und Medienreferenzen. Fehler pro Eintrag, keine Teillieder bei ungültigen Strophen. Zielabhängige Textaufbereitung nutzt konkrete Layoutbreiten. Medienreferenzen werden erst vom späteren Adapter in einzelne Bildfolien expandiert. |
| M07 | Vorgezogener UI-Prototyp | Sitzungseditor macht M03/M04 im Browser prüfbar. Kein Abschluss von M07: Speicherung, Anmeldung, Medien, Drag-and-drop und Undo fehlen noch. |
| M05/M06/M08–M14 | Offen | Noch keine Produktivpersistenz, Uploads, Präsentationserzeugung, Aufträge, Dropbox, Altimport oder Betriebsabnahme. |

### Ausgeführte Prüfungen

- Stabiles SDK 10.0.404 in einer lokalen Benutzerinstallation installiert; keine vorhandenen SDKs entfernt.
- Release-Build der Web-Solution: erfolgreich, keine Warnungen oder Fehler.
- `dotnet test Konverter.Web.slnx -c Release`: 31 Tests bestanden, keine übersprungen.
- `dotnet publish src/Konverter.Web -c Release -r linux-x64 --self-contained false`: erfolgreich.
- Browser auf lokalem Webserver: Startseite und interaktive Komponenten geladen; Beispielablauf ergibt fünf Folieninhalte; Wechsel zu Beamer zeigt den Liedtitel zusätzlich als Inhalt der Einleitung; nicht vorhandene Strophe meldet den betroffenen Eintrag, ohne Teillied auszugeben. Duplizieren und Umordnen eines Ablaufpunkts ebenfalls geprüft.
- Keine Office-/COM-/WPF-Abhängigkeit im neuen Core-/Web-Laufzeitpfad.
- Die im Dockerfile festgelegten SDK-/Runtime-Image-Digests sind über die Microsoft-Registry auflösbar. Dies ersetzt keinen Docker-Build.
- Nicht ausgeführt: Linux-Laufzeit, Dockerbuild, PowerPoint-Rendering oder Vergleich mit Office-Ausgaben. Ein Linux-Publish belegt diese Punkte nicht.

### Fachliche Befunde und bewusste Änderungen

- Der Katalogtitel zu EG 161 ist länger als die abgekürzte Überschrift im Excel-Beispiel. Es wird wie im bisherigen Parser der Katalogtitel verwendet.
- `EG 177.1` ist als Sonderkennung mit Text verwendbar. `EG 178.2` existiert als Datensatz, liefert aber im bisherigen Parser keinen unterstützten Liedtext. Dieser Fehler wird erhalten und verständlich weitergegeben; keine erfundenen Ersatztexte.
- Der Auswahlparser lehnt Null, leere oder überlange Angaben, Integer-Überläufe, Strophe 0 und Bereiche über Strophe 1000 ab. Damit können Browserangaben keine praktisch unbegrenzten Expansionsschleifen verursachen. Normale Auswahlsyntax und Sortierung bleiben erhalten.
- Manuell erfasste Liedtexte werden nicht automatisch anhand einer zusätzlichen EG-Angabe expandiert. Das verhindert die im Plan beschriebene Verdopplung beim späteren Altimport.
- Die Inhaltskontrolle ist ausdrücklich keine gerenderte PPTX-Vorschau. Layoutmaße stammen vorläufig aus den versionierten Referenzvorlagen; M06 ersetzt dies durch echte Vorlagenversionen.
- Sitzungseingaben sind noch nicht persistent. Das wird in der Oberfläche angezeigt. Es wurden keine Scheinspeicherung und kein wirkungsloser Exportbutton eingebaut.

### Nächste Schritte

1. M00 um freigegebene Office-Ausgaben, Quelldateien und vollständige Referenzpläne ergänzen.
2. M01 auf der vorgesehenen Linux-/CPU-Plattform mit beiden Vorlagen und den benötigten Fonts ausführen; Engine anhand der Ergebnisse und des Lizenzbudgets festlegen.
3. M05: SQLite, Revisionsprüfung und lokale Anmeldung implementieren. Erst danach den Editor als dauerhaft nutzbare Planung behandeln.
4. M06/M08: versionierte Medien/Vorlagen und den getesteten Präsentationsadapter anbinden; danach M09 für robuste Aufträge.
