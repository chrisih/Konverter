# Migration von Konverter zu einer Web App mit .NET 10

Stand: 28. November 2026. Ziel: Gottesdienstabläufe im Browser planen und daraus Stream- und Beamer-Präsentationen erzeugen. Die gesamte Anwendung einschließlich Dokumentverarbeitung und Datenbank soll in **einem selbst gehosteten Linux-Docker-Container** laufen.

Die Umsetzung hat auf Branch `feature/web-migration-net10` begonnen. Den aktuellen Paketstatus und die tatsächlich ausgeführten Prüfungen dokumentiert das [Umsetzungsprotokoll](./Umsetzungsprotokoll-Web.md).

**Ergebnis der Machbarkeitsprüfung: technisch machbar.** Empfohlen werden Blazor Web App mit Interactive Server, MudBlazor für die Oberfläche, EF Core mit SQLite und ein austauschbarer PowerPoint-Adapter. Auf ausdrücklichen Nutzerwunsch wurde Aspose durch Open XML SDK 3.5.1, LibreOffice Impress und Poppler ersetzt. PPTX/POTX werden mit dem SDK verarbeitet; LibreOffice konvertiert PPT und rendert PDF, Poppler erstellt PNG. Die nachfolgenden Kandidatenvergleiche dokumentieren die ursprüngliche Recherche und begründen keine aktuelle Aspose-Abhängigkeit.

**Prüfstatus:** Der kostenlose Adapter wurde mit beiden Originalvorlagen unter Linux/Docker ausgeführt: jeweils 17 Folien und PNG-Vorschauen einschließlich PPT/PPTX-Import. Historische Office-Ausgaben und die fachliche Darstellungsabnahme bleiben offen. Aktuelle Testergebnisse stehen im Umsetzungsprotokoll.

## 1 Rahmen und Entscheidungen

| Thema | Vorgabe für die Umsetzung |
| --- | --- |
| Runtime | .NET 10, ASP.NET Core 10, kein Windows-spezifisches Target im neuen Anwendungsteil |
| Hosting | Ein Linux-Container, zunächst x64 als Planungsannahme; tatsächliche Serverarchitektur vor dem Rendering-Prototyp feststellen |
| Benutzeroberfläche | Blazor Web App, Interactive Server; deutsche Beschriftungen |
| Planung | Fachlicher Ablaufeditor mit geordneten Einträgen; Datenbank ist führend, Excel nur Übergangsimport |
| UI-Komponenten | MudBlazor; kein vollständiges Spreadsheet für die erste Version |
| PowerPoint | Open XML SDK + LibreOffice Impress + Poppler; kostenloser Adapter implementiert und im Linux-Container erprobt |
| Lizenzbudget | Keine kommerzielle Renderingkomponente; Open-Source-Lizenzpflichten beachten |
| Speicherung | SQLite und dateibasierte Assets auf lokalem persistentem Volume; eine App-Instanz |
| Konvertierung | Persistierte Aufträge, zunächst ein gleichzeitiger Renderprozess; vom Browser-Verbindungszustand unabhängig |
| Nutzerkreis | Annahme: eine Gemeinde mit gemeinsamem Planbestand und wenigen gleichzeitigen Bearbeitern |
| Anmeldung | Lokale Konten, Rollen Administrator und Bearbeiter, keine öffentliche Registrierung |
| Dropbox | Annahme: eine vom Administrator verbundene gemeinsame Bibliothek; bei personenbezogener Anbindung Tokens und Caches zusätzlich nach Konto trennen |
| Ausgabe | Zwei explizite Ziele: Stream 16:9 und Beamer 4:3, jeweils PPTX; Vorschau als PNG |
| Vorlagendesign | Bestehende Vorlagen hochladen und versionieren. Ein vollständiger PowerPoint-Mastereditor im Browser ist kein Bestandteil der ersten Version. |

Interactive Server führt die interaktive UI auf dem Server aus. Der Browser benötigt eine Verbindung; Offline-Bearbeitung ist in diesem Plan nicht vorgesehen. Langlaufende Exporte werden deshalb separat persistiert und ausgeführt. Sie dürfen nicht an eine Blazor-Komponente oder einen Circuit gebunden sein. [Microsoft: Render modes](https://learn.microsoft.com/en-us/aspnet/core/blazor/components/render-modes?view=aspnetcore-10.0)

## 2 Welche fertigen Komponenten passen

### Ablaufplanung

Open XML ist ein Dokumentformat mit einem SDK zum Bearbeiten der Dateistrukturen, keine Benutzeroberfläche und kein Ablaufmodell. Ein Browsereditor muss nicht darauf aufbauen. Der Plan wird als strukturierte Daten gespeichert; daraus erzeugt die Exportpipeline PPTX. [Microsoft: Open XML SDK](https://learn.microsoft.com/en-us/office/open-xml/open-xml-sdk)

| Option | Vorhandene Bausteine | Eignung |
| --- | --- | --- |
| MudBlazor | DataGrid mit Bearbeitung, Formularfelder, Dialoge sowie DropZone zum Umordnen | Empfehlung für einen gezielten Ablaufeditor; Liedauswahl, Validierung und Speicherung sind eigene Fachlogik |
| Syncfusion Blazor Spreadsheet | Tabellenkalkulation im Browser, Excel öffnen und speichern, Formatierung | Geeignet, falls ausdrücklich eine Excel-ähnliche Oberfläche gewünscht wird; mehr Funktionsumfang und Lizenzabhängigkeit als hier nötig |
| Nur Open XML SDK | Lesen und Schreiben der Office-Dateistruktur | Kein Browsereditor; nur als Import-/Exportbaustein geeignet |

MudBlazor dokumentiert Zell-/Formularbearbeitung und `AllowReorder` für DropZones. Nicht mit Spaltenumordnung im DataGrid verwechseln: Für die Reihenfolge des Ablaufs eine sortierbare Liste oder eine eigens angebundene DropZone verwenden. Immer zusätzlich Tastaturaktionen „Nach oben“ und „Nach unten“ anbieten. [MudBlazor DataGrid](https://github.com/MudBlazor/MudBlazor/blob/dev/src/MudBlazor.Docs/Pages/Components/DataGrid/DataGridPage.razor), [MudBlazor DropZone](https://mudblazor.com/api/muddropzone)

Syncfusion bietet tatsächlich eine Blazor-Spreadsheet-Komponente einschließlich Import und Export. Das ist jedoch keine fertige Gottesdienstplanung und keine Zusage, bestehende VBA-Makros auszuführen. Für dieses Projekt würde eine solche Komponente die sechs bisherigen Spalten nachbilden, während ein fachlicher Editor ungültige Kombinationen direkt verhindern kann. [Syncfusion Einstieg](https://help.syncfusion.com/document-processing/excel/spreadsheet/blazor/getting-started-webapp), [Öffnen und Speichern](https://help.syncfusion.com/document-processing/excel/spreadsheet/blazor/open-and-save)

### PowerPoint erzeugen und rendern

„Verwendet Open XML“ ist von „verwendet Microsofts Open XML SDK intern“ zu unterscheiden. PPTX/POTX sind Open-XML-Formate. Für Aspose oder Syncfusion ist keine interne SDK-Abhängigkeit vorauszusetzen; entscheidend sind ihre eigenen Dokument- und Rendering-APIs. ShapeCrawler beschreibt sich ausdrücklich als Abstraktion über dem Open XML SDK. [ShapeCrawler](https://github.com/ShapeCrawler/ShapeCrawler)

| Kandidat | PPTX und Vorlagen | Altes PPT als Eingabe | Folien zu PNG | Linux im Container | Bewertung |
| --- | --- | --- | --- | --- | --- |
| Open XML SDK | Dateistrukturen direkt bearbeitbar, viel Eigenarbeit für Layouts und Beziehungen | Nein, binäres Format | Keine Rendering-Engine | Dateibearbeitung ja | Allein kein vollständiger Interop-Ersatz |
| ShapeCrawler | Komfortable PPTX-Bearbeitung auf Open XML; konkrete POTX-/Layout-Pipeline im Prototyp prüfen | Kein belegter Ersatz im geprüften Umfang | Keine für diesen Plan nachgewiesene vollständige Folien-Rendering-Pipeline | Für Dokumentbearbeitung geeignet | Gute Option für den schreibenden Teil einer kostenlosen Lösung |
| Aspose.Slides CrossPlatform | POTX laden, Layouts/Master, Text, Bilder, PPTX speichern | Ja | Ja | Dokumentiert, auch .NET 10 | Bevorzugter Kandidat für den gesamten aktuell verwendeten Umfang |
| Syncfusion Presentation und Renderer | POTX/PPTX, Folienbearbeitung und Bildexport | Nein | Ja | Dokumentiert, native Abhängigkeiten beachten | Alternative, wenn alle PPT-Dateien vorher in PPTX umgewandelt werden |
| Open XML/ShapeCrawler plus LibreOffice | Eigene Erzeugung, zusätzliche Formatkonvertierung | Über LibreOffice gesondert erproben | Über PDF und PDF-Rasterizer | Grundsätzlich möglich | Kostenlose Integrationsvariante; größere Bilddatei und mehr Fehlerquellen |

Aspose dokumentiert PPT/PPTX/POTX-Eingaben, Layoutzugriff, Bildexport und AutoFit. Das deckt die benötigten Funktionskategorien ab, ist aber keine Zusage identischer Pixel gegenüber Microsoft PowerPoint. [Formate](https://docs.aspose.com/slides/net/supported-file-formats/), [Layouts](https://docs.aspose.com/slides/net/slide-layout/), [Bildexport](https://docs.aspose.com/slides/net/convert-slide/), [AutoFit](https://docs.aspose.com/slides/net/manage-autofit-settings/)

Syncfusion nennt POTX/PPTX und einen separaten Renderer; die FAQ schließt alte PPT-Eingaben aus. Auf Linux benötigt der Renderer passende native SkiaSharp-/HarfBuzzSharp-Abhängigkeiten. Es ist damit kein unveränderter Ersatz für den derzeitigen PPT-Import. [Übersicht](https://help.syncfusion.com/document-processing/powerpoint/powerpoint-library/net/overview), [PPT-Einschränkung](https://help.syncfusion.com/document-processing/powerpoint/powerpoint-library/net/faq), [Linux-Pakete](https://help.syncfusion.com/document-processing/powerpoint/conversions/powerpoint-to-image/net/nuget-packages-required-for-pptxtoimage-conversion)

Für den kostenlosen Weg werden die Verantwortlichkeiten getrennt: Open XML/ShapeCrawler erzeugt die bearbeitbare Präsentation; LibreOffice konvertiert importierte Präsentationen und fertige Ausgaben nach PDF; ein lokal installierter PDF-Rasterizer erzeugt die Bilder. Die Kommandozeilenkonvertierung und separate Benutzerprofile sind dokumentiert. Die genaue Bildtreue dieser Kombination muss M01 beweisen. Nur einen PNG-Exportfilter aufzurufen und anzunehmen, er liefere alle Folien, reicht nicht. [LibreOffice Startparameter](https://help.libreoffice.org/latest/en-US/text/shared/guide/start_parameters.html), [PDF-Export](https://help.libreoffice.org/latest/en-US/text/shared/guide/pdf_params.html)

## 3 Bestandsaufnahme und Parität

Die alte Anwendung bleibt während der Migration als Vergleich erhalten. Das neue Projekt wird daneben angelegt. Maßgeblich für die fachliche Parität sind der aktuelle C#-Code und vereinbarte Beispielausgaben, nicht ungeprüft die alten VBA-Makros.

| Bestand | Befund und Konsequenz |
| --- | --- |
| [Projektdefinition](../Konverter/Konverter.csproj) | WPF auf `net6.0-windows`, Office-Interop, DevExpress MVVM, MaterialDesignThemes, WebView2. Diese Abhängigkeiten entfallen aus dem Webteil. |
| [Converter](../Konverter/Converter.cs) | Liest Arbeitsblatt 2, Bereich B4:G199. Mapping: B Typ, C Inhalt, D Titel, E Untertitel, F Autor, G Copyright. Neue Pläne haben keine 196-Zeilen-Grenze. |
| [SingleRowConverter](../Konverter/SingleRowConverter.cs) | Mischt Regeln für Folieninhalte mit Office-Objekten. Aufteilen in reinen Plan-Compiler und Dokumentadapter. |
| [GemeindeliedParser](../Konverter/GemeindeliedParser.cs) | Wiederverwendbare EVT-/Lied-/Psalmregeln; Codepage 1252, Sondernummern, Zeilenumbrüche und Fehlerfälle erhalten. Windows-Pfade und gegebenenfalls WindowsBase-gebundene Fehlertypen ablösen. |
| [DropboxBandliedService](../Konverter/DropboxBandliedService.cs) | Titelvergleich, Rekursion, Pagination und Cache übernehmen; statischen Client, Desktop-Anmeldung und synchron blockierende API-Aufrufe ersetzen. |
| [MainWindowViewModel](../Konverter/MainWindowViewModel.cs) und [Login](../Konverter/Login.xaml.cs) | Lokale Dateiauswahl, Office öffnen und eingebetteter Login werden durch Upload, Download, Vorschau und OAuth-Redirect ersetzt. |
| [Streamvorlage](../Konverter/Stream_Master.potx) | Zehn Layouts; 12192000 × 6858000 EMU = 960 × 540 pt = 16:9. Referenzierte Fonts: Arial, Montserrat. |
| [Beamervorlage](../Konverter/Beamer_Master.potx) | Zehn Layouts; 9144000 × 6858000 EMU = 720 × 540 pt = 4:3. Referenzierte Fonts: Arial, Montserrat, KG Broken Vessels Sketch. |
| [GoDi Plan](../Konverter/GoDi_Plan.xlsm) und [Christnacht](../Konverter/Christnacht.xlsm) | Je drei Tabellenblätter, keine Zellformeln in den geprüften Worksheet-XMLs, aber VBA-Projekte. Makrocode wurde nicht ausgeführt oder vollständig analysiert. |

Beide Vorlagen enthalten die Layouts Titelfolie, Schriftlesung, Predigt, Bildpredigt, Bild, Gemeindelied, Bandlied, Musikbeitrag, Gebet und Leer. Die Reihenfolge unterscheidet sich; Zuordnung immer nach stabilem Typ beziehungsweise Namen, niemals nach Layoutindex. Die Vorlagen enthalten je nach Ziel unterschiedliche Platzhalter. Ein fehlender Titel-Platzhalter im Beamerlayout ist beispielsweise nicht automatisch ein Fehler.

### Verbindliche Regeln für die neue Pipeline

1. Standardfolien füllen die vorhandenen Felder Titel, Inhalt, Untertitel, Autor und Copyright. Textformatierung, Hintergrund, Geometrie, Transparenz und Ebenenreihenfolge stammen aus der jeweiligen Vorlage.
2. Gemeindelieder erzeugen eine Einleitungsfolie und danach eine Folie pro ausgewählter Strophe. Der bestehende Parser sortiert und dedupliziert Strophennummern; diese Semantik zunächst erhalten. Sonderkennungen wie `EG 1.2` anhand tatsächlich vorhandener EVT-Datensätze testen.
3. Auf Breitbildfolien bleibt der Inhalt der Liedeinleitung leer, auf schmalen Folien enthält er den Liedtitel. Die Untertitel der Strophen lauten wie bisher `Vers n`.
4. Bei Gemeindeliedern werden alternierende Zeilenumbrüche nur dann zusammengezogen, wenn Breite/Höhe der Folie mindestens 1,5 beträgt und der Inhaltsplatzhalter mindestens 60 Prozent der Folienbreite einnimmt. Das ist eine Regel für den konkreten Platzhalter, nicht pauschal für das Streamziel.
5. Bei Gebet mit passender EG-Nummer über 700 werden Psalmdaten geladen: Einleitungsfolie und anschließend maximal vier logische Psalmverse pro Folie. Einrückungen und Absatzabstände erhalten.
6. Bandlied und Bildpredigt importieren jede Quellfolie als statisches Bild in den Bildplatzhalter des Ziellayouts. Dasselbe gilt für Bild mit einer Präsentation als Quelle. Animationen, Videos und bearbeitbare Objekte der importierten Folien werden bereits heute nicht übernommen und sind keine Paritätsanforderung.
7. Der alte PNG-Export verwendet zweimal die Zielmastergröße in Punkten als Pixelmaße. Für die vorhandenen Vorlagen entspricht das 1920 × 1080 beziehungsweise 1440 × 1080. Verhalten bei abweichendem Quellseitenverhältnis in M01 dokumentieren und ausdrücklich wählen; nicht unbemerkt zwischen Strecken, Zuschneiden und Einpassen wechseln.
8. Beim Bandlied hat eine explizite Datei Vorrang vor der Dropbox-Titelsuche. Bei mehreren Treffern wird eine eindeutige Auswahl verlangt; nicht automatisch den ersten Treffer verwenden.
9. Unbekannte Layouts fallen heute auf das erste Layout zurück. Im Webeditor wird ein unbekannter Typ vor dem Export als Validierungsfehler angezeigt. Altimporte behalten die Originalangabe und verlangen eine Zuordnung.
10. Fehlende Quelldateien erzeugen heute teilweise eine Dummyfolie. Neu: Export standardmäßig blockieren und den betroffenen Eintrag anzeigen; eine bewusste Platzhalter-Ausgabe kann zusätzlich angeboten werden. Diese Verhaltensänderung wird dokumentiert und getestet.

### Bestehende Lücken und zusätzliche Anforderungen

- Für direkte Bilddateien setzt der aktuelle Code den temporären Bildnamen nicht; zuverlässig implementiert ist vor allem der Präsentationsimport. PNG/JPEG als echte Medienquelle im Webeditor ist daher eine explizite Ergänzung, kein bereits belegtes Altverhalten.
- Der untersuchte Konvertierungspfad enthält kein ausdrückliches Speichern der Ergebnispräsentation. Webexport muss PPTX-Dateien selbst speichern, validieren und als Downloads anbieten.
- Bei identischen Vorlagenpfaden überspringt die alte Oberfläche das zweite Ziel. Neu werden Stream und Beamer unabhängig behandelt, auch wenn dieselbe Assetversion ausgewählt wurde.
- Die Beispielmappe enthält sowohl Liedauswahlzeilen als auch bereits manuell ausgeschriebene Strophen und Psalmtexte. Ungeprüftes Übertragen jeder Zeile in automatische Liederzeugung würde Inhalte vervielfachen. Import daher mit Vorschau und explizitem Modus „Automatisch aus Katalog“ oder „Manueller Text“; keine automatische Löschung vermeintlicher Duplikate.
- Weitere Excel-Vorgaben, beispielsweise zusätzliche Folientypen, sind nicht automatisch durch die beiden POTX-Dateien abgedeckt. Der Import meldet unbekannte Werte.
- Lokale Windows-Dateipfade werden als ungelöste Medienreferenzen importiert. Der Server darf daraus keine Dateizugriffe ableiten.
- Die Bearbeitung kompletter Vorlagen bleibt zunächst in einer Präsentationssoftware mit anschließendem Upload möglich. Soll auch diese Arbeit vollständig im Browser erfolgen, ist ein eigener Templateeditor zusätzlich zu planen.

## 4 Zieloberfläche und Datenmodell

### Bedienablauf

1. Anmeldung und Planübersicht: Plan erstellen, duplizieren, öffnen und archivieren.
2. Plan bearbeiten: Name und Datum, geordnete Ablaufpunkte, Einfügen, Duplizieren, Löschen, Umordnen und Undo für noch nicht gespeicherte Änderungen.
3. Eintrag auswählen: typabhängiges Formular für Text, EG-Lied mit Strophenauswahl, Psalm oder Medienquelle. Mehrzeiliger Klartext genügt; kein HTML-Richtext in Version 1.
4. Medienbibliothek: lokale Datei hochladen oder Bandlied aus Dropbox auswählen. Anzeige von Quellname, Vorschau, Autor und Copyright.
5. Ziele auswählen: Vorlage und Vorschau getrennt für Stream und Beamer. Fehler am jeweiligen Eintrag anzeigen.
6. Export starten: gespeicherten Planstand verwenden, Fortschritt und Warnungen sehen, beide PPTX-Dateien einzeln oder zusammen als ZIP herunterladen.

Auto-Speichern zeigt „Ungespeichert“, „Speichert“ und „Gespeichert“ an. Fehler und Verbindungsabbrüche dürfen nicht als Erfolg erscheinen. Vor Export wird das Speichern abgeschlossen. Bei konkurrierenden Änderungen verhindert eine Revisionsprüfung stilles Überschreiben; zunächst Konfliktdialog und Neuladen statt gleichzeitiger Live-Kollaboration.

### Datenmodell als Implementierungsvertrag

| Entität | Mindestfelder |
| --- | --- |
| Plan | Id, Name, GottesdienstDatum, Revision, CreatedAtUtc, UpdatedAtUtc, CreatedBy, ArchivedAtUtc |
| PlanItem | Id, PlanId, Position, Kind, ContentMode, Title, Content, Subtitle, Author, Copyright, SongKey, VerseSelection, PsalmNumber, AssetVersionId |
| PlanTarget | PlanId, Target Stream/Beamer, Enabled, TemplateVersionId |
| AssetVersion | Id, LogicalAssetId, OriginalName, MediaType, ByteLength, SHA256, StorageKey, CreatedAtUtc, SourceKind, optionale Dropbox-Datei-ID/Revision |
| TemplateVersion | AssetVersionId, Target, WidthPt, HeightPt, LayoutManifest, ValidationStatus |
| ExportJob | Id, RequestedBy, PlanId, PlanRevision, SnapshotJson, Status, Progress, CreatedAtUtc, StartedAtUtc, CompletedAtUtc, EngineVersion, ErrorCode |
| ExportArtifact | Id, JobId, Target, Kind PPTX/PNG/ZIP, StorageKey, SHA256, ByteLength |
| DropboxConnection | Id, Scope der Verbindung, verschlüsselte Tokens, Ablaufzeit, gewählte Bibliothek; keine Tokens im Plan-Snapshot |

`Kind` bildet die zehn bestehenden Layouttypen ab. `ContentMode` trennt manuellen Text, automatische Lied-/Psalmauflösung und Medienquellen. Beim alten Format aus `Untertitel` gewonnene EG-Angaben werden im neuen Modell eigene Felder. Die ursprüngliche Angabe bleibt im Importbericht nachvollziehbar.

Jeder Export speichert einen unveränderlichen Snapshot aus Plan, aufgelösten Lied-/Psalmtexten, Zielprofilen und den tatsächlich verwendeten Asset-/Vorlagenversionen. Dropbox-Dateien müssen vor dem Rendern materialisiert und ihre Revisionen festgehalten werden. Spätere Planänderungen oder neue Dropbox-Versionen verändern einen laufenden Auftrag nicht.

## 5 Architektur für einen Container

```mermaid
flowchart LR
    Browser[Browser] --> Web
    Dropbox[Dropbox API] --> Web
    subgraph Container[Ein Linux Container]
        Web[Blazor und ASP.NET Core] --> Core[Planmodell und Compiler]
        Web --> Jobs[Persistente Auftragsverwaltung]
        Jobs --> Worker[Renderprozess im selben Container]
        Core --> Jobs
    end
    Web --> DB[(SQLite auf Volume)]
    Jobs --> DB
    Jobs --> Files[Assets und Ergebnisse auf Volume]
    Worker --> Files
```

Der Webprozess verwaltet Jobs über einen `BackgroundService`. Ein begrenzter Render-Unterprozess im selben Image verarbeitet jeweils einen Auftrag. Damit lassen sich ein hängender nativer Renderer abbrechen und der Prozessbaum beenden, ohne die Browseroberfläche zu blockieren. Das ist weiterhin ein Container und benötigt weder Redis noch eine zusätzliche Worker-VM. Der Unterprozess bekommt nur ein Jobmanifest und kontrollierte lokale Dateien, keine Zugangsdaten oder Datenbankverbindung.

Vorgeschlagene neue Struktur; diese Projekte existieren noch nicht:

```text
src/
  Konverter.Core/              Modelle, Regeln, Parser, Plan-Compiler, Schnittstellen
  Konverter.Infrastructure/    SQLite, Assets, Dropbox, Vorlagen, Rendering-Adapter
  Konverter.Web/               Blazor, Anmeldung, Upload/Download, Jobverwaltung
  Konverter.RenderWorker/      CLI-Einstieg für einen Renderauftrag
tests/
  Konverter.Core.Tests/
  Konverter.Integration.Tests/
  Konverter.Web.Tests/
  Fixtures/                   kleine synthetische und freigegebene Referenzdaten
```

Abhängigkeiten: Core kennt keine UI, Datenbank oder Herstellerbibliothek. Infrastructure implementiert Core-Schnittstellen; Web und RenderWorker binden Infrastructure ein. Herstellerobjekte dürfen die Adaptergrenze nicht überschreiten. Für Linux-Builds eine eigene Web-Solution anlegen, damit die alte WPF-Anwendung nicht versehentlich mitgebaut wird.

Zentrale Verträge: `IPlanCompiler` erzeugt geordnete Folienbeschreibungen; `ISongCatalog` löst Lied-/Psalmtexte auf; `IAssetStore` liefert versionierte lokale Dateien; `ITemplateInspector` liefert Layouts und Platzhalter; `IPresentationRenderer` erzeugt PPTX und Vorschauen aus einem aufgelösten Snapshot. Ein Folienmodell enthält Layoutschlüssel, Textfelder und Bildreferenzen. Die zielabhängige Textaufbereitung erhält zuvor geprüfte Layoutmaße.

Für Blazor-Datenzugriffe `IDbContextFactory` beziehungsweise kurze Operationsscopes verwenden; keinen DbContext über die Lebensdauer eines Circuits halten oder zwischen Aufträgen teilen. Änderungen an Reihenfolge und Planrevision erfolgen atomar. Die Auftragsdatenbank ist die Wahrheit; eine In-Memory-Queue darf höchstens ein Wecksignal sein.

### Containervertrag

- Multi-Stage-Build mit offiziellen .NET-10-SDK- und ASP.NET-Runtime-Images. Für den bevorzugten Renderer ein vollständiges Ubuntu-/glibc-basiertes Image, anfänglich kein Alpine oder Chiseled. Exakte getestete Image-Digests und Paketversionen beim Prototyp festhalten.
- Historischer Aspose-Kandidat (durch kostenlosen Adapter ersetzt): `Aspose.Slides.NET6.CrossPlatform`, trotz des Namens laut Hersteller mit .NET 10 nutzbar. Linux benötigt Fontconfig und passende Schriften. Bei ARM64 gilt laut Hersteller mindestens glibc 2.39; x64 mindestens 2.23. Die konkrete Image-/Architektur-Kombination muss M01 ausführen. [Systemanforderungen](https://docs.aspose.com/slides/net/system-requirements/), [Docker-Beispiel](https://docs.aspose.com/slides/net/examples/application-integration/docker/)
- Nicht privilegierter Benutzer, HTTP auf Port 8080 hinter vorhandenem HTTPS-Reverse-Proxy. WebSocket-Weiterleitung für Blazor und korrekt eingeschränkte Forwarded Headers konfigurieren.
- Ein persistentes Volume `/data`: SQLite, Assets, Vorlagenversionen, Exporte und ASP.NET-Data-Protection-Schlüssel. Nur diese Daten und das Arbeitsverzeichnis sind beschreibbar. SQLite nicht auf einer ungeprüften SMB-/NFS-Freigabe betreiben.
- Temporäre Jobs unter `/tmp/konverter/<job-id>` oder einem begrenzten Arbeitsverzeichnis. Abbruch und Neustart räumen verwaiste Arbeitsdaten auf, niemals aktive Ergebnisse.
- Fonts Arial, Montserrat und KG Broken Vessels Sketch bewusst bereitstellen oder Ersatzschriften freigeben. Fontdateien und deren Nutzungsrechte gehören zur Auslieferungsentscheidung; keine stillschweigende Übernahme aus einer Windows-Installation. Fehlende Fonts als Warnung oder Exportfehler sichtbar machen.
- Aktuell nur OAuth-Secrets zur Laufzeit einbinden; Rendering benötigt keine Lizenzdatei. Historische Alternative: Für Aspose eine dateibasierte Lizenz vorsehen; deren Prüfung ist laut Hersteller lokal möglich. Eine verbrauchsabhängige Metered-Lizenz ist ein anderer Betriebsmodus. Ohne Lizenz entstehen Wasserzeichen und Einschränkungen beim Textlesen; für echte Paritätsprüfungen eine geeignete Testlizenz verwenden. [Aspose-Lizenzierung](https://docs.aspose.com/slides/net/licensing/)
- Keine externen Konvertierungsdienste. Dropbox benötigt bei Synchronisation Internet; mit bereits gespeicherten Assets muss der Export ohne Dropbox erreichbar zu haben funktionieren. UI-Dateien lokal ausliefern.
- Zunächst ein Renderauftrag gleichzeitig; Uploadgröße, entpackte Archivgröße, Bildpixel, Folienzahl, Laufzeit und Arbeitsvolumen begrenzen. Grenzwerte in M01 messen und konfigurierbar machen.
- Liveness und Readiness getrennt: Prozess läuft versus Datenbank/Storage/Renderer einsatzfähig. Eine laufende Konvertierung macht die Web-App nicht unready.
- Backup: konsistente SQLite-Sicherung zusammen mit referenzierten Assets, Vorlagen und Schlüsseln; nicht einfach eine aktive Datenbankdatei ohne WAL-Beachtung kopieren. Restore in einen leeren Container testen.
- Schemaänderungen mit Backup und Migrationsschritt ausliefern. Ein altes Image nur dann mit einer neueren Datenbank starten, wenn das Schema kompatibel ist; sonst vollständiges Backup zurückspielen.

## 6 Ausführbare Arbeitspakete

Jedes Paket wird einzeln umgesetzt. Ein Paket ist erst fertig, wenn seine Abnahme bestanden hat und das Ergebnis dokumentiert ist. Der aktuelle Status steht im [Umsetzungsprotokoll](./Umsetzungsprotokoll-Web.md). M01 ist das Entscheidungstor für den Dokumentadapter; keine endgültige Herstellerbindung vor seinem Ergebnis.

### M00 Referenzen und Verhaltensvertrag erfassen

**Abhängigkeiten:** keine. **Ergebnis:** Referenzmanifest und kleine Fixtures.

Auftrag: Aktuelle C#-Regeln mit Abschnitt 3 abgleichen. Beide Vorlagen mit SHA256, Layouts, Platzhaltern, Größe und Fonts inventarisieren. Für jeden Typ einen kleinen Plan definieren, plus langes Lied, Psalm mit mehr als vier Versen, importierte PPTX und echte binäre PPT. Reale Referenzbilder einmal mit der bisherigen PowerPoint-Umgebung erzeugen und Umgebung/Fonts festhalten. Keine produktiven Quellmappen verändern oder Makros ausführen.

**Abnahme:** Alle zehn Typen und beide Ziele sind im Manifest erfasst. Referenzbilder haben feste Auflösung; bekannte Altfehler und bewusst geänderte Regeln sind getrennt beschrieben. Fehlt eine alte PPT oder eine referenzierte Datei, wird die Lücke sichtbar geführt und durch eine synthetische Testdatei ergänzt.

### M01 Rendering im Zielcontainer beweisen

**Abhängigkeiten:** M00. **Ergebnis:** kleiner CLI-Prototyp und Entscheidung zur Engine.

Auftrag: Zunächst Aspose CrossPlatform auf .NET 10 in einem Linux-Image erproben, sofern eine kommerzielle Komponente grundsätzlich in Betracht kommt. Beide POTX öffnen, pro Layout eine Folie erzeugen, Felder inklusive langer Texte füllen, Bilder einsetzen, PPT/PPTX-Quellen rendern und die beiden PPTX-Dateien speichern. Ausgaben erneut öffnen und PNG-Vorschauen erzeugen. Tatsächliche Serverarchitektur verwenden. Falls nur kostenlose Komponenten zulässig sind, denselben Vertrag mit Open XML/ShapeCrawler und LibreOffice erfüllen. Syncfusion nur als gesonderten Vergleich wählen, wenn eine PPT-zu-PPTX-Vorkonvertierung akzeptiert wird.

**Abnahme:** Keine Office-Installation, kein Desktop und kein Cloud-Konverter; PPTX öffnet ohne Reparaturmeldung. Folienzahl, Inhalte, Seitenverhältnisse und Bildplatzierung stimmen. Keine abgeschnittenen relevanten Texte; Transparenz, Mastergrafiken und Schriftbild sind visuell geprüft. Renderingzeit, maximaler Speicher und Ausgabengröße werden protokolliert. Testlizenz-Limits dürfen den Vergleich nicht verfälschen.

**Entscheidungstor:** Bei Abweichungen zuerst Fonts und Platzhalterzuordnung prüfen. Danach entweder kleine Vorlagenanpassungen dokumentieren, Engine wechseln oder Abweichungen ausdrücklich freigeben. „Datei wurde erzeugt“ reicht nicht als Nachweis vollständiger Parität. Bei fehlender Docker-Laufzeit die offene Laufprüfung nennen, nicht als bestanden markieren.

### M02 Web-Solution und reproduzierbaren Build anlegen

**Abhängigkeiten:** keine; zusammen mit M00/M01 vorbereitbar. **Ergebnis:** neue Projekte aus Abschnitt 5.

Auftrag: .NET-10-Web-Solution neben der WPF-Solution anlegen. Interactive Server und MudBlazor einrichten, zentrale Paketverwaltung und festgelegte SDK-Version verwenden. Lokalen Start, Linux-Publish und Containerbuild dokumentieren. Noch keinen echten Herstelleradapter in die UI einbauen.

**Abnahme:** Neue Solution baut unabhängig vom WPF-Projekt unter Linux. Container startet eine erreichbare deutsche Startseite. Keine Office-, WebView2-, WPF- oder WindowsBase-Abhängigkeit im neuen Laufzeitpfad.

### M03 Fachmodell und Liedparser extrahieren

**Abhängigkeiten:** M00, M02. **Ergebnis:** Core-Modelle und Katalogdienst.

Auftrag: Modelle aus Abschnitt 4 anlegen. Bestehenden Parser mit möglichst unveränderter Fachlogik extrahieren, Fehler auf portable Typen abbilden, Windows-Suchpfade durch konfigurierbare Quelle ersetzen. Die vorhandene eingebettete EVT-Ressource weiterhin kontrolliert laden; ihre bereits dekodierte Form nicht nochmals dekodieren. Codepages explizit verfügbar machen.

**Abnahme:** Tests für Auswahlbereiche, Mehrfachauswahl, sortierte/deduplizierte Strophen, vorhandene Sonderkennungen, ungültige Verse, Psalmauflösung, Einrückungen und Umlaute. Dieselben erwarteten Texte unter Windows und Linux nach definierter Zeilenumbruchnormalisierung.

### M04 Plan in Folienbeschreibungen übersetzen

**Abhängigkeiten:** M03. **Ergebnis:** herstellerunabhängiger Plan-Compiler.

Auftrag: Alle Regeln aus Abschnitt 3 in eine deterministische Transformation umsetzen. Zielprofil und Layoutmaße als Eingabe verwenden. Manuelle Inhalte und Katalogauflösung strikt trennen. Medien als Referenzen erhalten; hier keine Dateidialoge, COM-Objekte oder Dropbox-Anmeldungen.

**Abnahme:** Golden-Tests für Anzahl und Reihenfolge der Folien, Inhalte, Strophenuntertitel, Vierergruppen bei Psalmen, Breitbildgrenzen und beide Ziele. Derselbe Eingabesnapshot erzeugt dieselben semantischen Folienbeschreibungen; keine Forderung bytegleicher ZIP-Dateien.

### M05 Persistenz und Anmeldung implementieren

**Abhängigkeiten:** M02, M03. **Ergebnis:** SQLite, lokale Benutzer und Planoperationen.

Auftrag: EF-Core-Migrationen, Konten/Rollen und gemeinsam genutzte Pläne implementieren. Erstes Administratorkonto über eine einmalige Secret-Konfiguration provisionieren. Planoperationen mit Revisionsvergleich, Transaktionen und kurzen DbContext-Laufzeiten ausführen. Data-Protection-Schlüssel persistent ablegen.

**Abnahme:** Speichern, Duplizieren, Archivieren und Neustart erhalten Daten. Zwei konkurrierende Bearbeitungen erzeugen einen erkennbaren Konflikt. Anonyme Nutzer erhalten keinen Zugriff auf Pläne, Dateien oder Exporte. Kein Passwort und kein Token landet im Log.

### M06 Medien und Vorlagen verwalten

**Abhängigkeiten:** M01, M05. **Ergebnis:** Assetbibliothek und Template-Inspektor.

Auftrag: Uploads streamen, Dateityp und Größen prüfen, interne zufällige StorageKeys vergeben, Hashes und unveränderliche Versionen speichern. POTX auf unterstützte Layouts und tatsächliche Platzhalter prüfen. Namen und Platzhalter-IDs/-Indizes beziehungsweise Layoutbeziehungen zur Zuordnung nutzen; das bisherige Vergleichen exakter Float-Koordinaten ablösen.

**Abnahme:** Beide vorhandenen Vorlagen werden korrekt erkannt, inklusive absichtlich fehlender Felder. Kaputte ZIPs, falsche Erweiterungen, zu große Dateien und externe Ressourcenreferenzen werden kontrolliert behandelt. Beliebige Serverpfade und externe URLs können nicht als Mediendatei eingeschleust werden. Referenzierte Versionen sind vor Löschen geschützt.

### M07 Ablaufeditor bauen

**Abhängigkeiten:** M04, M05, M06. **Ergebnis:** vollständige Planung ohne Excel.

Auftrag: Planübersicht, geordnete Einträge und typabhängige Formulare umsetzen. Sortierbare Liste mit Tastaturalternative, Mehrzeilentext, Liedsuche/Strophenauswahl, Psalmwahl, Medienzuordnung, Speichern und sichtbare Fehlermeldungen integrieren. Eine manuelle Textfolie muss ohne Katalogzugriff möglich bleiben.

**Abnahme:** Ein Nutzer erstellt einen Gottesdienst vollständig im Browser, ordnet Einträge um, lädt neu und findet dieselbe Reihenfolge und Inhalte vor. Keine Dateneingabe verschwindet still bei Validierungsfehlern oder Verbindungsverlust. Kein technisches Feld wie StorageKey oder Layout-XML erscheint im normalen Arbeitsablauf.

### M08 Produktionsadapter für Präsentationen implementieren

**Abhängigkeiten:** M01, M04, M06. **Ergebnis:** Renderer hinter dem vereinbarten Vertrag.

Auftrag: Den ausgewählten Prototyp zu einem gekapselten Adapter ausbauen. Vorlage als Ausgangspunkt verwenden, unerwünschte Beispielslides entfernen, benötigte Master/Layoutbeziehungen erhalten. Textformatierung nicht durch unkontrolliertes Ersetzen ganzer Textframes verlieren. Text verkleinern statt Formen unbemerkt zu vergrößern. Importierte Folien als Bilder einbetten, direkte PNG/JPEG-Medien unterstützen, beide Zielprofile speichern. Native Ressourcen deterministisch freigeben.

**Abnahme:** M01-Referenzen bleiben erfüllt; alle zehn Typen, lange Texte, fehlende Fonts, unterschiedliche Seitenverhältnisse und defekte Quellen sind abgedeckt. Präsentationen enthalten keine lokalen Dateipfade als externe Bildverknüpfungen. Vorschau stammt aus derselben gespeicherten Ausgabe beziehungsweise demselben Renderer, nicht aus einer unabhängigen HTML-Nachbildung.

### M09 Robuste Exportaufträge ausführen

**Abhängigkeiten:** M05, M08. **Ergebnis:** persistierte Jobs und CLI-Worker.

Auftrag: Statusfolge Queued, Resolving, Rendering, Completed, Failed, Cancelled implementieren. Jobdaten vor Arbeitsbeginn speichern, Assets materialisieren, Snapshot fixieren. Einen Worker-Unterprozess pro Auftrag starten; begrenzte Parallelität, Timeout, Abbruch und Prozessbaum-Cleanup implementieren. Ergebnisse zunächst temporär schreiben und erst nach erfolgreicher Validierung veröffentlichen.

**Abnahme:** Tab schließen und Browser neu öffnen unterbricht keinen Auftrag. Abbruch stoppt den Worker. Ein kaputter Auftrag blockiert den nächsten nicht. Nach Containerneustart werden vorher laufende Aufträge sichtbar als unterbrochen markiert und gezielt neu gestartet; keine endlos laufenden Statusanzeigen. Kein Teilergebnis wird als vollständiges Ergebnis angeboten.

### M10 Dropbox als Webintegration anbinden

**Abhängigkeiten:** M05, M06; Integration mit M09. **Ergebnis:** administrativ verwaltete Bibliotheksverbindung.

Auftrag: Desktop-Token-Fragment-Login durch serverseitigen Authorization-Code-Flow mit State-Prüfung und geeigneter PKCE-Verwendung ersetzen. Für Hintergrundzugriff Refresh-Token vorsehen, verschlüsselt speichern und Erneuerung koordinieren. App-Konfiguration und Freigabe nicht hart codieren. Bestehende Rekursion, Pagination, Titel-Normalisierung, eindeutige Treffer und Revisioncache asynchron umsetzen. [Dropbox OAuth](https://docs.dropboxapi.com/dropbox-api/docs/oauth)

**Abnahme:** Erstverbindung, Token-Erneuerung, abgebrochene Anmeldung, entzogenes Token, mehrere Treffer und Netzwerkfehler sind getestet. Bibliotheksauswahl speichert eine eindeutige Datei/Revision. Bereits materialisierte Assets lassen sich ohne Dropbox-Verbindung exportieren. Tokens werden weder an Browserkomponenten noch an Renderworker weitergegeben.

### M11 Alte Excel-Pläne kontrolliert importieren

**Abhängigkeiten:** M04, M06, M07. **Ergebnis:** optionaler Übergangsimport mit Vorschau.

Auftrag: XLSX/XLSM als Daten lesen, zunächst per Open XML SDK; keine Formelberechnung und keine Makroausführung. Die sechs Spalten und das bekannte Arbeitsblatt erkennen, ursprüngliche Zeilennummern im Importbericht bewahren. Zusätzliche Zeilen außerhalb des alten Bereichs sichtbar behandeln. Lokale Dateipfade zur Medienzuordnung anbieten. Katalogeinträge und ausgeschriebene Strophen/Psalmen markieren und eine manuelle oder automatische Interpretation auswählen lassen.

**Abnahme:** Beide vorhandenen Mappen lassen sich prüfen und importieren. Unbekannte Typen und ungelöste Medien bleiben sichtbar. Keine doppelten Strophen durch stille automatische Expansion. XLS-Dateien im alten Binärformat werden verständlich abgewiesen oder nur nach einer separat implementierten Konvertierung angenommen. Fehlen bei künftigen Dateien Formelwerte, keine stillen Leerwerte übernehmen.

### M12 Vorschau und Downloads vervollständigen

**Abhängigkeiten:** M07, M09; M10 für Dropbox-Abläufe. **Ergebnis:** durchgehender Nutzerablauf.

Auftrag: Vorschau pro Ziel, Jobstatus, Fehler mit Verweis zum Ablaufpunkt, Einzel-PPTX und ZIP-Download integrieren. Große Downloads über autorisierte HTTP-Endpunkte streamen, nicht als Base64 über den Blazor-Circuit übertragen. Aktuellen Planstand und exportierte Revision sichtbar unterscheiden.

**Abnahme:** Derselbe Plan liefert zwei getrennte, korrekt benannte Präsentationen. Nur berechtigte Nutzer erhalten Downloads. Abgelaufene oder gelöschte Exporte zeigen einen verständlichen Zustand. Ein älteres Ergebnis wird nicht als Vorschau neuer Änderungen ausgegeben.

### M13 Betrieb und Containerabnahme abschließen

**Abhängigkeiten:** M09, M10, M11, M12. **Ergebnis:** Dockerfile, Compose-Beispiel mit einem App-Service und Betriebsanleitung.

Auftrag: Alle Containeranforderungen aus Abschnitt 5 umsetzen. Fonts und native Konvertierungsprogramme prüfen, Healthchecks, Cleanup, Quotas und Logs ergänzen. CI baut ausschließlich die Web-Solution und führt Linux-Integrationstests aus. Restore, Upgrade und Rollback mit realem Volume erproben. Exakten Paketstand und Engine-/Fontversionen in den Exportdiagnosen festhalten.

**Abnahme:** Frisches Volume, Erststart, Kontoeinrichtung, Planerstellung, Medienupload, Export, Neustart und Restore funktionieren. Ein Offline-Test mit lokalen Assets benötigt keine externe Konvertierungs-API. Unter gemessenen Ressourcenlimits bleiben Editor und Statusseite während des Renderns bedienbar. Größere/defekte Dateien führen zu kontrollierten Fehlern.

### M14 Fachliche Abnahme und Umstieg

**Abhängigkeiten:** M13 und bestandene Referenzvergleiche. **Ergebnis:** nutzbare Webversion und dokumentierter Umstieg.

Auftrag: Mindestens einen vollständigen realen Ablauf und einen anspruchsvollen Ablauf mit Liedern, Psalm, Bildpredigt, Bandliedern und langem Text durchspielen. Beide PPTX in der tatsächlich eingesetzten Präsentationsumgebung prüfen. Schrift- oder Vorlagenänderungen dokumentieren, Altpläne importieren und Backup erstellen.

**Abnahme:** Die verantwortlichen Anwender können Planung, Vorschau und Export ohne Excel und ohne Office auf dem Server durchführen. Darstellung und Bedienung sind freigegeben. Alte WPF-Anwendung und Originaldateien bleiben bis zum erfolgreichen Umstieg als Rückfallmöglichkeit erhalten.

## 7 Testmatrix und Fertigkriterien

| ID | Nachweis |
| --- | --- |
| A01 | Beide vorhandenen Vorlagen und alle zehn Layouttypen ergeben korrekt zugeordnete Folien. |
| A02 | Strophenauswahl mit Bereichen, Einzelwerten, Duplikaten und Sonderkennungen entspricht dem Parservertrag. |
| A03 | Psalmen mit 1, 4, 5 und mehr Versen werden richtig gruppiert; Einrückungen bleiben erhalten. |
| A04 | Breites und schmales Inhaltsfeld zeigen die richtige Zeilenumbruchregel; langer Text wird lesbar angepasst. |
| A05 | PPT, PPTX und direkte Bilder können gemäß ausgewählter Engine/vereinbartem Formatvertrag eingebettet werden. |
| A06 | Bildplatzierung, Hintergrundgrafiken, Transparenz und Fonts stimmen mit freigegebenen Referenzen überein. |
| A07 | Manuelle Altstrophen und automatisch aufgelöste Lieder erzeugen keine ungewollten Wiederholungen. |
| A08 | Dropbox-Pagination, Mehrdeutigkeit, Revisionwechsel und Token-Erneuerung liefern nachvollziehbare Ergebnisse. |
| A09 | Zwei Bearbeiter überschreiben einander nicht still; ein Export verwendet einen unveränderlichen Stand. |
| A10 | Jobabbruch, Prozessfehler und Containerneustart hinterlassen einen verständlichen Status und keine freigegebenen Teilresultate. |
| A11 | Unberechtigte Zugriffe, manipulierte Dateinamen und übergroße/defekte Dateien werden kontrolliert abgewiesen. |
| A12 | Frischer Container und Backup-Restore funktionieren auf der tatsächlichen Serverarchitektur. |

Strukturelle Tests prüfen Folienzahl, Texte, Layoutbeziehungen und eingebettete Medien. Visuelle Tests vergleichen gerenderte Folien bei festgelegten Fonts und Abmessungen; unvermeidliche Antialiasing-Unterschiede nicht mit fachlichen Layoutfehlern verwechseln. Differenzbilder helfen bei der Bewertung. Zusätzlich PPTX mit der realen PowerPoint-Wiedergabe prüfen: Ein Bildvergleich mit derselben Engine kann deren eigene Exportfehler übersehen.

Ein Schema-Validator allein beweist weder korrekte Darstellung noch vollständige Bildverknüpfungen. Bei Open-XML-Validierung bereits in den Ausgangsvorlagen vorhandene Erweiterungen/Diagnosen von neu eingeführten Fehlern unterscheiden. Einheitliche Screenshot-Schwellen erst nach dem Prototyp festlegen; keine willkürliche Pixelgleichheit versprechen.

Die Migration ist abgeschlossen, wenn A01–A12 im vereinbarten Formatumfang erfüllt sind, die Darstellung fachlich abgenommen wurde und ein Wiederherstellungstest bestanden hat. Ein erfolgreiches `dotnet build` oder eine erzeugte PPTX allein genügt nicht.

## 8 Arbeitsanweisung für Coding Agents

Den folgenden Auftrag zusammen mit genau einer Paketnummer verwenden:

> Lies diesen Migrationsplan und den aktuellen Repositoryzustand. Bearbeite ausschließlich das ausgewählte Arbeitspaket Mxx und notwendige, klar benannte Voraussetzungen. Prüfe zuerst, ob die Abhängigkeiten und das Rendering-Entscheidungstor erfüllt sind. Bewahre die WPF-Anwendung und vorhandene Nutzerdaten. Verwende die vereinbarten Verträge und keine Office-/COM-/Windows-Desktop-Abhängigkeiten im Webteil. Schlage keine Cloud-Konvertierung als Ersatz für die Containervorgabe vor. Implementiere ein lauffähiges Ergebnis, führe die zum Paket gehörenden Prüfungen aus und dokumentiere Ergebnis, offene Punkte und den nächsten sinnvollen Schritt. Behaupte keine Rendering-, Docker- oder Darstellungstests, die nicht tatsächlich ausgeführt wurden. Füge keine Funktionen außerhalb des Paketumfangs hinzu.

Nach jedem Paket einen kurzen Eintrag in einem Umsetzungsprotokoll ergänzen: Paketnummer, geänderte Bereiche, ausgeführte Prüfungen, Ergebnisse, Entscheidungen und offene Hindernisse. Offene fachliche Entscheidungen als solche markieren. Bei einer abweichenden Engine nur Adapter und enginespezifische Betriebsvorgaben ändern; Datenmodell, Editor und Folienregeln bleiben stabil.

Empfohlene Reihenfolge: **M00 → M01**, daneben M02 vorbereiten; danach M03 → M04 und M05 → M06 → M07; anschließend M08 → M09 → M10 → M11 → M12 → M13 → M14. Die Bestätigung der Serverarchitektur und die fachliche Darstellungsabnahme werden vor dem endgültigen Abschluss von M01 benötigt; die Entscheidung für kostenlose Komponenten ist getroffen. Bis dahin sind Bestandsaufnahme, Fachmodell und Webgrundgerüst unabhängig davon umsetzbar.
