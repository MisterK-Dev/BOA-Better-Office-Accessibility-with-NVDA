# BOA: Better Office Accessibility

BOA ist eine leistungsstarke Sammlung von Barrierefreiheitsverbesserungen für Microsoft Office. Das Projekt ist das Ergebnis KI-gestützter Entwicklung und wurde entwickelt, um die Nutzung von Microsoft Office mit dem Screenreader NVDA erheblich zu verbessern. Die gesamte Codebasis wurde mit Anti Gravity 2.0 generiert. BOA behebt direkt Probleme mit nicht barrierefreien UI-Komponenten und bietet schnelle Navigationswerkzeuge für Excel, Word und PowerPoint.

---

## ⌨️ Übersicht der Tastenkombinationen

* Prefix bezeichnet standardmäßig die Tastenkombination NVDA+E. Sie können diese unter Eingabegesten ändern.

| Funktion | Tastenkombination | Kontext / Hinweise |
| :--- | :--- | :--- |
| **Befehlsmodus aktivieren** | `[Prefix]` (Standard: `NVDA+E`) | Aktiviert den Command Prefix Mode (ein hoher Signalton ertönt). |
| **Befehlsmodus abbrechen** | `Escape` | Beendet den Command Prefix Mode. |
| **EXCEL-ERWEITERUNGEN** | | |
| **Arbeitsblattstruktur analysieren** | `[Prefix]`, dann `L` | Muss in Excel ausgeführt werden, bevor Sie durch Datenblöcke navigieren. |
| **Zum nächsten Datenblock springen** | `[Prefix]`, dann `J` | Eine vorherige Layoutanalyse ist erforderlich. |
| **Bulk Sheet Organizer öffnen** | `[Prefix]`, dann `X` | Öffnet den barrierefreien Dialog zum Neuanordnen von Arbeitsblättern. |
| **Originalformel vorlesen** | `[Prefix]`, dann `F2` | Einmal drücken, um die unveränderte Formelzeichenfolge anzuhören. |
| **Power Formula Editor** | `[Prefix]`, dann zweimal `F2` | Zweimal drücken, um den barrierefreien mehrzeiligen Formeleditor zu öffnen. |
| **Vorläufer verfolgen (Trace Precedents)** | `[Prefix]`, dann `Shift+P` | Bietet die Funktion Trace Precedents auf barrierefreie Weise. |
| **Nachfolger verfolgen (Trace Dependents)** | `[Prefix]`, dann `Shift+D` | Bietet die Funktion Trace Dependents auf barrierefreie Weise. Wenn Sie in einer Zelle `Enter` drücken, werden Sie direkt zu dieser Zelle weitergeleitet. |
| **Detaillierte bedingte Formatierung** | `[Prefix]`, dann `F` | Liest alle Formatierungsdetails der fokussierten Zelle vor. |
| **Aktives Arbeitsblatt nach links verschieben** | `NVDA+Shift+LeftArrow` | Verschiebt das aktive Arbeitsblatt um eine Position nach oben. |
| **Aktives Arbeitsblatt nach rechts verschieben** | `NVDA+Shift+RightArrow` | Verschiebt das aktive Arbeitsblatt um eine Position nach unten. |
| **Arbeitsblatt an den Anfang / das Ende verschieben** | `NVDA+Shift+Home` / `End` | Verschiebt das Arbeitsblatt an den äußersten Anfang beziehungsweise das äußerste Ende. |
| **Zeile ausblenden / einblenden** | `Ctrl+9` / `Ctrl+Shift+9` | Excel-Standardtastenkombination; BOA gibt die Änderung der Sichtbarkeit ausdrücklich bekannt. |
| **Spalte ausblenden / einblenden** | `Ctrl+0` / `Ctrl+Shift+0` | Excel-Standardtastenkombination; BOA gibt die Änderung der Sichtbarkeit ausdrücklich bekannt. |
| **Spalte einblenden (alternative Methode)** | `NVDA+Ctrl+Shift+0` | Umgeht Konflikte mit Tastenkombinationen der Windows-Eingabesprache. |
| **Zelle einem Speicherplatz zuweisen** | `[Prefix]`, dann `Shift+1` bis `Shift+9` | Weist die aktuelle Zelle einem Hintergrundüberwachungsplatz zu. |
| **Überwachten Zellenspeicherplatz vorlesen** | `[Prefix]`, dann `1` bis `9` | Ruft den Wert des zugewiesenen Speicherplatzes ab und liest ihn vor. |
| **Direkt zu einem Speicherplatz springen** | `Alt` + `1` bis `9` | Verschiebt den Cursor sofort zu einem überwachten Speicherplatz. |
| **Zur vorherigen Zelle zurückspringen** | `[Prefix]`, dann `\` | Bringt Sie nach der Überprüfung eines Speicherplatzes sofort zur vorherigen Zelle zurück. |
| **Dialogfeld des Slot Managers** | `[Prefix]`, dann `Alt+M` | Öffnet ein Dialogfeld, in dem alle aktiven Überwachungen angezeigt und verwaltet werden können. |
| **Hintergrundüberwachung umschalten** | `[Prefix]`, dann `M` | Schaltet die Überwachung der Berechnungen im Hintergrund manuell ein oder aus. |
| **Alle Speicherplätze löschen** | `[Prefix]`, dann `Backspace` | Löscht alle gespeicherten Hintergrund-Zellenüberwachungen. |
| **POWERPOINT-ERWEITERUNGEN** | | |
| **Folienlayout-Analysator** | `[Prefix]`, dann `L` | Analysiert das räumliche Layout der aktuellen Folie und gibt es bekannt. |
| **Dokumentanalysator** | `[Prefix]`, dann `D` | Erstellt ein umfassendes Inhaltsverzeichnis und einen Zustandsbericht. |
| **Bulk Slide Organizer** | `[Prefix]`, dann `X` | Öffnet einen barrierefreien Dialog zum Neuanordnen mehrerer Folien. |
| **WORD-ERWEITERUNGEN** | | |
| **Formatierungsprüfer** | `[Prefix]`, dann `F` | Überprüft das aktuelle Dokument auf Inkonsistenzen bei der Formatierung. |
| **Dokumentanalysator** | `[Prefix]`, dann `D` | Analysiert das Layout und die Struktur des aktuellen Word-Dokuments. |
| **Dokumentelement-Analysator** | `[Prefix]`, dann `E` | Öffnet den Dialog Elements Dissector, um 20 Arten von Word-Dokumentelementen zu untersuchen, zu navigieren und zu bearbeiten. |
| **Fußnote an der Cursorposition vorlesen** | `[Prefix]`, dann `N` | Einmal drücken, um die Fußnote an der Cursorposition einschließlich ihrer Formatierung und eingebetteten Objekte vorzulesen. |
| **Footnote Viewer / Editor** | `[Prefix]`, dann zweimal `N` | Durch schnelles zweimaliges Drücken wird der formatierte Rich Note Browser für komplexe Notizen oder der Note Editor geöffnet. |
| **Endnote an der Cursorposition vorlesen** | `[Prefix]`, dann `Shift+N` | Einmal drücken, um die Endnote an der Cursorposition einschließlich ihrer Formatierung und eingebetteten Objekte vorzulesen. |
| **Endnote Viewer / Editor** | `[Prefix]`, dann zweimal `Shift+N` | Durch schnelles zweimaliges Drücken wird der formatierte Rich Note Browser für komplexe Notizen oder der Note Editor geöffnet. |
| **Kommentar und Antworten vorlesen** | `[Prefix]`, dann `C` | Einmal drücken, um den Kommentar an der Cursorposition, den Autor, den Erledigungsstatus, die Anzahl der Antworten und die letzte Antwort vorlesen zu lassen. |
| **Comment Editor und Antworten** | `[Prefix]`, dann zweimal `C` | Durch schnelles zweimaliges Drücken werden der Comment Editor und der Thread Replies Viewer geöffnet. |
| **Aus dem Notizenbereich zurückspringen** | `[Prefix]`, dann `\` | Stellt nach der Bearbeitung im Fußnoten- oder Endnotenbereich von Word die gespeicherte Cursorposition im Hauptdokument wieder her. |

*(Alle diese Befehle können auch direkt als eigenständige Tastenkombinationen im Dialog Eingabegesten von NVDA unter `BOA (Better Office Accessibility)` zugewiesen werden.)*

---

## 🚀 Funktionen

### Excel-Erweiterungen

#### 1. Arbeitsblattlayout-Analysator und Zwischenspeicherung

Scannen Sie jedes beliebige Excel-Arbeitsblatt sofort, um dessen Struktur, ausgeblendete Elemente und Datenblöcke zu erkennen.

* **Funktionsweise:** BOA scannt das Arbeitsblatt schnell und gibt die aktiven Datenblöcke bekannt. Außerdem werden Sie auf **ausgeblendete Arbeitsblattregisterkarten**, aktive **Filter**, **geschützte Modi** und **ausgeblendete äußere Begrenzungen** hingewiesen. Ein Beispiel: Wenn Spalten in der Nähe des rechten Randes des Arbeitsblatts ausgeblendet sind, werden Sie darüber informiert. Dadurch können Sie verhindern, dass Ihnen Daten außerhalb des sichtbaren Bereichs entgehen.
* **Datennavigation:** Nach dem Scan können Sie mit den Tastenkombinationen zum Springen zwischen Datenblöcken sofort mit dem Cursor zwischen den erkannten Datenblöcken wechseln. Dadurch lassen sich Tausende leerer Zellen mühelos überspringen.

#### 2. Bulk Sheet Organizer

Ordnen Sie mehrere Arbeitsblätter gleichzeitig neu an und sortieren Sie sie mithilfe eines vollständig barrierefreien Dialogfelds.

* **Funktionsweise:** Es wird ein Dialogfeld geöffnet, in dem Sie ein Arbeitsblatt auswählen und ihm eine neue Position zuweisen können. Geplante Verschiebungen werden in einer Datentabelle aufgelistet. Drücken Sie `Del`, um einen fehlerhaften Eintrag zu entfernen. Klicken Sie auf `OK`, und Ihre Arbeitsmappe wird sofort neu angeordnet.

#### 3. Quick Sheet Mover

Verschieben Sie das aktive Arbeitsblatt mithilfe von Tastenkombinationen sofort nach links, nach rechts, an den Anfang oder an das Ende.

#### 4. Barrierefreie Umbenennung von Arbeitsblättern

* Beim Umbenennen eines Arbeitsblatts hat NVDA standardmäßig Schwierigkeiten, die eingegebenen Zeichen vorzulesen.
* BOA fügt eine benutzerdefinierte Klasse `ExcelSheetRenameEdit` ein, die die Engine `SafeRichEdit` verwendet. Dadurch können Sie während der Umbenennung Zeichen, Wörter oder Zeilen präzise lesen. Diese Funktion erweitert das vorhandene standardmäßige Verhalten beim Umbenennen.

#### 5. Überwachung ausgeblendeter Zeilen und Spalten

* Überwacht proaktiv Ihre Bewegungen innerhalb des Tabellenrasters, damit Sie keine ausgeblendeten oder gefilterten Daten übersehen.
* **Übersprungene, unterbrochene Zellbereiche:** Wenn Sie einen stark unterbrochenen oder ausgeblendeten Bereich des Rasters überspringen, beispielsweise von Zeile 3 zu Zeile 10 wechseln, weil die Zeilen 4 bis 9 ausgeblendet sind, gibt BOA ausdrücklich die Meldung "Rows 4 through 9 hidden" aus. Dadurch wissen Sie immer, wenn Daten innerhalb der Struktur übersprungen wurden.

#### 6. Ansage der bedingten Formatierung

* Liest automatisch die Farbe, den Schriftstil und die Hintergrundfarbe von Zellen vor, die durch die Regeln der bedingten Formatierung von Excel dynamisch verändert wurden.
* Die Funktion gibt den tatsächlichen visuellen Zustand der Zelle wieder und nicht nur den zugrunde liegenden Rohwert. Wenn Sie die Zelle zum ersten Mal fokussieren, wird zunächst die Meldung "has conditional formatting, and some other minor details" ausgegeben. Für umfassende Informationen verwenden Sie die detaillierte Tastenkombination NVDA+E und F.

#### 7. Verbesserte Ansage von Auswahlen

Gibt bekannt, ob eine einzelne Zelle oder ein Zellbereich ausgewählt oder die Auswahl aufgehoben wurde.

#### 8. Zellenüberwachung

* **Cell Monitor:** Verwenden Sie die Befehlspfade, um bestimmte Zellen Speicherplätzen zuzuweisen. Mithilfe des zugewiesenen numerischen Speicherplatzes können Sie jederzeit zu diesen Zellen zurückspringen und ihre Werte vorlesen lassen.
* **Kontinuierliche Überwachung:** Den Speicherplätzen zugewiesene Zellen werden automatisch im Hintergrund überwacht. Wenn Excel eine Neuberechnung oder eine Zellbearbeitung ausführt, gibt BOA den neuen Wert sofort bekannt. Sie können die Überwachung manuell umschalten oder alle Speicherplätze über die entsprechenden Befehle löschen.
* **Excel: Verbesserungen von Cell Monitor Pro:**
    - **Slot Manager Dialog (`NVDA+E`, dann `Alt+M`):** Öffnet ein Dialogfeld mit einer Liste aller aktuell überwachten Zellen. Drücken Sie `Enter`, um sofort zu einer Zelle zu springen.
    - **Warp Back (`NVDA+E`, dann `\`):** Bringt Sie nach der Überprüfung eines Speicherplatzes sofort zu Ihrer vorherigen Arbeitszelle zurück.
    - **Direct Slot Jump (`Prefix + Alt` + `Slot Number`):** Ermöglicht den direkten Sprung zu einem zugewiesenen Zellenspeicherplatz.

#### 9. Power Editor

* **Excel: Power Editor (Barrierefreier Formeleditor):** Eine grundlegende Verbesserung für die Bearbeitung sehr umfangreicher Formeln.
    - **Einmal drücken: `NVDA+E`, dann `F2`:** Gibt sofort die unveränderte Formelzeichenfolge der aktiven Zelle bekannt. Wenn keine Formel vorhanden ist, wird "No formula" ausgegeben.
    - **Zweimal drücken: `NVDA+E`, dann `F2`:** Öffnet einen vollständig barrierefreien mehrzeiligen Editor, mit dem sehr umfangreiche und verschachtelte Formeln sicher bearbeitet werden können. Die native Taste `Enter` fügt Zeilenumbrüche ein, damit die Formel leichter gelesen werden kann. Mit `Ctrl+Enter` wird die Formel wieder in Excel gespeichert.
    - *Sicherheitsprüfungen:* Erkennt Syntaxfehler sicher, bevor diese Ihr Arbeitsblatt beschädigen können. Außerdem werden Fehler nach der Berechnung erkannt, beispielsweise `#NAME?` oder `#DIV/0!`. Wenn eine Formel fehlerhaft ist, werden Sie sofort gewarnt.

#### 10. Verbesserungen bei der Formelprüfung und Formelauswertung

* **Excel: Formula Auditing & Evaluation:** Es wurden benutzerdefinierte Tastenkombinationen hinzugefügt (`NVDA+E`, dann `Shift+P` und `NVDA+E`, dann `Shift+D`), um Vorläufer und Nachfolger zuverlässig nachzuverfolgen. Darüber hinaus ist das native Dialogfeld "Evaluate Formula" von Excel jetzt vollständig barrierefrei. NVDA liest die ausgewerteten Ergebnisse automatisch vor, während Sie die einzelnen Berechnungsschritte durchgehen.

### PowerPoint-Erweiterungen

#### 1. Barrierefreie Farbauswahl

* Aktiviert das Dialogfeld Custom Color in PowerPoint.
* Erkennt die Eingabefelder "Red", "Green" und "Blue" korrekt und liest sie ausdrücklich vor. Dies wird durch das Überschreiben von `PowerPointRGBEdit` ermöglicht.
* Macht das zuvor unsichtbare Hex-Eingabefeld zugänglich, sodass NVDA den vollständigen Hex-Farbwert korrekt vorlesen kann.

#### 2. Unterstützung des Standard-Farbrasters

* Bei der Navigation durch das sechseckige PowerPoint-Farbraster "Standard" wird normalerweise "Graphic" ausgegeben oder es erfolgt keine Sprachausgabe.
* BOA überwacht Ihre Pfeiltastenbewegungen innerhalb des Sechsecks und ruft unhörbar den ausgeblendeten Farbwert ab. Anschließend wird dieser in Echtzeit angesagt, beispielsweise "Color #FF0000".

#### 3. Bulk Slide Organizer

* **PowerPoint: Bulk Slide Organizer (Experimentell) (`NVDA+E`, dann `X`):** Ähnlich wie bei der entsprechenden Excel-Funktion können Sie jetzt mithilfe eines vollständig barrierefreien Dialogfelds mehrere PowerPoint-Folien gleichzeitig neu anordnen, verschieben und sortieren.

#### 4. Folienlayout-Analysator

* **PowerPoint: Slide Layout Analyzer (Experimentell) (`NVDA+E`, dann `L`):** Analysiert sofort die aktuell aktive Folie, um deren räumliches Layout und Barrierefreiheitsbeschränkungen zu erkennen. Dadurch wird eine vollständig reibungslose und reaktionsschnelle Nutzung mit dem Screenreader ermöglicht. Das bedeutet, dass Sie hier Details zur aktuellen Folie erhalten, ähnlich wie beim Sheet Layout Analyzer in Excel.

#### 5. Vollständiger Dokumentanalysator [PPT]

* **PowerPoint: Complete Document Analyzer (Experimentell) (`NVDA+E`, dann `D`):** Ein hochentwickeltes, im Hintergrund arbeitendes Barrierefreiheitswerkzeug, das eine vollständige Präsentation strukturell erfasst, ohne die Sprachausgabe von NVDA einzufrieren. Es stellt ein umfassend navigierbares virtuelles Inhaltsverzeichnis bereit, erkennt Abweichungen in der Lesereihenfolge (visuelle Reihenfolge gegenüber Z-Order), kennzeichnet Folien mit "Wall of Text" und erfasst komplexe Objekte wie SmartArt und Datentabellen.

#### 6. Verbesserungen bei der Bewegung und Anpassung von Formen

* **PowerPoint: Shape Movement Audio Mode (Experimentell):** Führt 3D-Raumklangsignale in die PowerPoint-Arbeitsfläche ein. Während Sie ein Objekt verschieben, erhalten Sie akustische Rückmeldungen über dessen Bewegungsrichtung und Begrenzungen. Dadurch wird das räumliche Orientierungsvermögen erheblich verbessert.

### Word-Erweiterungen

#### 1. Dokumentanalysator, inspiriert durch und abgeleitet von Pauls Word Access Add-on

* **Word: Document Analyzer (`NVDA+E`, dann `D`):** Zeigt sofort eine strukturelle Übersicht Ihres Word-Dokuments an. *(Ein besonderer Dank und eine besondere Anerkennung gelten Paul: Diese Funktion wurde direkt von seinem hervorragenden Add-on "Word Access" inspiriert. Wir sind ihm für seine grundlegende Arbeit in diesem Bereich sehr dankbar!)*

#### 2. Formatierungsprüfer

* **Word: Formatting Auditor (`NVDA+E`, dann `F`):** Durchsucht Ihr Word-Dokument nach Inkonsistenzen bei der Formatierung, um einheitliche visuelle Standards sicherzustellen.

#### 3. System für Fußnoten, Endnoten und Kommentare

Ein einheitliches System zum Lesen, Durchsuchen und Bearbeiten von Word-Anmerkungen sowohl in modernem Microsoft 365 (UIA) als auch in der klassischen Word-Version.

* **Navigationsmodus für Zeichen und Wörter:** Konfigurieren Sie **Footnotes**, **Endnotes** und **Comments** in den BOA-Einstellungen unabhängig voneinander. Zur Auswahl stehen (`Default NVDA behavior`, `Announce content (speech only)` oder `Announce content with acoustic earcons (beeps)`). Fußnoten werden standardmäßig direkt im Text vorgelesen. Optionale dezente Signaltöne (**600 Hz** beim Öffnen / **400 Hz** beim Schließen) trennen den Inhalt der Anmerkung vom Haupttext. Wenn Sie sich innerhalb einer kommentierten Textpassage bewegen, werden wiederholte Ansagen vermieden.
* **Kontinuierliches Lesen und Say-All-Modus:** Fußnoten, Endnoten und Kommentare können während **Say All**, beim zeilenweisen, absatzweisen und abschnittsweisen Lesen optional direkt im Text angesagt werden. Standardmäßig ist die Funktion auf `Off` eingestellt. Sie können alternativ `Speech only` oder `Speech with acoustic earcons` auswählen. Für Fußnoten, Endnoten, aktive Kommentare und das Ignorieren erledigter Kommentare stehen separate Kontrollkästchen zur Verfügung. Rich Notes lesen verschachtelte Listen, Hyperlinks, Tabellen, Bilder, Diagramme, eingebettete Objekte und Gleichungen in der richtigen Reihenfolge flüssig vor.
* **Bedarfsgesteuerte Überprüfung und intelligente Navigation (`NVDA+E`, dann `N`, `Shift+N`, `C`):**
    - **Einmal drücken:** Liest die Fußnote (`N`), Endnote (`Shift+N`) oder den Kommentar (`C`) an der Cursorposition vor. Bei Kommentaren werden auch der Autor, der Erledigungsstatus, die Anzahl der Antworten und die letzte Antwort angesagt.
    - **Zweimal drücken (`< 0.5 s`):**
        * **Reine Textnotizen:** Öffnet den **Note Editor** mit einer vier Spalten umfassenden Übersicht (`Mark / Index`, `Contents`, `Page`, `Preview`) oder eine **`Page X`-Ordnerstrukturansicht** (`Alt+V`). Dadurch können Sie einfachen Text bearbeiten und speichern (`Alt+S` / `Ctrl+S`).
        * **Komplexe Notizen (Rich Note Browser):** Notizen mit Tabellen, Bildern, Diagrammen, Gleichungen, Listen, Links oder Feldern werden in einem navigierbaren **Browse Mode Viewer** geöffnet. Unter NVDA 2026.3 und neueren Versionen steht dieser Viewer zur Verfügung. Bei älteren Versionen wird automatisch auf den Note Editor zurückgegriffen. Anklickbare Links und strukturierte Tabellen bleiben dabei erhalten. Verwenden Sie **`Alt+W`** (*Edit in Word*), **`Alt+P` / `Alt+N`** (*Previous / Next Note*, wenn mindestens zwei Notizen vorhanden sind), **`Alt+L`** (*All Notes List*), **`Alt+E`** (*Edit Plain Text*, nur für reine Textnotizen), **`Alt+C`** (*Copy*) oder **`Escape`** (*Close*).
        * **Kommentare:** Öffnet den **Comment Editor & Thread Viewer** mit einer dreispaltigen Liste (`Author`, `Status`, `Comment Preview`) oder eine **Comment & Replies Tree View** (`Alt+V`). Enthalten sind außerdem ein bearbeitbares Kommentarfeld (`Alt+S` / `Ctrl+S`) und ein schreibgeschützter Bereich für Antworten.
* **Seiten- und Überlaufberichte sowie Sicherheitsmechanismus:** Zeigt sowohl die Referenzseite des Haupttextes als auch an, ob eine Fußnote auf eine andere Seite überläuft oder wo der Inhalt einer Endnote erscheint. Die Bearbeitung als reiner Text wird bei Rich Notes aus Sicherheitsgründen blockiert. Dadurch wird verhindert, dass eingebettete Tabellen, Bilder, Links oder Gleichungen versehentlich gelöscht werden. Stattdessen werden Sie zur Verwendung von **Edit in Word (`Alt+W`)** geführt.
* **Edit in Word und Rückkehranker (`NVDA+E`, dann `\`):** Wenn Sie im Note Browser oder Note Editor **Edit in Word (`Alt+W`)** auswählen, gelangen Sie direkt zum Fußnoten- beziehungsweise Endnotenbereich von Word. Die betreffende Zeile wird dabei klar vorgelesen. Nach Abschluss der Bearbeitung drücken Sie **`NVDA+E`, dann `\`**, um direkt zu Ihrer exakt gespeicherten Position im Hauptdokument zurückzukehren und die wiederhergestellte Zeile anzuhören.
* **Tastenkombinationen für Dialogfelder:** Drücken Sie innerhalb des Note Editors und Comment Editors **`Alt+V`**, um zur Presentation View (`List view` / `Tree view`) zu wechseln. Mit **`Ctrl+Tab` oder `F6`** wechseln Sie zwischen der Notes-/Comments-Liste beziehungsweise Baumansicht und dem Texteditor. Mit **`Alt+B`** öffnen Sie Browse Formatted. Mit **`Alt+S` oder `Ctrl+S`** speichern Sie Ihre Änderungen. Mit **`Escape`** brechen Sie den Vorgang ab oder schließen das Dialogfeld.
* **Anpassbare Gesten:** Alle bedarfsgesteuerten Skripte können auch direkt im Dialog Eingabegesten von NVDA unter `BOA (Better Office Accessibility)` zugewiesen werden.

#### 4. Document Elements Dissector (`NVDA+E`, dann `E`)

Eine nicht blockierende Word-Arbeitsumgebung zum Scannen, Erkunden, Navigieren und Ändern von Dokumentelementen, ohne dass NVDA einfriert.

* **20 Elementtypen (`Alt+E`):** Untersuchen Sie **Comments**, **Revisions (Track Changes)**, **Footnotes**, **Endnotes**, **Bookmarks**, **Headings / Titles**, **Tables**, **Hyperlinks**, **Fields**, **Form Fields**, **Content Controls**, **Drawing Shapes (Floating)**, **Inline Shapes (Text Layer)**, **Frames**, **Sections**, **Spelling Errors**, **Grammatical Errors**, **Math Equations**, **Citations & References** und **Captions (Figures & Tables)**.
* **5 Suchbereiche (`Alt+S`) und schrittweises Laden:** Scannen Sie **Selection / Cursor Area** (oder den umgebenden Absatz), **Whole Document**, **Current Page**, **Cursor to End of Document** oder **Start of Document to Cursor**. Große Dokumente werden in reaktionsschnellen Paketen gescannt. Über die Schaltfläche **Load More (`Alt+L`)** können bei Bedarf weitere Elemente geladen werden.
* **Listenansicht und intelligente Baumansicht (`Alt+V`):** Wechseln Sie sofort zwischen einer einfachen **List view** und einer typbezogenen **Tree view**, ohne Word erneut scannen zu müssen. Dazu gehören verschachtelte Gliederungsebenen H1–H9 für Überschriften, `Page X`-Ankerordner mit Überlaufkennzeichnungen für Fußnoten und Endnoten, Ordner für aktive und erledigte Kommentare mit erweiterbaren Antworten, der Status Verified beziehungsweise Unresolved für Literaturangaben, Missing Alt Text beziehungsweise Has Alt Text / Text Boxes für Formen, Uniform beziehungsweise Irregular Structure für Tabellen sowie gruppierte Kategorien für Revisions, Hyperlinks, Bookmarks, Captions, Fields, Content Controls und Equations.
* **Umfassende Metadatenvorschau (`Alt+P`):** Lesen Sie auf einen Blick elementbezogene Details. Dazu gehören beispielsweise lineare mathematische Gleichungen und deren Kontext, die Überprüfung von Literaturquellen und der Satzkontext für Zitate, die Überprüfung benachbarter Abbildungen und Tabellen für Beschriftungen, Seiteneinstellungen von Abschnitten (Ränder in cm, Papierformat, Ausrichtung und Umbruchtyp), Status und Hilfetexte von Formularfeldern, Typen und Aktivierungszustände von Inhaltssteuerelementen, Abmessungen von Formen und Rahmen, Rechtschreibvorschläge sowie Hinweise von Microsoft Editor zur Überprüfung von Grammatikfehlern.
* **Direkte Aktionen und Tastenkombinationen:**
    - **Navigation und Lesen:** **`Enter`** oder **`Alt+G`** (*Go To*: Zum Element in Word springen oder einen Ordner in der Baumansicht ein- beziehungsweise ausklappen), **`Ctrl+Tab` / `F6`** (zwischen Filtern und Ergebnissen wechseln), **`Space`** (vollständigen Text beziehungsweise Ordnerstatus vorlesen), **`Ctrl+Space`** (neueste Kommentarantwort ansagen), **`Alt+C`** (*Copy All*-Zusammenfassung), **`Escape`** (*Close*).
    - **Bearbeitung und Aktionen:** **`Alt+O` / `Ctrl+O`** (*Open Link*), **`Alt+N` / `F2`** (*Rename Bookmark*), **`Alt+A`** (Rechtschreibkorrektur *Apply* oder Revision *Accept*), **`Alt+J`** (Revision *Reject*), **`Alt+T` / `Ctrl+T`** (*Edit Alt Text* für Formen), **`Alt+R`** (*Reply* auf einen Kommentar), **`Alt+M` / `Ctrl+M`** (*Modify Text* bei Kommentaren oder einfachen Fußnoten und Endnoten), **`Alt+U` / `Ctrl+U`** (*Modify Author* bei Kommentaren) und **`Alt+D` / `Delete`** (unterstützte Elemente *Delete* oder Bestätigung zum Verwerfen von Revisionen).

### Infrastruktur und technische Mechanismen

#### Command Prefix Mode

Um Konflikte zwischen Tastenkombinationen verschiedener NVDA-Plugins zu verhindern, verwendet BOA einen **Command Prefix Mode**:

1. Drücken Sie die Aktivierungstaste, um den Befehlsmodus aufzurufen. Sie hören einen hohen Signalton. Die Standardeinstellung ist NVDA+E.
2. Drücken Sie eine zweite Taste, um eine bestimmte Funktion auszuführen.
3. Wenn Sie eine ungültige Taste drücken, hören Sie einen Fehlerton.

#### Anpassung und Einstellungsbereich

* Die Funktionen von BOA sind vollständig modular aufgebaut und können jederzeit aktiviert oder deaktiviert werden. Navigieren Sie zu `NVDA Menu -> Preferences -> Settings -> BOA Office Enhancements`, um einzelne Funktionen ein- oder auszuschalten.
* **Intelligente Zugriffstasten:** Jede einzelne Einstellung verfügt innerhalb des Bedienfelds über eine mathematisch eindeutige `Alt+Key`-Zugriffstastenkombination. Drücken Sie beispielsweise `Alt+E`, um sofort zur Excel-Gruppe zu springen, `Alt+P` für PowerPoint und `Alt+W` für Word.
* Die Einstellungen werden sicher in einer eigenständigen JSON-Datei (`boa_settings.json`) gespeichert. Dadurch wird sichergestellt, dass Ihre zentrale NVDA-Konfiguration niemals beschädigt wird.
* Falls Microsoft Office in Zukunft einen Barrierefreiheitsfehler offiziell behebt, können Sie den entsprechenden Override-Hook von BOA sicher deaktivieren, ohne die übrigen Funktionen des Add-ons zu verlieren.
* **Anpassung der Eingabegesten:** Alle Funktionen sämtlicher Office-Anwendungen wurden ausdrücklich im nativen Dialog Eingabegesten von NVDA verfügbar gemacht. Dadurch können Sie jede Tastenkombination vollständig nach Ihren Wünschen anpassen.

#### Sicherheits- und Integrationsgrenzen

* Clipboard-Injektionen überprüfen streng die Prozess-IDs des Fensters im Vordergrund, um zu verhindern, dass Daten in andere Anwendungen gelangen.
* Benutzerdefinierte Tastenkombinationen für Excel, Word und PowerPoint werden im Dialog Eingabegesten von NVDA unter der Kategorie `"BOA (Better Office Accessibility)"` angezeigt.

---

## 📋 Systemanforderungen

* **NVDA:** Version 2026.1.0 oder höher (getestet bis Version 2026.3.1).
* **Anwendungen:** Microsoft Excel, Microsoft Word und Microsoft PowerPoint.

---

## 💾 Installation

1. Laden Sie die neueste `.nvda-addon`-Release-Datei herunter oder suchen Sie sie im nativen NVDA Add-on Store.
2. Wenn Sie die Installation über eine Datei durchführen, öffnen Sie die Datei oder verwenden Sie `NVDA's Add-on Store -> Install from external file`.
3. Starten Sie NVDA neu.

---

## 🛠️ Änderungsprotokoll

### Version 3.0.0

#### Neue Funktionen

* **Word: Document Elements Dissector (`NVDA+E`, dann `E`):** Eine schnelle und reaktionsfähige Arbeitsumgebung zum Scannen, Durchsuchen und Bearbeiten von **20 Arten von Word-Dokumentelementen**. Dazu gehören Comments, Tracked Revisions, Footnotes, Endnotes, Bookmarks, Headings, Tables, Hyperlinks, Fields, Form Fields, Content Controls, Floating & Inline Shapes, Frames, Sections, Spelling Errors, Grammatical Errors, Math Equations, Citations & References und Captions. Enthalten sind 5 Suchbereiche, das Laden in Paketen (**Load More**, `Alt+L`), umfangreiche Vorschauen und direkte Aktionen. Dazu gehören das Springen zu Elementen, das Öffnen von Links, das Umbenennen von Lesezeichen, das Anwenden von Rechtschreibkorrekturen, das Bearbeiten von Alt-Text, das Beantworten und Bearbeiten von Kommentaren sowie das Annehmen und Ablehnen von Revisionen.
* **Word: Footnotes, Endnotes & Comments Engine (`NVDA+E`, dann `N`, `Shift+N`, `C`, `\`):**
    - **Getrennte Steuerung für zeichenweise und kontinuierliche Wiedergabe:** Wählen Sie aus, ob Fußnoten, Endnoten und Kommentare während der Zeichen- beziehungsweise Wortnavigation, während Say All / Zeilen- / Absatzlesen oder in beiden Situationen vorgelesen werden sollen. Optional stehen dezente Rahmentöne zur Verfügung (**600 Hz** beim Start / **400 Hz** am Ende). Außerdem können erledigte Kommentare ignoriert werden.
    - **Bedarfsgesteuertes Lesen und intelligente Viewer:** Drücken Sie einmal `N` (Fußnote), `Shift+N` (Endnote) oder `C` (Kommentar), um die vollständigen Details an der Cursorposition anzuhören. Durch zweimaliges Drücken können Sie einfache Notizen bearbeiten, Kommentar-Threads verwalten oder umfangreiche Notizen mit Tabellen, Bildern, Gleichungen, Listen und Links in einem barrierefreien **Browse Mode**-Viewer unter NVDA 2026.3 und neueren Versionen durchsuchen.
    - **Seitenüberlauf und sichere Bearbeitung:** Zeigt an, wo sich Fußnoten und Endnoten befinden oder ob sie sich über mehrere Seiten erstrecken. Schützt komplexe Notizen vor versehentlichem Überschreiben als reiner Text. Außerdem können Sie direkt zu Word wechseln (**Edit in Word**, `Alt+W`) und mit `NVDA+E`, dann `\`, exakt zu Ihrer vorherigen Leseposition zurückkehren.
    - **Anpassbare Gesten:** Alle Befehle können im Dialog Eingabegesten von NVDA unter `BOA (Better Office Accessibility)` mit benutzerdefinierten Tastenkombinationen versehen werden.
* **Darstellungen als Listenansicht und Baumansicht (`Alt+V`):** Eine gespeicherte Umschaltfunktion zwischen **List view / Tree view** wurde für den Elements Dissector, den Note Editor (`Page X`-Ordner) und den Comment Editor (Kommentar-Antwort-Threads) hinzugefügt. Sie ermöglicht den Wechsel zwischen Bereichen mit `Ctrl+Tab` / `F6`, ohne dass der Fokus beim Aktualisieren der Ansichten springt.

#### Verbesserungen der Benutzeroberfläche und Kompatibilität

* **Erweiterter Word-Einstellungsbereich:** Das bisherige einzelne Dropdown-Menü für Fußnoten wurde durch separate Einstellungen für Elements Dissector, zeichen- und wortweise Navigation nach Typ, kontinuierliches Lesen mit Say All, Kommentarfilterung und bedarfsgesteuerte Hotkeys ersetzt. Ihre bisherigen BOA-Einstellungen bleiben dabei automatisch erhalten.
* **Verbesserte Zuverlässigkeit von Word 365 und Classic Word:** Der Zugriff auf Word-Dokumente im **Document Analyzer** und beim Lesen von Anmerkungen wurde verbessert. Dadurch funktionieren die Funktionen sowohl in modernem Microsoft 365 als auch in Classic Word zuverlässig.
* **Unterstützung für NVDA 2026.3.1:** Die Kompatibilität mit NVDA 2026.3.1 wurde getestet und aktualisiert.

### Version 2.0.1

#### Verbesserungen der Benutzeroberfläche

* **Registerkarten im Einstellungsdialog: [inspiriert von Vision Assistant Pro]** Der BOA-Einstellungsbereich wurde mithilfe von `wx.Notebook` in barrierefreie Registerkarten (&Excel, &Word und &PowerPoint) umstrukturiert. Dadurch wurde die Navigation mit dem Screenreader erheblich verbessert und lange scrollbare Listen wurden vermieden.
* **Kompatibilität mit NVDA 2026.2:** Die Kompatibilität mit NVDA 2026.2 wurde getestet und sichergestellt.

### Version 2.0.0

#### Neue Funktionen

* **PowerPoint: Complete Document Analyzer (Experimentell) (`NVDA+E`, dann `D`):** Ein hochentwickeltes, im Hintergrund arbeitendes Barrierefreiheitswerkzeug, das eine vollständige Präsentation strukturell erfasst, ohne die Sprachausgabe von NVDA einzufrieren. Es stellt ein umfassend navigierbares virtuelles Inhaltsverzeichnis bereit, erkennt Abweichungen in der Lesereihenfolge (visuelle Reihenfolge gegenüber Z-Order), kennzeichnet Folien mit "Wall of Text" und erfasst komplexe Objekte wie SmartArt und Datentabellen.
* **PowerPoint: Slide Layout Analyzer (Experimentell) (`NVDA+E`, dann `L`):** Analysiert sofort die aktuell aktive Folie, um deren räumliches Layout und Barrierefreiheitsbeschränkungen zu erkennen. Dadurch wird eine vollständig reibungslose und reaktionsschnelle Nutzung mit dem Screenreader ermöglicht. Das bedeutet, dass Sie hier Details zur aktuellen Folie erhalten, ähnlich wie beim Sheet Layout Analyzer in Excel.
* **PowerPoint: Bulk Slide Organizer (Experimentell) (`NVDA+E`, dann `X`):** Ähnlich wie bei der entsprechenden Excel-Funktion können Sie jetzt mithilfe eines vollständig barrierefreien Dialogfelds mehrere PowerPoint-Folien gleichzeitig neu anordnen, verschieben und sortieren.
* **PowerPoint: Shape Movement Audio Mode (Experimentell):** Führt 3D-Raumklangsignale in die PowerPoint-Arbeitsfläche ein. Während Sie ein Objekt verschieben, erhalten Sie akustische Rückmeldungen über dessen Bewegungsrichtung und Begrenzungen. Dadurch wird das räumliche Orientierungsvermögen erheblich verbessert. Wie bereits erwähnt, handelt es sich um eine experimentelle Funktion. Es werden Rückmeldungen erwartet, um sie weiter zu verbessern.
* **Word: Formatting Auditor (`NVDA+E`, dann `F`):** Durchsucht Ihr Word-Dokument nach Inkonsistenzen bei der Formatierung, um einheitliche visuelle Standards sicherzustellen.
* **Word: Document Analyzer (`NVDA+E`, dann `D`):** Zeigt sofort eine strukturelle Übersicht Ihres Word-Dokuments an. *(Ein besonderer Dank und eine besondere Anerkennung gelten Paul: Diese Funktion wurde direkt von seinem hervorragenden Add-on "Word Access" inspiriert. Wir sind ihm für seine grundlegende Arbeit in diesem Bereich sehr dankbar!)*
* **Word: Automatische Fußnotenansage:** Fußnoten werden beim Lesen jetzt automatisch direkt im Text angesagt. Das Verhalten richtet sich nach Ihren benutzerdefinierten BOA-Einstellungen. *(Hinweis: Die Unterstützung für Endnoten und Kommentare ist für eine zukünftige Version geplant.)*
* **Excel: Power Editor (Barrierefreier Formeleditor):** Eine grundlegende Verbesserung für die Bearbeitung sehr umfangreicher Formeln.
    - **Einmal drücken: `NVDA+E`, dann `F2`:** Gibt sofort die unveränderte Formelzeichenfolge der aktiven Zelle bekannt. Wenn keine Formel vorhanden ist, wird "No formula" ausgegeben.
    - **Zweimal drücken: `NVDA+E`, dann `F2`:** Öffnet einen vollständig barrierefreien mehrzeiligen Editor, mit dem sehr umfangreiche und verschachtelte Formeln sicher bearbeitet werden können. Die native Taste `Enter` fügt Zeilenumbrüche ein, damit die Formel leichter gelesen werden kann. Mit `Ctrl+Enter` wird die Formel wieder in Excel gespeichert.
    - *Sicherheitsprüfungen:* Erkennt Syntaxfehler sicher, bevor diese Ihr Arbeitsblatt beschädigen können. Außerdem werden Fehler nach der Berechnung erkannt, beispielsweise `#NAME?` oder `#DIV/0!`. Wenn eine Formel fehlerhaft ist, werden Sie sofort gewarnt.
* **Excel: Formula Auditing & Evaluation:** Es wurden benutzerdefinierte Tastenkombinationen hinzugefügt (`NVDA+E`, dann `Shift+P` und `NVDA+E`, dann `Shift+D`), um Vorläufer und Nachfolger zuverlässig nachzuverfolgen. Darüber hinaus ist das native Dialogfeld "Evaluate Formula" von Excel jetzt vollständig barrierefrei. NVDA liest die ausgewerteten Ergebnisse automatisch vor, während Sie die einzelnen Berechnungsschritte durchgehen.
* **Excel: Verbesserungen von Cell Monitor Pro:**
    - **Slot Manager Dialog (`NVDA+E`, dann `Alt+M`):** Öffnet ein Dialogfeld mit einer Liste aller aktuell überwachten Zellen. Drücken Sie `Enter`, um sofort zu einer Zelle zu springen.
    - **Warp Back (`NVDA+E`, dann `\`):** Bringt Sie nach der Überprüfung eines Speicherplatzes sofort zu Ihrer vorherigen Arbeitszelle zurück.
    - **Direct Slot Jump (`Alt` + `Slot Number`):** Umgeht den Prefix vollständig und springt sofort zu einem zugewiesenen Zellenspeicherplatz.
* **Anpassung der Eingabegesten:** Alle Funktionen sämtlicher Office-Anwendungen wurden ausdrücklich im nativen Dialog Eingabegesten von NVDA verfügbar gemacht. Dadurch können Sie jede Tastenkombination vollständig nach Ihren Wünschen anpassen.

#### Verbesserungen der Benutzeroberfläche

* **Einheitliche durchsuchbare Berichte:** Im gesamten Add-on wurde ein einheitliches HTML-Berichtssystem eingeführt. Funktionen wie der Excel Conditional Formatting Announcer, die Layout-Analysatoren und die Dokumentanalysatoren geben nicht mehr nur große Textblöcke aus. Ihre Ergebnisse werden jetzt in einem nativen, navigierbaren HTML-Fenster geöffnet. Dadurch können Sie die Daten in Ihrem eigenen Tempo überprüfen.
* **Excel: Verbesserte Überwachung von Nachfolgern und Vorläufern:** Die Sprachausgabe der nativen Formelverfolgungs-Tastenkombinationen von Excel wurde erheblich verbessert (`Ctrl+[` für direkte Vorläufer und `Ctrl+]` für direkte Nachfolger). NVDA gibt jetzt ausdrücklich bekannt, welche Zellen genau ausgewählt wurden.
* **Excel: Unterstützung für verbundene Zellen:** Verbundene Zellen werden jetzt vom Zellen-Tracker zum Überspringen von Lücken korrekt erkannt und ausdrücklich angesagt.

#### Fehlerbehebungen

* **Word: Doppelte Ansage von Listenelementen:** Ein temporärer Patch wurde implementiert, um den Fehler zu beheben, durch den NVDA Listenelemente in Absätzen in bestimmten Word-Ansichten doppelt vorliest.
* **Excel: Lokalisierungsfehler bei Cell Monitor:** Zugrunde liegende Tracking-Fehler, die durch die jüngsten Lokalisierungsaktualisierungen der Übersetzungen verursacht wurden, wurden behoben.

### Neuigkeiten in v1.6.1

* **Umfassende Dateilokalisierung:** Fehlende Zeichenfolgenübersetzungen innerhalb der Excel-Erweiterungsmodule wurden korrigiert. Dazu gehören beispielsweise Sheet Layout Analyzer und Quick Sheet Mover. Dadurch soll eine vollständige Lokalisierungsabdeckung von 100 % erreicht werden.
* **Erweiterte Übersetzungsunterstützung:** Dem System wurden 7 neue Sprachen hinzugefügt: Türkisch, Polnisch, Koreanisch, Ukrainisch, Tschechisch, Urdu und Punjabi.
  *(Hinweis: Diese Übersetzungen wurden mithilfe von KI erstellt. Daher können kleinere Übersetzungsfehler oder Ungenauigkeiten vorhanden sein.)*

### v1.6.0

* **Umfassende Übersetzungsunterstützung:** Das Add-on ist jetzt vollständig lokalisiert und unterstützt 17 Sprachen weltweit.
  *(Hinweis: Diese Übersetzungen wurden mithilfe von KI erstellt. Daher können kleinere Übersetzungsfehler oder Ungenauigkeiten vorhanden sein.)*
* **Strenge Codeverwaltung:** GPL-2.0-Urheberrechtshinweise wurden auf die gesamte Codebasis angewendet.

### Version 1.5.0

#### Neue Funktionen

##### End of Data Radar

Bei der Navigation durch große Tabellen kann es schwierig sein zu erkennen, ob eine leere Zelle bedeutet, dass Sie das Ende einer Liste erreicht haben oder ob sich lediglich eine Lücke innerhalb der Daten befindet. **End of Data Radar** fungiert als intelligente Grenzprüfung. Dadurch müssen Sie nicht mehr blind mit den Pfeiltasten durch leere Bereiche navigieren.

Sobald Sie zu einer leeren Zelle navigieren, scannt BOA sofort die verbleibenden Zellen in Ihrer Bewegungsrichtung. Wenn absolut keine weiteren Daten vorhanden sind, gibt die Funktion proaktiv eine entsprechende Meldung aus:

* *"No more data below"*
* *"No more data above"*
* *"No more data to the right"*
* *"No more data to the left"*

**Konfigurationsoptionen:**

Sie können diese Funktion über `NVDA Preferences -> Settings -> BOA Office Enhancements` konfigurieren. Da Tabellen komplexe, ausgeblendete Strukturen enthalten können, beispielsweise unsichtbare Formeln oder reduzierte Zeilen, bietet der Radar drei Betriebsmodi:

1. **Off:** Deaktiviert den Radar vollständig.
2. **Strict Memory Check (CountA) [Standard]:** Die sicherste und schnellste Methode. Sie überprüft den Rohspeicher der Tabelle. Wenn sich unterhalb Ihrer Position irgendetwas befindet, einschließlich ausgeblendeter Zeilen, Text, Zahlen oder unsichtbarer Formeln, bleibt die Funktion vollständig stumm, um Fehlalarme zu vermeiden. Die Meldung "No more data" wird nur ausgegeben, wenn der verbleibende Bereich des Arbeitsblatts mathematisch zu 100 % leer ist.
3. **Visible Data Only (Math Engine):** Eine hochentwickelte Engine für komplexe Tabellen. Sie filtert intelligent ausgeblendete Zeilen und unsichtbare Formeln heraus, beispielsweise `=""`. Die Funktion bleibt nur dann stumm, wenn sich tatsächlich sichtbare Zahlen oder Texte in Ihrem weiteren Navigationsweg befinden.

### Version 1.4 - 2026-06-12

#### Neue Funktionen

* **Cell Monitor:** Verwenden Sie die Befehlspfade, um bestimmte Zellen Speicherplätzen zuzuweisen. Mithilfe des zugewiesenen numerischen Speicherplatzes können Sie jederzeit zu diesen Zellen zurückspringen und ihre Werte vorlesen lassen.
* **Continuous Monitoring:** Den Speicherplätzen zugewiesene Zellen werden automatisch im Hintergrund überwacht. Wenn Excel eine Neuberechnung oder eine Zellbearbeitung ausführt, gibt BOA den neuen Wert sofort bekannt. Sie können die Überwachung manuell umschalten oder alle Speicherplätze über die entsprechenden Befehle löschen.

#### Fehlerbehebungen

### Version 1.3.0 — 2026-06-05

*Endgültige Veröffentlichung.*

#### Neue Funktionen

* **Sheet Layout Analyzer:** Eine leistungsstarke Infrastruktur zur Layoutanalyse wurde hinzugefügt. Sie erkennt sofort den Schutz des Arbeitsblatts, aktive Spaltenfilter, ausgeblendete Arbeitsblattregisterkarten und ausgeblendete absolute Begrenzungen. Erkannte Datenblöcke werden dabei zwischengespeichert.
* **Geführte Navigation zwischen Datenblöcken:** Nach der Analyse können Sie den Cursor sofort zwischen größeren Datengruppen verschieben. Leere Zellen werden dabei nahtlos übersprungen.
* **Conditional Formatting Announcer:** Erkennt automatisch die dynamische Farbe, den Schriftstil und die Hintergrundfarbe von Zellen, die durch die Regeln der bedingten Formatierung von Excel verändert wurden, und liest diese Informationen vor.
* **Explizite Zugriffstasten für Einstellungen:** Die BOA-Einstellungsoberfläche wurde vollständig überarbeitet, um die NVDA-Architektur strikt einzuhalten. Jedes Funktions-Kontrollkästchen verfügt jetzt über eine global eindeutige `Alt+Letter`-Tastenkombination. Dadurch werden Tastaturkonflikte verhindert und Probleme bei der Navigation über den Anfangsbuchstaben beseitigt.

#### Fehlerbehebungen

* **Erkennung absoluter Randbegrenzungen:** Die nativen COM-Prüfungen der `UsedRange`-Grenzen wurden durch absolute eindimensionale mathematische Grenzprüfungen ersetzt (`Row 1048576` und `Column 16384`). Dadurch wird sichergestellt, dass ausgeblendete Zeilen und Spalten auch dann erkannt werden, wenn sie weit außerhalb des aktiven Datenblocks liegen.
* **Sichere Abbruchmechanismen für verzögerte COM-Eigenschaften:** COM-Eigenschaftsschleifen wurden verbessert, um das Einfrieren von NVDA-Threads bei der Auswertung von Millionen zusammenhängender ausgeblendeter Strukturen zu verhindern.

### Version 1.2.0 — 2026-06-03

*Endgültige Veröffentlichung.*

#### Neue Funktionen

* **Zwischenspeicherung beim Anwendungsstart:** Eine umfassende architektonische Überarbeitung wurde durchgeführt. Die Kernmodule werden jetzt genau dann verzögert geladen, wenn Sie den Fokus auf Office-Anwendungen setzen. Dadurch werden Startverzögerungen beseitigt, der Fehler mit dem Fokus auf unbekannte Objekte in Umbenennungsdialogen vollständig behoben und die Struktur der Codebasis mit mehreren Dateien beibehalten.
* **Verbesserter Zell-Tracker (1D COM Math):** Die Logik zur Erkennung von Lücken zwischen ausgeblendeten Zellen wurde neu geschrieben. Es werden jetzt ausschließlich eindimensionale Querschnitte (`current_col` oder `current_row`) ausgewertet. Dadurch wird die COM-Berechnungslast um mehr als 16 Millionen Zellen reduziert. Navigationsblockaden beim Überspringen ausgeblendeter Bereiche werden damit sofort beseitigt.
* **Löschen des Prozessspeichers:** Die Überwachung des Excel Window Handle (`Hwnd`) wurde implementiert, um zu erkennen, wenn der Benutzer Excel schließt und erneut öffnet. Dadurch werden veraltete globale Zustandsdaten aktiv gelöscht. Außerdem wird die fehlerhafte Ansage "Sheet hidden" beim Öffnen einer neuen Arbeitsmappe "Book1" vollständig behoben.

#### Fehlerbehebungen

* **Doppelte Ansage von Zellenauswahlen:** Die unzuverlässige asynchrone Funktion `winUser.getKeyState` wurde entfernt und durch `api.getLastInputGesture()` ersetzt. Dadurch werden doppelte Ansagen bei der Verwendung von Shift+Pfeiltasten zuverlässig unterdrückt.
* **Deaktivierung der Grenzerkennung:** Der Proactive Boundary Detector wurde deaktiviert, um die Stabilität der nativen NVDA-Navigation zu schützen. Stattdessen wird vollständig auf den Tracker zum Überspringen von Lücken zurückgegriffen.

### Version 1.1.0 — 2026-05-30

*Endgültige Veröffentlichung.*

#### Neue Funktionen

* **Settings GUI:** Innerhalb von `NVDA -> Preferences -> Settings` wurde ein nativer BOA Office Enhancements-Bereich hinzugefügt, in dem Funktionen einfach ein- oder ausgeschaltet werden können.
* **SafeRichEdit Hook:** Verhindert unbemerkte Abstürze von NVDA bei der Interaktion mit RichEdit-Steuerelementen in Office 2024.
* **Anpassbare Hotkeys:** Alle BOA-Hotkeys sind jetzt vollständig im Dialog Eingabegesten von NVDA unter der Kategorie "Better Office Accessibility" verfügbar.
* **Excel: Erkennung beim Überspringen ausgeblendeter Zeilen und Spalten:** Gibt proaktiv bekannt, wenn Sie beim Navigieren ausgeblendete Zeilen oder Spalten überspringen. Dadurch werden keine gefilterten Daten übersehen. Die Funktion kann in den Einstellungen ein- oder ausgeschaltet werden.

#### Fehlerbehebungen

* **Thread-Sicherheit:** Alle blockierenden Verzögerungen (`time.sleep`) wurden entfernt und durch nicht blockierende asynchrone NVDA-Callbacks ersetzt. Dadurch wird sichergestellt, dass der Screenreader bei Hintergrundvorgängen nicht ins Stocken gerät.

### Version 1.0.0 — 2026-05-24

*Erste öffentliche Veröffentlichung.*

#### Neue Funktionen

* **Excel: Bulk Sheet Organizer:** Ordnet mehrere Arbeitsblätter mithilfe eines vollständig barrierefreien Dialogfelds sofort neu an.
* **Excel: Quick Sheet Mover:** Verschiebt das aktive Arbeitsblatt mithilfe von Tastaturbefehlen nach links, rechts, an den Anfang oder an das Ende.
* **Excel: Accessible Sheet Renaming:** Fängt das nicht barrierefreie native Umbenennungsfeld ab und ersetzt es durch ein zuverlässiges barrierefreies Dialogfeld.
* **Excel: Smart Selection Tracking:** Gibt die Auswahl und Aufhebung der Auswahl mehrerer zusammenhängender Zellen präzise bekannt.
* **PowerPoint: Accessible Color Pickers:** Ermöglicht NVDA, RGB- und Hex-Werte innerhalb des Custom Color-Dialogfelds korrekt vorzulesen.
* **PowerPoint: Unterstützung des Standard-Farbrasters:** Fängt die Navigation mit den Pfeiltasten ab, um ausgeblendete Hex-Codes aus dem nicht barrierefreien sechseckigen Farbraster vorzulesen.

---

## 🙏 Mitwirkende und Danksagungen

* **Paul (`paulber19`) — *Word Access* (`wordAccessEnhancement`, GPL-2.0):** Besonderer Dank für die grundlegenden Konzepte zu Word-Objekteigenschaften und Enumerationen, die den **Word Document Analyzer** und den **Word Document Elements Dissector** von BOA inspiriert haben.
* **Vision Assistant Pro:** Anerkennung für die Inspiration zum barrierefreien Registerkarten-Notebook-Layout im BOA-Einstellungsbereich (`&Excel`, `&Word`, `&PowerPoint`).
* **Tester und Personen, die Feedback beigetragen haben:** Unser aufrichtiger Dank gilt den NVDA-Benutzern und Community-Testern, deren praktische Rückmeldungen, Fehlerberichte und Vorschläge dazu beitragen, BOA weiterzuentwickeln und zu verbessern.