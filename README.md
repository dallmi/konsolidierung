# Kundenberater-Dateien: Prüfen, Konsolidieren, Aufteilen

Excel-Tool (VBA, ohne Python), das

1. die Vorlage schützt, damit Kopfzeile und Layout nicht verändert werden können,
2. **Schritt 1:** alle Dateien in einem Ordner inventarisiert und gegen ein Soll-Schema prüft (Spaltennamen, Reihenfolge, Anzahl, Datentypen, Pflichtfelder),
3. **Schritt 2:** bei bestandener Prüfung alle Dateien zu `_KONSOLIDIERT_<Ordner>_<Datum>.xlsx` zusammenführt. Die Datei steht durch das `_` im Explorer ganz oben.
4. **Schritt 3:** die konsolidierte Datei nach der Spalte *Zuteilung Junior Talent* aufteilt und pro Junior Talent eine eigene Datei in einen neuen Unterordner schreibt.

Alles läuft lokal in Excel. Kundendaten verlassen den Rechner nicht.

## Wichtig: zwei Dateien

| Datei | Wer bekommt sie | Format |
|---|---|---|
| **Vorlage** (eure Kundenliste) | die ca. 40 Kundenberater | `.xlsx`, ohne Makros |
| **Tool** (`Konsolidierungs-Tool.xlsm`) | nur ihr | `.xlsm`, mit Makros |

Eine `.xlsx` kann keine Makros enthalten. Die Makros stecken deshalb im separaten Tool. Für die Berater ist das von Vorteil: Sie bekommen eine normale Datei ohne Makro-Warnungen.

## Einrichtung (ca. 5 Minuten, einmalig)

1. Neue, leere Excel-Mappe öffnen.
2. `Alt + F11` öffnet den VBA-Editor. Dort **Datei → Datei importieren…** wählen und `modKonsolidierung.bas` auswählen. Die Datei enthält nur ASCII-Zeichen (Umlaute stehen im Code als `ChrW(…)`). Deshalb funktioniert der Import auch, wenn du sie direkt von GitHub herunterlädst. Alternativ kannst du ein leeres Modul anlegen (**Einfügen → Modul**) und den kompletten Inhalt der Datei hineinkopieren. Der Modulname spielt keine Rolle.
3. Im Editor in den Text `Public Sub Tool_Einrichten()` klicken und **F5** drücken.
4. Die Mappe speichern als **Excel-Arbeitsmappe mit Makros (\*.xlsm)**, z. B. `Konsolidierungs-Tool.xlsm`.

Danach gibt es das Blatt **Steuerung** mit Einstellungen und Buttons:

| Einstellung | Standard | Bedeutung |
|---|---|---|
| Blattname in den Dateien | leer | leer bedeutet: erstes Tabellenblatt |
| Kopfzeile | 1 | Zeile mit den Überschriften |
| Freigegebene Datenzeilen | 20000 | bleiben beim Blattschutz bearbeitbar |
| Passwort Blattschutz | leer | **bitte setzen**, steht im Klartext im Tool |
| Gesperrte Spalten in der Vorlage | leer | z. B. `Zuteilung Junior Talent`, falls Berater diese Spalte nicht befüllen sollen. Mehrere Spalten mit `;` trennen |
| Spalte für die Zuteilung | Zuteilung Junior Talent | danach teilt Schritt 3 auf |
| Präfix konsolidierte Datei | `_KONSOLIDIERT_` | Dateien mit diesem Präfix werden nie mitkonsolidiert |
| Junior-Dateien schützen | Nein | Ja sperrt die Kopfzeile der erzeugten Dateien |
| Rangfolge Vertraulichkeit | Public;Internal;Confidential;Strictly Confidential | bestimmt, welches Label die neuen Dateien bekommen (siehe unten) |

## Ablauf

**Einmalig vor dem Verteilen**

1. Mit **Schema aus Vorlage einlesen** die Original-Vorlage wählen. Das Blatt *Schema* zeigt dann alle Spalten. Pro Spalte *Datentyp* (Beliebig / Text / Zahl / Datum) und *Pflichtfeld* (Ja/Nein) prüfen und anpassen.
2. Passwort im Blatt *Steuerung* eintragen und **Vorlage schützen** ausführen. Das Makro:
   - sperrt die Kopfzeile und alles außerhalb von A2:<letzte Spalte>20001,
   - verhindert das Einfügen und Löschen von Spalten und Zeilen sowie Änderungen an den Blättern (Mappenschutz),
   - lässt Filtern und das Ändern der Spaltenbreite zu,
   - legt für Spalten vom Typ *Datum* bzw. *Zahl* eine Datenüberprüfung an, wo noch keine existiert.
3. Die Vorlage an die Berater verteilen.

**Wenn die Dateien zurück sind**

4. **Schritt 1: Ordner prüfen.** Ordner wählen. Das Ergebnis steht in zwei Blättern:
   - *Inventar*: eine Zeile pro Datei mit Status OK / WARNUNG / FEHLER und Details. Mehrere Befunde stehen durch `;` getrennt in einer Zelle, inhaltliche zuerst, der Hinweis auf fehlenden Blattschutz zuletzt, z. B. `Spalte B: "Segment" statt "Kundennummer"; "Letzter Kontakt": 2 Wert(e) mit falschem Typ …; Blattschutz ist nicht (mehr) aktiv`,
   - *Spaltenprofil*: oben eine **Übersicht** mit einer Zeile pro Datei und einer Spalte pro Spalte der Vorlage. Nur Zellen mit Problemen sind gefüllt und farbig markiert (rot = FEHLER, gelb = WARNUNG), z. B. `heißt "Kundensegment"` oder `2x falscher Typ: E4, E6`. Befunde ohne feste Spalte (Zusatzspalten, Blattschutz, leere Datei) stehen unter *Weitere Befunde*. Darunter die **Details pro Spalte** mit Status, Befund im Klartext und der Anzahl Text-, Zahl-, Datums-, Fehler- und leerer Werte. Die Detailliste hat einen Filter, z. B. auf Status ≠ OK.

   | Status | Bedeutung | Konsolidieren |
   |---|---|---|
   | FEHLER | Struktur weicht ab: Spalten fehlen, sind zusätzlich da, vertauscht oder umbenannt, Blatt fehlt, Datei defekt | gesperrt |
   | WARNUNG | Struktur stimmt, aber falscher Datentyp, leeres Pflichtfeld, leere Datei oder Blattschutz entfernt | nach Rückfrage |
   | OK | alles passt | ja |

5. **Schritt 2: Ordner konsolidieren.** Verwendet automatisch den zuletzt geprüften Ordner. Wurde seit der Prüfung eine Datei geändert, hinzugefügt oder entfernt oder das Schema angepasst, bricht das Makro ab und verlangt eine neue Prüfung. Ergebnis:
   - `_KONSOLIDIERT_<Ordnername>_<Datum_Uhrzeit>.xlsx` im selben Ordner,
   - leere Zeilen werden übersprungen,
   - die Spalte **Quelldatei** zeigt, aus welcher Berater-Datei eine Zeile stammt,
   - das Blatt *Quellen* dient als Nachweis: welche Dateien, mit welchem Stand, wie viele Zeilen.
6. In der konsolidierten Datei die (beige markierte) Spalte **Zuteilung Junior Talent** ausfüllen und speichern.
7. **Schritt 3: Nach Junior Talent aufteilen.** Ergebnis:
   - Unterordner `Aufteilung_Junior_Talents_<Datum_Uhrzeit>` mit einer Datei pro Junior Talent, z. B. `Anna Muster.xlsx`,
   - Zeilen ohne Zuteilung landen nach Rückfrage in `_NICHT_ZUGETEILT.xlsx`,
   - Groß- und Kleinschreibung und doppelte Leerzeichen spielen keine Rolle. Unterschiedliche Schreibweisen wie „Anna M.“ und „Anna Muster“ ergeben aber zwei Dateien. Tipp: In der konsolidierten Datei für die Zuteilungsspalte eine Dropdown-Liste der Junior Talents anlegen.

## Gestaltung

Alle Blätter des Tools und alle erzeugten Dateien haben ein einheitliches, schlichtes Design:

- Arial, Graustufen, keine Gitternetzlinien, keine bunten Tabellenformate.
- Titel in 22 pt mit feiner schwarzer Linie darunter. Darunter eine graue Stand-Zeile, in den erzeugten Dateien mit Datum, Anzahl Zeilen und Vertraulichkeit.
- Spaltenköpfe klein und fett mit dünner Linie. Datenzeilen in Dunkelgrau mit großzügigem Zeilenabstand und hellgrauen Trennlinien.
- Eingabefelder beige: die Einstellungen im Tool und die Zuteilungsspalte in der konsolidierten Datei.
- Status OK / WARNUNG / FEHLER im Inventar als dezente Farbmarkierung.

`Tool_Einrichten` formatiert die Blätter *Steuerung* und *Schema* samt Buttons direkt in diesem Stil. *Inventar* und *Spaltenprofil* bekommen dabei schon Titel, Spaltenköpfe und den Hinweis „Noch keine Prüfung“. Beim erneuten Einrichten werden beide Blätter geleert, weil auch der Prüfstatus zurückgesetzt wird. Danach Schritt 1 erneut ausführen. Bei jeder Prüfung werden beide Blätter neu in diesem Stil aufgebaut.

In den erzeugten Dateien steht die Kopfzeile in **Zeile 5**, weil oben der Titelblock sitzt. Schritt 3 findet die Kopfzeile automatisch.

## Vertraulichkeits-Labels (Sensitivity Labels)

- **Schritt 1** zeigt im Inventar pro Datei das Label. Verschlüsselte Labels sind mit `[verschlüsselt]` markiert. Das Meldungsfenster fasst zusammen, wie viele Dateien welches Label haben.
- **Schritt 2** gibt der konsolidierten Datei automatisch das **höchste Label aller Quelldateien**, gemäß der Rangfolge im Blatt *Steuerung*. Es reicht ein Teil des Label-Namens: „Strictly Confidential“ passt also auch auf „Strictly Confidential – Encryption off“. Das Blatt *Quellen* listet das Label jeder Quelldatei.
- **Schritt 3** übernimmt das Label der konsolidierten Datei für alle Junior-Dateien.
- Kann ein Label nicht automatisch gesetzt werden, meldet das Makro das am Ende deutlich. Das Label muss dann von Hand gesetzt werden.

**Empfehlung:** Setzt auf der Vorlage vor dem Verteilen *Strictly Confidential – Encryption off*. Verschlüsselte Dateien kann das Makro nur lesen, wenn das Label das Recht „Makros zulassen“ enthält. Sonst erscheinen sie in Schritt 1 als FEHLER. Ohne Verschlüsselung schützen nur noch die Ordnerberechtigungen die Daten. Der Ablageordner sollte deshalb entsprechend eingeschränkt sein.

Hinweis: Die Label-Funktion braucht Microsoft 365 / Excel 2021 oder neuer. In älteren Versionen läuft das Tool trotzdem, nur ohne Labels.

## Testen mit Beispieldaten

Im Ordner `Testdaten/` liegen **frei erfundene** Dateien:

- `Vorlage_Kundenliste.xlsx`: Muster-Vorlage mit Blatt „Kundenliste“,
- `Ordner_OK/`: drei korrekte Berater-Dateien. Damit lassen sich Schritt 1 bis 3 komplett durchspielen,
- `Ordner_mit_Fehlern/`: enthält
  - Clara: Text in einer Datumsspalte, ergibt WARNUNG,
  - David: Spalten vertauscht, ergibt FEHLER,
  - Eva: leer, ergibt WARNUNG.

### Automatischer Test

`tests/run_test.ps1` spielt alles in einem unsichtbaren Excel durch: Einrichten, Schema einlesen, Vorlage schützen, Schritt 1 bis 3. Meldungsfenster werden automatisch beantwortet, die Datei- und Ordnerauswahl wird durch die Pfade der Testdaten ersetzt. Gearbeitet wird auf einer Kopie der Testdaten in `%TEMP%\konsolidierung_test`. Das Repo bleibt unverändert.

```powershell
# Excel vorher schließen
.\tests\run_test.ps1
```

Das Skript schaltet für die Dauer des Tests „Zugriff auf das VBA-Projektobjektmodell vertrauen“ ein und setzt die Einstellung danach zurück. Nicht abgedeckt sind die echten Dialoge und Buttons sowie Vertraulichkeits-Labels.

### Beispielordner zum Ausprobieren von Hand

`tests/beispiele_erzeugen.ps1` legt unter `Dokumente\Konsolidierung_Ausprobieren` einen Spielordner mit frei erfundenen Daten an. Er liegt außerhalb des Repos, damit die erzeugten Dateien aus Schritt 2 und 3 nicht im Repo landen:

| Ordner | Inhalt | Schritt 1 |
|---|---|---|
| `0_Vorlage` | leere, ungeschützte Vorlage | – |
| `1_Ordner_OK` | 5 Berater, 42 Zeilen, Blattschutz mit Passwort `demo` | alles OK |
| `2_Ordner_mit_Fehlern` | Text im Datumsfeld, Blattschutz entfernt, Spalte umbenannt, Zusatzspalte, leere Datei | FEHLER |

```powershell
.\tests\beispiele_erzeugen.ps1          # neu anlegen
.\tests\beispiele_erzeugen.ps1 -Force   # bestehenden Ordner ersetzen
```

Die Anleitung liegt als `ANLEITUNG.txt` im Ordner. Wichtig: Im Blatt *Steuerung* das Passwort `demo` eintragen. Ohne Passwort prüft Schritt 1 den Blattschutz nicht.

## Grenzen und Hinweise

- **Blattschutz ist kein Sicherheitsmerkmal.** Er schützt das Layout vor Versehen, nicht vor Absicht. Genau das prüft Schritt 1 deshalb trotzdem.
- **Kopieren und Einfügen** aus anderen Dateien kann die Datenüberprüfung (Dropdowns, Datumsprüfung) überschreiben. Schritt 1 findet die Folgen als Typ-Warnung.
- Berater können geschützte Zeilen nicht löschen, sondern nur leeren. Leere Zeilen werden beim Konsolidieren ignoriert.
- Ordner auf **SharePoint/OneDrive** müssen lokal synchronisiert sein, also über den Windows-Explorer erreichbar. Netzlaufwerke (`\\server\...`) funktionieren direkt.
- Windows-Pfade dürfen höchstens ca. 218 Zeichen lang sein. Bei sehr tiefen Ordnerstrukturen schlägt das Speichern sonst fehl.
- Falls eure IT Makros nur **signiert** zulässt oder Vertraulichkeitskennzeichnungen beim Speichern erzwingt, bitte vorher mit der IT klären.
- Nur Windows-Excel. Mac wird nicht unterstützt (Scripting.FileSystemObject).
