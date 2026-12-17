# KVA Werkstattauftrag – Plan bis v2.0.0

**Stand: 17.12.2026 · Planung · Nächster Schritt: v1.7.0**

Ziel: Der Besteller prüft die erkannten Arbeiten im Carol-HUD und startet einen Auftrag. Das HUD zeigt danach für jede gewählte Aktion, was erledigt ist und was noch fehlt.

## Arbeitsliste

- [ ] [v1.7.0 – Carol-Daten und Filter](#v170-carol-daten-und-filter)
- [ ] [v1.8.0 – Persönliches Sheet und HUD](#v180-persönliches-sheet-und-hud)
- [ ] [v1.9.0 – Reifen Seng und Nachtrag](#v190-reifen-seng-und-nachtrag)
- [ ] [v2.0.0 – N4Parts und Abschluss](#v200-n4parts-und-abschluss)

## Festgelegt am 17.12.2026

- **N4Parts:** Checkbox und Start im KVA-HUD lösen die Bestellung ohne zweite Bestätigung aus. Bestellnummer **und** Warenkorb-/Packzettel-Download sind erforderlich.
- **Reifen Seng:** Montag bis Donnerstag bis einschließlich 11:45 Uhr heute, ab 11:46 Uhr Folgetag (Europe/Berlin). Bestellungen von Freitag bis Sonntag kommen auf die Montagsliste.
- **Tageslimit:** Maximal 78 Reifen je Liste, gezählt nach Menge in `D10:D`. Passt der Auftrag nicht mehr vollständig, den nächsten Bestelltag prüfen.
- **Tagesblatt fehlt:** Fehler melden, manuell bearbeiten. Kein Blatt anlegen oder kopieren.
- **Nachtrag, Spalte C:** `N4P123456 + Reifen Seng – Francesco`. Nur erfolgreich eingetragene Reifen kennzeichnen.
- **Reihenfolge:** Erst die Carol-Daten prüfen, danach die Bestellautomatisierung bauen.

## v1.7.0 Carol-Daten und Filter

Basis: [Carol-KVA v1.5.1](carol-kva-auftrag.user.js) und [NB-Bridge v1.0.5](../../Nachbestellungen/NB%20Panel%20Prebuild/carol-nb-panel-bridge.user.js).

- [ ] Leselogik der NB-Bridge für Carol übernehmen. Stock-ID, VIN, Modell, Kilometerstand, Erstzulassung, Getriebe und HU-Status dem aktuellen Fahrzeug zuordnen.
- [ ] Je Position Dienstleistung, Komponente, Schaden, Status, Partner, Standort und Kommentare abrufen. Prüfen, welche API-Felder den Partner **der Position** ausweisen. Der Hauptpartner des Fahrzeugs allein reicht nicht.
- [ ] Auch Arbeiten ohne Ersatzteil berücksichtigen. Positionen aus mehreren Datenquellen anhand ihrer IDs zusammenführen. Bei fehlender Zuordnung im HUD zur Prüfung anzeigen.
- [ ] Kein automatisches „Zeige alle Services“ mehr. Beim Stockwechsel alte Daten und verspätete Antworten verwerfen.
- [ ] Nur beauftragte, relevante Positionen aus Autohero Hemau Mechanik – Workshop Hemau, Lack + Delle und Team Matijevic GbR übernehmen. Dienstleistungen und „Ersetzen“ dem passenden Werkstattfeld zuordnen.
- [ ] Autohero Hemau – Workshop Hemau **ohne Mechanik**, GTÜ und Imperfections ausschließen. Diagnose samt Fehlercodes, HU und Nachuntersuchung nicht als Arbeiten importieren. Die separate HU-/Nachuntersuchungsangabe bleibt erhalten.
- [ ] Ausschlüsse vor Freitext- und Schlagworterkennung anwenden. Keine Dokumente, Fotos, Reinigungen, eingebetteten Doppelpositionen oder rohen Diagnosekommentare in „Sonstige Mechanik“.
- [ ] Motorölmenge auch aus einem reinen Mengenkommentar zur passenden Ölposition lesen: `4,20 Liter`, `4,20L`, `4.20 L`, `4L`. Im HUD korrigierbar machen und als Zahl nach `Input!B13` übertragen. Widersprüche anzeigen.

**Abnahme:** Beim gezeigten Carol-Beispiel bleiben beide Vorderreifen erhalten. Diagnose mit `B133E:15`/`B133D:15`, HU und Nachuntersuchung erzeugen keine Mechanikzeile. Ein Fahrzeugwechsel übernimmt weder Ölmenge noch Positionen des Vorgängers.

## v1.8.0 Persönliches Sheet und HUD

Basis: [KVA-Backend v1.6.0](KVA_Server.js), [Carol-HUD](carol-kva-auftrag.user.js) und [Apps-Script-HUD](KVA_HUD.html).

- [ ] Beim ersten Öffnen im Zahnrad-Menü Bestellername und persönliches Werkstattauftrag-Sheet abfragen. Web-App-URL separat behalten. Einstellungen je Browserprofil speichern und änderbar machen.
- [ ] Sheet-Link, Zugriff und Tabs `Input` / `Reparaturauftrag` prüfen. Aktiven Namen und Ziel anzeigen. Bei Fehler stoppen, niemals auf die bisherige Standarddatei ausweichen.
- [ ] Persönliche Sheet-ID für Metadaten, Cache, Lesen, Schreiben, Reset, PDF und Übertrag verwenden. Nachtrag und Reifen Seng bleiben zentral.
- [ ] Bestehende Optionen für PDF-Upload, Carol-Status und Übertrag beibehalten. Zwei neue, standardmäßig ausgeschaltete Optionen: „Reifen bei Reifen Seng eintragen“ und „N4Parts-Warenkorb automatisch bestellen“.
- [ ] Bei gewählter Bestellung Nachtrag einschließen. Vor dem Start Stock-ID, Besteller, Ziel, Bestelloptionen und erkannte Positionen anzeigen.
- [ ] Fortschrittsbalken aus den gewählten Schritten berechnen. Pro Schritt Uhrzeit, Status, Ergebnis und Fehler protokollieren. Log kopierbar machen und Auftragsstand bei Reload erhalten.
- [ ] Drive-Speicherung, Carol-Upload und Nachtrag getrennt auswerten. Kein Gesamterfolg bei fehlgeschlagenem Teilschritt.

**Abnahme:** Zwei Besteller arbeiten parallel in getrennten Kopien. Weder Reset noch PDF greifen auf die andere Kopie zu. Bei ungültigem Link bleibt jedes Sheet unverändert.

## v1.9.0 Reifen Seng und Nachtrag

### Reifen Seng

[Bestellliste](https://docs.google.com/spreadsheets/d/1NTWkl4r40VUb8hM3Zk5BYWofdxn0FgtZh4DJpOufSd8/edit?gid=1519843003) · Tagesblatt nach Namen wählen, nicht nach fester `gid`.

- [ ] Nur bei aktivierter Checkbox und erkannten Reifenwechseln eintragen. Vorne/hinten und links/rechts einschließlich Schreibvarianten wie „ernuern“ erkennen. Jede Position einmal zählen.
- [ ] Kommentar je Position auswerten. Gleiche Spezifikationen zusammenfassen, unterschiedliche Größen, Saison oder Indizes getrennt schreiben.
- [ ] Beispiel aus Carol: zweimal `215/55 R18 99V // Allwetterreifen bei Reifen Seng` vorne links/rechts ergibt **eine Zeile**, Menge `2`, Saison `Ganzjahres`, Größe `215/55 R18`, Lastindex `99`, GW-Index `V`. Dropdown-Werte vor dem Schreiben prüfen.
- [ ] Vorschau und Korrektur im HUD anbieten. Fehlende Pflichtangaben und unklare Originalbereifung nicht erfinden. Bereits als „Bestellt“ markierte Carol-Positionen auf vorhandene Seng-Einträge prüfen.

#### Bestelltag und Kapazität

- [ ] Beim Eintragen die Ortszeit in `Europe/Berlin` prüfen. Montag bis Donnerstag bis 11:45:59 das heutige Blatt wählen, ab 11:46:00 den Folgetag. Von Freitag 00:00 Uhr bis Sonntagabend unabhängig von der Uhrzeit mit Montag beginnen.
- [ ] Pro Tagesblatt die Mengen in `D10:D` addieren, nicht die Zeilen zählen. Die angezeigte Gesamtsumme in `D8` weder mitzählen noch überschreiben.
- [ ] Alle Reifen einer Stock-ID aus diesem Auftrag zusammenrechnen, auch bei mehreren Größen. Nur eintragen, wenn bisherige Summe plus neue Menge höchstens **78** ergibt. Bestehende Einträge nicht verschieben.
- [ ] Reicht der Platz nicht, den gesamten Auftrag auf dem nächsten Bestelltag prüfen. Samstag und Sonntag überspringen. Bei weiteren vollen Listen wiederholen, bis Platz ist oder ein benötigtes Blatt fehlt.
- [ ] Fehlt ein benötigtes Blatt, stoppen und Datum sowie manuelle Aufgabe im HUD anzeigen. Kein anderes Blatt suchen, keinen Erfolg oder „+ Reifen Seng“ melden.
- [ ] Kapazität und Duplikate direkt vor dem Schreiben unter derselben Sperre erneut prüfen. Im HUD Zielblatt, Belegung vor und nach dem Eintrag und Grund für einen Datumswechsel anzeigen. Bestätigte Einträge nach einem Reload nicht erneut einplanen.
- [ ] Ab `B10` nach dem letzten Listeneintrag anhängen. Leere, vorformatierte Dropdown-Zeilen nicht als belegt zählen. Zielzeile vor dem Schreiben prüfen, parallele Einträge absichern und Ergebnis zurücklesen.

**Grenzfälle für die Abnahme:**

- Donnerstag, 17.12.2026, 11:45:59 → `Datum 17.12.2026`; 11:46:00 → `Datum 18.12.2026`, sofern Platz ist.
- Freitag, 18.12.2026, 08:00 Uhr bis Sonntagabend → `Datum 21.12.2026`. Ist Montag voll, Dienstag prüfen.
- 76 + 2 → Liste mit 78 abschließen. 76 + 4 → alle vier auf den nächsten Bestelltag. Bei bereits 78 oder 80 Reifen nichts mehr ergänzen.
- Zwei gleichzeitige Aufträge mit je zwei Reifen bei 76 → nur einer passt noch auf die Liste. Monats- und Jahreswechsel mitprüfen.

**Spalten laut Vorlage:** B Stock-ID · C Fahrgestellnummer · D Menge · E Saison · F Größe · G Lastindex · H GW Index · I Kommentar · J Originalbereifung. **K „Angeliefert“ und bestehende Formatierungen bleiben unangetastet.**

### Nachtrag Refurbishment für KVA extern

[Nachtrag](https://docs.google.com/spreadsheets/d/1NHhS7vSJB0S9NwqoCducgjw3pcIulCQlEO_JpLg-v4g/edit?gid=0) · `Tabellenblatt1`

- [ ] Bestehenden Übertrag nach A (Stock-ID) und B (Schäden) verwenden. Die erzeugte Zeile mit dem Auftrag verknüpfen. Vorbelegtes `Extern` in C und `Bestellt` in E machen eine sonst freie Zeile nicht belegt.
- [ ] Vor jeder Aktualisierung Stock-ID in A erneut prüfen. Bei verschobener Zeile nur eindeutig zuordenbare Treffer verwenden. Keine fremden Kommentare überschreiben.
- [ ] C erst anhand bestätigter Ergebnisse aktualisieren. E (Status) und F (Übertrag/Sync) unverändert lassen.
- [ ] Reifen-Erkennung allein setzt keinen Seng-Vermerk. Fehlgeschlagene Nachträge nachholen, ohne erneut zu bestellen.

**Ergebnis in C:**

- Keine bestätigte Bestellung: `Extern`
- Nur Reifen Seng: `Extern + Reifen Seng – Francesco`
- Nur N4Parts: `N4P123456 – Francesco`
- Beides: `N4P123456 + Reifen Seng – Francesco`

**Abnahme:** Tests mit 2 und 4 Reifen, Mischbereifung, fehlendem Blatt, zwei parallelen Einträgen und wiederholtem Start. Im HUD stehen Zielblatt, Zeile, Menge und tatsächlicher Nachtragstext.

## v2.0.0 N4Parts und Abschluss

Basis: [N4Parts Stock-ID-Suche v3.2](../../N4Parts/n4parts-stockid-suche.user.js).

- [ ] Bestehenden N4Parts-Tab ansprechen oder bei Bedarf öffnen. Auftrag mit Stock-ID und eindeutiger Vorgangs-ID an das N4Parts-Skript übergeben. Nur ein Tab darf übernehmen.
- [ ] Stock-ID als vollständige Kennung prüfen, nicht als beliebigen Teiltreffer. Bei keinem, mehreren, leeren oder abweichenden Warenkörben stoppen.
- [ ] Bei aktivierter KVA-Checkbox den eindeutigen Warenkorb öffnen und ohne „JA jetzt bestellen“ absenden. Den eigenständigen manuellen N4Parts-Ablauf beibehalten.
- [ ] Packzettel per E-Mail versenden und Warenkorb-/Packzettel-PDF herunterladen. Den Download auch dann ausführen, wenn die Nummer schon im HUD sichtbar ist.
- [ ] Frische N4P-Nummer aus dem laufenden Vorgang übernehmen, kopieren und direkt ans KVA-HUD melden. Die Tabellenübertragung darf nicht von der Zwischenablage abhängen.
- [ ] Bestellnummer und Download separat prüfen und protokollieren. Blockierten Download oder fehlende Nummer einzeln nachholen. Bei unklarem Bestellstatus niemals automatisch erneut absenden.
- [ ] Bestellnummer, Besteller und ggf. bestätigten Seng-Eintrag in Nachtrag C zusammenführen. Bei einem Schreibfehler nur die Aktualisierung wiederholen.
- [ ] Falls gewählt, Carol-Ersatzteilstatus und Nachautorisierung erst nach bestätigten Bestellschritten abschließen. Offene Aufgaben sichtbar lassen.
- [ ] Abschlussergebnis mit Stock-ID, Besteller, PDF, Bestellnummer, Download, Tabellenzeilen und offenen Schritten anzeigen.

**Abnahme:** Zuerst mit Testdaten ohne echte Bestellung prüfen. Fälle: keine Bestelloption, nur Seng, nur N4Parts, beide, mehrdeutiger Treffer, Tab-Wechsel, Reload nach Absenden, fehlende Nummer, blockierter Download und Tabellenfehler. Kein Wiederholungsversuch darf eine zweite Bestellung auslösen.

## Je Version

- [ ] Abnahmekriterien prüfen und erledigte Punkte abhaken.
- [ ] Betroffene Skriptversionen und [Changelog](CHANGELOG.md) mit Datum und kurzer Änderung aktualisieren.
