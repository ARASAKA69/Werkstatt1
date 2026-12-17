# KVA Werkstattauftrag – Plan bis v2.0.0

**Stand: 17.12.2026 · v1.7.x & v1.8.1 abgeschlossen (78 lokale Tests bestanden) · Nächster Schritt: v1.9.0 – Reifen Seng und Nachtrag umsetzen**

Diese Checkliste bleibt lokal. Nach jedem Umsetzungsschritt Stand, Tests und offene Punkte aktualisieren.

Ziel: Der Besteller prüft die erkannten Arbeiten im Carol-HUD und startet einen Auftrag. Das HUD zeigt danach für jede gewählte Aktion, was erledigt ist und was noch fehlt.

## Arbeitsliste

- [x] [v1.7.0 – Carol-Daten und Filter](#v170-carol-daten-und-filter) – v1.7.15 Basis mit 5 Live-Fahrzeugen bestätigt
- [x] [v1.8.0 – Persönliches Sheet und HUD](#v180-persönliches-sheet-und-hud) – live bestätigt (persönliche Sheet-ID, Profil, Log & 77 Tests; nur Tampermonkey-HUD in Carol, `KVA_HUD.html` ungenutzt)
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

Stand: [Carol-KVA v1.7.15](carol-kva-auftrag.user.js) mit Leselogik aus der [NB-Bridge v1.0.5](../../Nachbestellungen/NB%20Panel%20Prebuild/carol-nb-panel-bridge.user.js). [Backend v1.7.10](KVA_Server.js) lokal, automatischer Katalogabgleich im Puma-Bericht mit 86 Codes im Sheet.

- [x] Stock-ID, VIN und Modell per `refurbishmentDetails` laden. Kilometerstand, Erstzulassung, Getriebe und HU-Status nur von der passenden Carol-Seite ergänzen.
- [x] Dienstleistung, Komponente, Schaden, Status, Partnerverbindungs-ID und Kommentare aus den effektiven Werten der Nachautorisierung lesen.
- [x] Auch Arbeiten ohne Ersatzteil berücksichtigen. API-Positionen über ihre IDs zusammenführen. Unklare Zuordnungen im HUD zur Prüfung anzeigen.
- [x] Mechanik, Lack/Delle, Team Matijevic und KFZ-Dellentechnik Reinhold Fichtel automatisch aufklappen. GTÜ und allgemeines Hemau geschlossen lassen. Beim Stockwechsel alte Daten und verspätete Antworten verwerfen.
- [x] Partnerfilter für Autohero Hemau Mechanik – Workshop Hemau, Lack + Delle und Team Matijevic GbR. Beauftragte Dienstleistungen und „Ersetzen“ passenden Werkstattfeldern zuordnen. Eindeutige Reifenwechsel aus der Ersatzteilübersicht auch ohne Partnernamen erkennen.
- [x] Autohero Hemau – Workshop Hemau **ohne Mechanik**, GTÜ und Imperfections ausschließen. Keine pauschale Diagnoseposition, keine technischen Fehlercodes, HU oder Nachuntersuchung als Arbeiten importieren. Die separate HU-/Nachuntersuchungsangabe bleibt erhalten.
- [x] Ausschlüsse vor der Zuordnung anwenden. Keine Rohkommentare oder ungeklärten Einträge automatisch in „Sonstige Mechanik“ oder „Sonstige Ersatzteile“ übernehmen.
- [x] Motorölmenge aus dem passenden Kommentar lesen: `4,20 Liter`, `4,20L`, `4.20 L`, `4L`. Korrigierbare Übergabe an das bestehende Backend für `Input!B13`. Widersprüche anzeigen.
- [x] **Erster Live-Abgleich v1.7.0:** Beim Ford Kuga wurden Fahrzeug, HU und vier Reifen erkannt. Partnerabfrage fehlgeschlagen; Carol liefert interne Codes auch bei deutscher Sprache.
- [x] **v1.7.1:** Wartungs- und Reifencodes übersetzen, bestätigte Wartungspositionen aus der Ersatzteilliste abgleichen, HU und eingebettete Leistungen vor der Warnliste entfernen. Bereits sichtbare Partner über dieselbe Verbindungs-ID zuordnen.
- [x] **Live-Abgleich v1.7.1:** Vier Reifen und sechs Wartungsarbeiten erkannt. API-Feld `id` der Partnerliste abgelehnt, Mechanik nicht automatisch geöffnet. Ölmenge steht im übergeordneten Wartungskommentar. „Ersetzen“ ohne eigenes Werkstattfeld fehlte.
- [x] **v1.7.2:** Fehlerhafte Partnerabfrage entfernt. Erlaubte Servicekarten nacheinander öffnen, Inhalte abwarten und über die Partnerverbindungs-ID ergänzen. Doppelte Kommentare zusammenführen.
- [x] `5w20 4,05L` aus der Wartung als `4,05` übernehmen. Für „Ersetzen“ ohne Standardfeld den bereinigten Schadenstext oder die Komponente in D24:D29 setzen. Explizite Hinweise „Bei Wartung hinzugefügt“ einmal übernehmen.
- [x] **v1.7.3:** Kurze Diagnosehinweise bis 150 Zeichen bei erlaubten Partnern als „Sonstige Mechanik“ übernehmen. Im Kuga-Beispiel „Reifendruckkontrollsystem ohne Funktion“ einmal als Freitext und „Diverse Fehlermeldungen im Fehlerspeicher, siehe Bericht“ als Haken „Fehlerspeicher löschen“. Technische Fehlercode-Blöcke bleiben ausgeschlossen.
- [x] **Live-Abgleich v1.7.3:** Ford Kuga mit 20 erkannten Positionen ohne Partnerwarnung, 4,05 Liter, drei Mechanikfreitexten, Fehlerspeicher und Beilackieren der Tür hinten links im HUD.
- [x] **v1.7.4:** Über ⚡ im HUD-Kopf den letzten Scan mit API-Datentypen, geöffneten Bereichen, anonymen Partnergruppen, Status, Ziel und Prüfgründen kopieren. Keine freien Kommentare, VIN, Stock-ID oder Anmeldedaten im Bericht.
- [x] `left-mirror-housing` und `right-mirror-housing` → Außenspiegelgehäuse links/rechts, `PAINTLESS_DENT_REPAIR` → Delle drücken. Auftrag und Partner müssen weiterhin passen.
- [x] Kein Gesamtverzeichnis im vorliegenden API-Code belegt. Bis zu 3.000 verschiedene technische Codes aus normal eingelesenen Aufträgen lokal sammeln. Keine automatische Flottenabfrage.
- [x] **Live-Abgleich v1.7.4:** Vier unterschiedliche Berichte, 66 lokal beobachtete Codes. Beide Spiegelgehäuse korrekt übernommen, Partner der Delle hinten links noch unbekannt. Doppelmeldungen bei abweichenden API- und Kartennamen.
- [x] **v1.7.5:** Beauftragte Reparaturen ohne eigenes Feld einmal als „Bauteil reparieren“ in D24:D29 übernehmen. Deutsche Servicekarten auch für neue Bauteile nutzen. Offene Aufträge, unbekannte Partner und unlesbare Bauteilcodes nicht automatisch eintragen.
- [x] Reparatur, Kotflügellackierung, Ölverlust, Schalldämpfer, Batterie und Bremsen mit deutschen Karten abgleichen. Separates Ersatzteil nur bei genau einem passenden bestätigten Schaden zusammenführen.
- [x] [Lokale Tests](../tests/carol-kva-auftrag.test.cjs): `node --test KVA/tests/carol-kva-auftrag.test.cjs` – 70/70 bestanden, einschließlich Werkstattfeldern, Auftragsübergabe, Statusprüfung, Timeout-/Drive-Fehlerprüfung, Freitextüberlauf und simuliertem Team-Abgleich.
- [x] **Live-Abgleich v1.7.5:** Fünf Berichte. Spiegel, Lenkrad, Dachhimmel, Ölverlust E14, Schalldämpfer, Kotflügel, Bremsen und zusammengeführte Ersatzteile korrekt. Offen: Delle ohne Partner, „Andere“ ohne Bauteil, `CAR_INSPECTION`, Heckwischer doppelt.
- [x] **v1.7.6:** Lernfunktion API-Code ↔ deutsche Karte (eindeutig, gleiche Dienstleistung und Seite, lokal gespeichert, rücksetzbar). Heckwischer fest zugeordnet, `CAR_INSPECTION` gefiltert, kurze „Andere“-Kommentare nach D24:D29, Partnerbereiche im ⚡-Bericht.
- [x] **Live-Abgleich v1.7.6:** Fünf Berichte, 75 Codes. Stoßstange vorne, Hutablage und Bruch korrekt gelernt. Zweite „Andere“-Karte fehlte, OE-Daten statt Arbeitsauftrag, zwei fehlende Ölmengen, Batterie- und Getriebeölzuordnungen offen.
- [x] **v1.7.7:** „Andere“ vor dem Zusammenführen nach Arbeitstext trennen, Bestelldaten abschneiden, B21/E2/B22 zuordnen, `Ltr.` und sichtbare Mengenangabe bei bestätigtem Ölwechsel trotz abgelehntem Wartungskopf berücksichtigen. Unklare Karten im HUD melden, B13 in der Diagnose anzeigen.
- [ ] **Live-Abgleich ab v1.7.7:** Alfa 4,30 L, B21 und Gurt; Infiniti E2; VW B22 und Kennzeichenhalter als Freitext; Fiat 2,80 L; Opel „Hutablage ersetzen“ ohne Bestelldaten.
- [x] **v1.7.8:** T-Cross-Bericht aus v1.7.6: „Team Matijević GbR“ wegen `ć` ausgelassen. Beide Schreibweisen abgleichen. Bestätigt: Lack mit „+Rep“ oder „Instandsetzen und lackieren“ zusätzlich Aktion 5, „Remove Rat trap“ ausschließlich E20.
- [ ] **Live-Abgleich v1.7.8:** T-Cross automatisch öffnen: Team Matijević, Tür hinten rechts 2:33 Aktion 3 und 4,00 L. Delle hinten links beim früheren Fahrzeug separat prüfen. Lackaktionen 1+5 bzw. 2+5 und E20 im Auftrag kontrollieren.
- [x] **v1.7.9:** [Team-Datenbank](https://docs.google.com/spreadsheets/d/150-h_CCq6itCwKTirLPef3rG4mUsAfQbgEjrVasF3ZU/edit#gid=0), Tab „Datenbank“. Neue Zuordnungen sofort aktiv, manuell korrigierbar oder per Haken sperrbar. Nur gelernte Code-Begriff-Paare automatisch senden, keine vollständigen Berichte oder Kommentare. Abgleich beim Start, bei „Neu einlesen“, bei neuen Begriffen oder per ⚡. Lokale Kopie und ausstehende Uploads behalten.
- [x] **Live-Abgleich v1.7.9:** Bericht zeigt sieben Team-Begriffe, darunter frühere Zuordnungen, und 82 lokal beobachtete Codes. Fünfminütige Sperre und fehlender Abgleich bei geschlossenem HUD festgestellt.
- [x] **v1.7.10:** Bei jeder Fahrzeugöffnung unabhängig vom HUD abgleichen. Gesamten technischen Katalog und gelernte Begriffe aus dem Browser übernehmen, offene Katalogzeilen später ergänzen. Audi: B19, E4, E2, Kühlmittel auffüllen und HU-Mangel zugeordnet.
- [ ] **Live-Abgleich v1.7.10:** Bestehende Web-App und Userscript aktualisieren. Im bisherigen Browserprofil zwei Fahrzeuge direkt nacheinander ohne Klick auf „Team abgleichen“ öffnen. Mindestens 82 Codes im Sheet, keine doppelten Zeilen, Audi mit 4,70 L und ohne offene Zuordnung prüfen.
- [ ] Im zweiten Profil Korrektur in Spalte C und Deaktivierung in D testen. Manuelle Regel: A `Anweisung`, B standardisierter Text für „Andere“ ohne Bauteil, C gültiges B-/E-Zielfeld, D aktiv. Keine persönlichen Auftragsdaten eintragen.
- [x] **v1.7.11:** Nur passende Werkstattfelder und vorhandene Karosserieaktionen automatisch setzen. Sonstige beauftragte Arbeiten bereinigt nach D24:D29 übernehmen, keine Bestelldaten oder Rohcodes. Bei sechs vollen Zeilen weitere Arbeiten melden.
- [ ] **Live-Abgleich v1.7.11:** Im HUD feste Felder, Karosserie und Freitexte mit dem Werkstattblatt vergleichen. „Getriebeöl prüfen“ als Freitext, „Getriebeöl ersetzen“ als B22 prüfen.
- [x] **v1.7.12:** Beauftragte Diagnose „Fehlerspeicher prüfen u. Beheben“ auch mit OBD-Berichtsverweis als E16 statt Freitext übernehmen. Reine Berichtsverweise weiterhin ignorieren.
- [x] **v1.7.13:** KFZ-Dellentechnik Reinhold Fichtel automatisch öffnen und nur beauftragte Dellen übernehmen. Heckklappe (1:34) und Tür hinten links (2:32) jeweils einmal mit Aktion 3 lokal geprüft.
- [x] **v1.7.14:** Puma: E2 bei Batteriereparatur ohne Leistung und ohne Kommentar. Federn trotz ABE-Nachtrag und Fehlerspeicher mit Neubewertung vollständig als Freitext übernehmen. „HU Bericht“ mit Status „Nicht Bestanden“ erkennen.
- [x] **Live-Abgleich v1.7.14 (HUD):** Puma im HUD vollständig mit 9 Positionen, E2/E7/E8, 4 Mechanikfreitexten, 2 Türen und Nachuntersuchung bis 16.01.2027 erkannt. Auftragserstellung scheiterte am 0-ms-Timeout in `callBackend`.
- [x] **v1.7.15:** 0-ms-Timeout in `callBackend` behoben (120 s für Auftrag, 30 s für Meta/Reset, 90 s Standard). Drive- und Übertragsfehler explizit als Fehler im HUD melden.
- [x] **Live-Abgleich v1.7.15:** Web-App über `kva.hemau@auto1.com` bereitgestellt und 5 Live-Fahrzeuge erfolgreich durchgelaufen.
- [ ] Abweichung zur PDF-Vorlage klären: HU-Frist laut Carol 07.01.2027 statt 08.12.2027.
- [ ] Für v1.9.0: Beim Kuga stehen für die Hinterachse R18 im Bestellkommentar und R17 im Hauptradsatz. Abweichungen zur Prüfung anzeigen, nicht eigenständig ändern.

**Abnahme:** Beim gezeigten Carol-Beispiel bleiben beide Vorderreifen erhalten. Diagnose mit `B133E:15`/`B133D:15`, HU und Nachuntersuchung erzeugen keine Mechanikzeile. Ein Fahrzeugwechsel übernimmt weder Ölmenge noch Positionen des Vorgängers.

## v1.8.0 Persönliches Sheet und HUD

Stand: [KVA-Backend v1.8.0](KVA_Server.js) und [Carol-HUD v1.8.0](carol-kva-auftrag.user.js) live bestätigt, 77/77 lokale Tests bestanden (`KVA_HUD.html` wird nicht genutzt – Arbeit läuft ausschließlich über das Tampermonkey-HUD in Carol).

- [x] Beim ersten Öffnen im Zahnrad-Menü Bestellername und persönliches Werkstattauftrag-Sheet abfragen. Web-App-URL separat behalten. Einstellungen je Browserprofil speichern und änderbar machen.
- [x] Sheet-Link, Zugriff und Tabs `Input` / `Reparaturauftrag` prüfen. Aktiven Namen und Ziel anzeigen. Bei Fehler stoppen, niemals auf die bisherige Standarddatei ausweichen.
- [x] Persönliche Sheet-ID für Metadaten, Cache, Lesen, Schreiben, Reset, PDF und Übertrag verwenden. Nachtrag und Reifen Seng bleiben zentral.
- [x] Bestehende Optionen für PDF-Upload, Carol-Status und Übertrag beibehalten. Zwei neue, standardmäßig ausgeschaltete Optionen: „Reifen bei Reifen Seng eintragen“ und „N4Parts-Warenkorb automatisch bestellen“.
- [x] Bei gewählter Bestellung Nachtrag einschließen. Vor dem Start Stock-ID, Besteller, Ziel, Bestelloptionen und erkannte Positionen anzeigen.
- [x] Fortschrittsbalken aus den gewählten Schritten berechnen. Pro Schritt Uhrzeit, Status, Ergebnis und Fehler protokollieren. Log kopierbar machen und Auftragsstand bei Reload erhalten.
- [x] Drive-Speicherung, Carol-Upload und Nachtrag getrennt auswerten. Kein Gesamterfolg bei fehlgeschlagenem Teilschritt.
- [x] Ergänzungen vor Live-Test: `Diagnose: Fehlerspeicher auslesen` → `E16`, `Getriebe Ölverlust` → `E14`.
- [x] **Live-Abgleich v1.8.0:** Persönliche Sheet-ID, Prüfung und Ablauf im Carol-HUD live bestätigt.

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
