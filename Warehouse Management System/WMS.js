const TRACKING_SHEET_URL = "https://docs.google.com/spreadsheets/d/1PuCLw8UmDjB_pBo_jCZ9rmSD3GJQESHzPoBVu_--MRo/edit?gid=1453769469#gid=1453769469";
const REIFEN_SHEET_ID = "1NTWkl4r40VUb8hM3Zk5BYWofdxn0FgtZh4DJpOufSd8";
const REIFEN_KONTROLLE_SHEET_ID = "1dlmZuWfJ3xiJ-LCtNYioVdTTtDN1nrR78p63mDwW18M";
const REIFEN_KONTROLLE_TAB = "Reifen Kontrolle";
const REIFEN_EAN_CACHE_SHEET_ID = "1dlmZuWfJ3xiJ-LCtNYioVdTTtDN1nrR78p63mDwW18M";
const REIFEN_EAN_CACHE_TAB = "EAN Cache";
const REIFEN_EAN_CACHE_KEY = "wms_reifen_ean_map_v1";
const REIFEN_EAN_CACHE_TTL_SEC = 21600;
const REIFEN_DE_SEARCH_URL = "https://www.reifen.de/reifen/pkw?freeTextSearch=true&text=";
const REIFEN_DE_BLOCKED_KEY = "wms_reifen_de_blocked_v1";
const REIFEN_DE_BLOCKED_TTL_SEC = 3600;
const NACHBESTELL_SHEET_ID = "1VGCAHUbOPgsInQICA1GnrtKg1EPK1d1zWB-GkLi6iVE";
const NACHBESTELL_TAB = "Nachbestellung";
const NACHBESTELL_GID = 130741593;
const AUFTRAG_SHEET_ID = "1nE6SErc1-jmZYd_Ydviw28Pa5qdJmwNepXCiVbsdsVo";
const AUFTRAG_TAB = "BLANCO Reparaturauftrag";
const AUFTRAG_EMAIL = "francesco.berger@auto1.com";
const HEMAU_SHEET_ID = "13Oh7gDT8NAul2s0cwQUeaGwMcS3B2MYu0QOdFNMhXzM";
const HEMAU_REFURB_TAB = "Refurbisment List";
const HEMAU_REFURB_STOCK_COL = 2;
const HEMAU_REFURB_MARKE_COL = 13;
const TAGESLISTE_SHEET_ID = "1PuCLw8UmDjB_pBo_jCZ9rmSD3GJQESHzPoBVu_--MRo";
const TAGESLISTE_TAB = "Tagesliste";
const VASOLD_WSS_TAB = "Vasold WSS";
const NACHBESTELL_STATUS_COL = 11;
const NACHBESTELL_REGAL_COL = 13;
const NACHBESTELL_ENTRYID_COL = 15;
const NACHBESTELL_KOMMENTAR_COL = 16;
const INPUT_EXIT_TAB = "Input Exit";
const INPUT_EXIT_STATUS_COL = 11;
const INPUT_EXIT_STATUS_DATE_COL = 12;
const WMS_WEB_APP_URL = "https://script.google.com/a/macros/auto1.com/s/AKfycbxbmvMrEGkyxD2yc1AyvbB1PdC6NA6nn4gZet5ZKlp1kbvMiPAi-ZbMlOzBUl1-jjI4/exec";
const WSS_CHAT_WEBHOOK_URL = "https://chat.googleapis.com/v1/spaces/AAQAClYphY0/messages?key=AIzaSyDdI0hCZtE6vySjMm-WEfRq3CPzqKqqsHI&token=EWcUXzhFOjX-bdHAbN6tFOWO08r-utt9cS1aqoqjcQc";
const WMS_CHANGELOG_HISTORY = [
  {
    version: "2.2.38",
    date: "11.12.2026",
    notes:
      "• Was geht sie das an? \n\n"
  },
  {
    version: "2.2.37",
    date: "11.12.2026",
    notes:
      "• HUD Block einführung, google + Carol brauchen etwas länger in letzter zeit zum Speichern, daher wird bei jedem Speichern egal ob regal oder Carol das HUD gesperrt mit feedback, frei sobald fertig bzw. manuelles auslösen nochmal wenn was schief geht.\n\n"
  },
  {
    version: "2.2.36",
    date: "11.12.2026",
    notes:
      "• GettyGo Bestellungen & Lieferscheine (auch auf N4P-Packzetteln) werden jetzt im Packzettel-Fenster und in „Teile aus Packzettel“ mit GETTYGO-Badge & Auswahl-Button angezeigt.\n\n"
  },
  {
    version: "2.2.35",
    date: "04.12.2026",
    notes:
      "• Neue Google-Sync-Statusanzeige direkt in der Topbar (Grün = Online, Gelb = Langsam, Rot = Störung → Manuell arbeiten): (nur auf aktiven Tabs, Klick prüft sofort neu).\n\n" +
      "• Auftrag beenden & Carol starten speichert jetzt direkt in einem einzigen Server-Aufruf (Kommentar + Grün + Herausgegeben + Tagesliste + Verifizierung) — keine halb fertigen Aufträge mehr bzw. Timeouts wenn man einen neue  StockID Öffnet.\n\n"
  },
  {
    version: "2.2.34",
    date: "03.12.2026",
    notes:
      "• Neue Alfah-Sperrsheet „offene Bestellungen Alfah“ direkt im WMS angebunden & gecached: Beim Öffnen einer betroffenen Stock-ID erscheint sofort ein großes, idiotensicheres Warn-Fenster im HUD mit allen Infos\n\n" +
      "• DYMO-Etikettendruck Fix „Auftrag beenden & Carol starten“"
  },
  {
    version: "2.2.33",
    date: "02.12.2026",
    notes:
      "• Auftrag-Sperre (Kollege noch in Stock-ID nach Feierabend): Im Sperr-Fenster gibt es jetzt den Button „Kollegen rauswerfen & übernehmen“. Damit kann ein blockierter Auftrag sofort übernommen werden, wenn jemand mit der StockID Feierabend macht — beim anderem PC wird die Stock-ID automatisch geschlossen."
  },
  {
    version: "2.2.32",
    date: "01.12.2026",
    notes:
      "• Fix für „Speichern beschäftigt – bitte kurz erneut versuchen“: — verschiedene Aufträge blockieren sich nicht mehr gegenseitig.\n\n" +
      "• Carol-Retry repariert (Hoffentlich): Klick auf „Jetzt erneut speichern“ bei „Carol Speichern fehlgeschlagen“ speichert nicht nur den Kommentar, sondern setzt den Auftrag jetzt auch direkt auf Tagesliste / Herausgegeben / Grün (und druckt DYMO), sobald der Carol-Check durch ist. Bei kurzem Google server fehler wird außerdem 1× automatisch im Hintergrund wiederholt. Sollte auch ausreichen denke ich.\n\n" +
      "• Fix in „Kommentar + Regal speichern“"
  },
  {
    version: "2.2.31",
    date: "01.12.2026",
    notes:
      "• Auftrag beenden & Carol starten prüft jetzt ZUERST unter Spare Parts in Carol, ob noch ein Dropdown auf „Not ordered“ steht. Falls Teile noch nicht bestellt sind, wird gestoppt (kein Delivered, kein Druck, NICHT auf Tagesliste) und im WMS erscheint eine deutliche Warnung mit allen betroffenen Teilen, damit die Kiste direkt ins Lager eingelagert wird."
  },
  {
    version: "2.2.30",
    date: "27.11.2026",
    notes:
      "• Nachbestellung WIP Fix"
  },
  {
    version: "2.2.29",
    date: "13.11.2026",
    notes:
      "• Nachbestellungs-Auftrag holt Marke & Model aus der Refurbishment-Liste, Spalte M. Daily Planning ist leer, deshalb stand die Marke nicht mehr auf dem Auftrag.\n\n"
 },
 {
  version: "2.2.28",
  date: "12.11.2026",
  notes:
    "• Nachbestellung Cache läuft jetzt mit dem Main HUD Cache mit, gleicher 75 Sekunden Takt. Wenn oben der Cache neu lädt, zieht die Nachbestellung gleich mit, sonst ist die Liste wieder alt.\n\n" +
    "• Teilweise angeliefert geht nicht mehr einfach so. Erst reinschreiben welche Teile schon da sind, auf Kommentar speichern, dann erst den Status setzen. Ohne gespeicherten Kommentar kommt ne Warnung und der Status springt zurück.\n\n" +
    "• Nachbestellung hat oben nen Schalter „Zeige Komplett angelieferte ebenfalls“. An = die stehen in der Liste, kann man anklicken und die Suche findet sie. Aus = nur die offenen, wie vorher.\n\n" +
    "• Letzte Stock Regal Platz in der Sidebar ist weg. Steht oben rechts im Badge, größer und grün, da liest man's direkt ab.\n\n" +
    "• Einstellungen ist ein eigener Menüpunkt. Theme, Sprache, Changelog, Shortcuts und Update-Check sind da drin, die Sidebar bleibt zum Arbeiten. Nur halt eben sortierter.\n\n" +
    "• Extras: Auto DYMO bei Stock-ID öffnen, Alt+D an und aus. An = sobald der Auftrag im HUD da ist, druckt er die Stückzahl aus dem DYMO Feld. Auftrag beenden druckt dann nicht nochmal. Aus = beenden druckt wie bisher.\n\n" +
    "• Oben in der Leiste gibts jetzt das Auto DYMO Badge ebenfall. Grün + AN = druckt beim Öffnen, grau + AUS = aus. Draufklicken oder Alt+D schaltet um, blinkt kurz und kommt ne kurze Meldung, damit man sieht was jetzt Sache ist.\n\n" +
    "• Nachbestellungen, Reifen Annahme, Reifen Ausgabe, Packzettel & Belege und WSS Einbuchen sehen jetzt aus wie die Übersicht. Gleiche Kopfzeile, gleiche Badges, Refresh oben rechts, Suchfeld mit Lupe und die Tabellen im gleichen Kasten-Look.\n\n" +
    "• Main HUD hat jetzt auch den Übersicht-Look. Karten mit der gleichen Kopfzeile oben, Panels und Felder im gleichen Kasten-Style, Reifen/WSS/Regal Badges wie die Übersicht Badges. Oben rechts sind Handy, Auto DYMO, Letzter Regalplatz und Cache jetzt alle gleich hoch und im gleichen Kachel-Style.\n\n" +
    "• Reifen da über die Reifen Annahme steht jetzt im Verlauf. Mit Email vom Bearbeiter, Größe, Stückzahl und dem Regal wo die Kiste steht. So sieht man immer wer die Reifen eingetragen hat.\n\n" +
    "• Regal scannen oder tippen geht jetzt auch ohne Punkt. 22 = 2.2, 48 = 4.8 usw. Geht im HUD und im Handy Regal Scan.\n\n" +
    "• Nachbestellung Schalter „Komplett angelieferte“: Fenster muss nicht mehr zu und wieder auf. Beim Umschalten kommt direkt Laden in der Liste und im Badge, dann baut sich die Liste neu auf + kurze Meldung."
},
  {
    version: "2.2.27",
    date: "23.10.2026",
    notes:
      "• Nach Auftrag beenden steht im Badge oben rechts der letzte Regalplatz, z.B. Regal 3.4.\n\n" +
      "• Packzettel-Teile werden in Carol über die Spare-Part-Kommentare (ETN) erkannt."
  },
  {
    version: "2.2.26",
    date: "23.10.2026",
    notes:
      "• Bei geladener Stock-ID gibt es oben „Carol öffnen“ und springt direkt in den Carol-Auftrag\n\n" +
      "• Teile aus Packzettel: nur die angehakten Positionen werden in Carol auf Delivered gesetzt, und erst wenn Kommentar + Regal speichern durch ist (WIP - Test phase)\n\n" +
      "• Auftrag beenden & Carol starten setzt weiterhin alle Spare Parts auf Delivered, damit die Box vollständig rausgeht"
  },
  {
    version: "2.2.25",
    date: "22.10.2026",
    notes:
      "• Kommentar Anlieferung: nach jedem // kommt eine neue Zeile. Im WMS und im Sheet steht jedes Teil untereinander, nicht mehr als eine lange Zeile."
  },
  {
    version: "2.2.24",
    date: "21.10.2026",
    notes:
      "• Teile aus Packzettel trennt ATE-, Bosch- und Mann-Filter-Nummern als eigene Position. NAPA Germany bleibt der Hersteller, die ALFAH-Zeile steht in Hersteller, Artnr., Name und Menge."
  },
  {
    version: "2.2.23",
    date: "21.10.2026",
    notes:
      "• Teile aus Packzettel trennt jede Position. Ein Hersteller wie Schaeffler bleibt eine eigene Zeile und hängt nicht mehr am Artikelnamen davor."
  },
  {
    version: "2.2.22",
    date: "19.10.2026",
    notes:
      "• Nach Auftrag beenden kommt kein Regal-Popup mehr. Oben gibt es „Letzte Stock Regal Platz anzeigen“ — der letzte Platz bleibt gespeichert und ist nur noch auf Klick sichtbar\n\n" +
      "• Reifen als da buchen fragt nicht mehr „Auftrag checken ob er fertig ist?“. Sobald „Reifen da //“ im Sheet steht, öffnet der Auftrag sofort aus dem lokalen Cache, ohne auf den Cache-Reload zu warten"
  },
  {
    version: "2.2.21",
    date: "16.10.2026",
    notes:
      "• Werksstattmappe button in Chat nachricht entfernt\n\n" +
      "• Einige andere verbesserungen vorgenommen um fehler zu minimieren die ich noch gefunden habe"
  },
  {
    version: "2.2.20",
    date: "14.10.2026",
    notes:
      "• EXIT anlieferungen Landen jetzt in EXIT Chat nicht mehr in INFO Lager"
  },
  {
    version: "2.2.19",
    date: "07.10.2026",
    notes:
      "• Teile aus Packzettel hat jetzt oben automatisch Auswahl-Buttons für jeden Lieferanten der im Auftrag vorkommt (KNOLL, STA, WM, ALFAH, AAG usw.)\n\n" +
      "• Ein Klick z.B. auf „AAG auswählen“ hakt alle AAG-Positionen auf einmal an. Alle / Keine bleibt wie bisher."
  },
  {
    version: "2.2.18",
    date: "02.10.2026",
    notes:
      "• Belege mit Artikel-Daten von AAG (KNOLL) zählen jetzt auch, wenn sie nicht von n4.parts kommen\n\n" +
      "• NEU: AAG Auftragsbestätigung (allianceautomotive.de) wird jetzt auch gelesen — Teile aus Packzettel zeigt Marke, Artnr., Bezeichnung und Menge mit AAG Badge. Batteriepfand (UWB) wird weggelassen da diese nicht in der BOX sein wird."
  },
  {
    version: "2.2.17",
    date: "01.10.2026",
    notes:
      "• Übersicht „Drucken + ET“ geht nicht mehr über die Bridge. Die hat nach ein paar Seiten abgebrochen, weil das PDF bei euch nicht fertig wurde\n\n" +
      "• Es öffnet jetzt die Vorschau. Dort auf Drucken, dann kommt der Windows-Dialog — Drucker und Seiten könnt ihr selbst einstellen und alles rauslassen, sollte also jetzt funktionieren."
  },
  {
    version: "2.2.16",
    date: "30.09.2026",
    notes:
      "• Kommentar + Regal speichern geht nicht mehr durch ohne Regalplatz (z.B. Regal 3.4). Fenster blockt und erinnert, Button öffnet Regal scannen und speichert danach\n\n" +
      "• Neu: Alt+X speichert Kommentar und Regal, steht auch in der Shortcut-Liste\n\n" +
      "• Hab Persönlich keinen bock mehr jedesmal nach einer Kiste zu suchen, viel zu viel verschwendete Zeit die man sinnvoller investieren könnte."
  },
  {
    version: "2.2.15",
    date: "29.09.2026",
    notes:
      "• Stock-ID laden: wenn eine Nachbestellung da ist, kommt die zuerst — Teile aus Packzettel erst danach, und nur wenn ihr beim Refurbishment bleibt\n\n" +
      "• Geht ihr auf Nachbestellung, bleibt die Teileauswahl zu. Ohne Nachbestellung poppt die Teileauswahl wie bisher\n\n" +
      "• Teile aus Packzettel sind jetzt gecacht. Das Fenster öffnet beim Laden einer Stock-ID sofort, ohne Wartezeit\n\n" +
      "• Der Cache lädt beim Start, alle 75 Sekunden im Hintergrund und wenn der Tab wieder aktiv wird. Ist eine Stock-ID noch nicht im Cache, fragt er wie bisher einzeln nach"

  },
  {
    version: "2.2.14",
    date: "24.09.2026",
    notes:
      "• Teile aus Packzettel Fenster ist jetzt größer und zeigt jetzt auch -> Hersteller, Hersteller-Artnr., Artikelname und Menge\n\n" +
      "• Alfah habe ich in einer Zeile gelassen ist übersichtlicher.\n\n" +
      "• N4P-Beleg hängt nur an der Referenznummer im Belegtext, nicht an Kennzeichen oder der Stock-ID-Spalte\n\n" +
      "• Fenster ist verschiebbar und in der Größe änderbar. Badges, Häkchen, Alle/Keine und die Zählung sind größer und farbig allgemein alles an den infos angepasst."
  },
  {
    version: "2.2.13",
    date: "23.09.2026",
    notes:
      "• Ich stelle vor, den Jörg Panik knopf.\n\n" +
      "• Fehler-Badge hat „Jetzt erneut speichern“ mit Ladesymbol statt jede stock nochmal manuel auf zu machen. Grüne Badges verschwinden nach 2 Minuten, Fehler und Jörg-Panik bleiben bis zum manuellen Schließen\n\n" +
      "• Nach jedem Speichern sitzt im grünen Badge ein oranger Button „Jörg Panik“. Zweiter Klick setzt Kommentar und farbe + Status und Regal zurück ohne es nochmal manuel in refurbishment machen zu müssen\n\n"
  },
  {
    version: "2.2.12",
    date: "22.09.2026",
    notes:
      "• Teile aus Packzettel zeigt nur noch die Teile von der Stock-ID die gerade offen ist — kein fremder Auftrag mehr dazwischen (z.B. JR97017 / VT61454 hatten Teile von TJ51010 drin)\n\n" +
      "• Stückzahl oben (KNOLL / WM / STA) zählt damit auch nur diesen Auftrag, Abgleich mitm Beleg stimmt wieder"
  },
  {
    version: "2.2.11",
    date: "18.09.2026",
    notes:
      "• Artikelnamen sollten jetzt einigermaßen richtig erkannt werden, STA - WM und KNOLL\n\n" +
      "• Oben in der Teileauswahl steht jetzt die Stückzahl pro Lieferant (z.B. 3 Pos = KNOLL, 4 Pos = WM) — einfach mitm Beleg abgleichen, nicht mehr selber zählen spart bissl zeit\n\n" +
      "• Bescheid geben wenn was ist am besten mit screenshot Danke."
  },
  {
    version: "2.2.10",
    date: "17.09.2026",
    notes:
      "• NEU N4P Packzettel: Stock-ID laden und es poppt die Teileauswahl auf — nur bestellte Artikelname, kein Schrott drumrum\n\n" +
      "• Was ihr ankreuzt geht in den Kommentar Anlieferung, Lieferant hängt automatisch dran: KNOLL, WM (Wessels Müller), STA (Stahlgruber)\n\n" +
      "• Füllt nur den Kommentar vor, speichern tut ihr selbst unten über Kommentar + Regal speichern wie immer\n\n" +
      "• Falls ihr was vergessen habt: unter dem Beleg-Button nochmal „Teile aus Packzettel“ aufmachen und nachziehen\n\n" +
      "• Spart massig Zeit weil man das nicht mehr manuel eintippen muss und im Kommentar dann wirklich nur das steht was in der Kiste ist\n\n" +
      "• Seite 2 vom Packzettel (Datum / Unterschrift / Name) kommt nicht mehr in die Teileliste rum\n\n" +
      "• Viel Spass damit, hoffe es klappt alles. Falls nicht einfach Bescheid geben — ist der erste Anlauf. Bis später."
  },
  {
    version: "2.2.9",
    date: "28.08.2026",
    notes:
      "• Reifensuche nach Größe (Paketdienst): EAN-Barcode vom Reifen scannen reicht jetzt — Größe + Last/GW Index werden automatisch geholt und die Suche läuft direkt los\n" +
      "• Neue EAN wird einmal nachgeschlagen und im Sheet „Reifen Kontrolle“ → Tab „EAN Cache“ gemerkt, danach geht es sofort auch ohne Internet\n" +
      "• reifen.de sperrt Google-Server aus, deshalb läuft die Abfrage über die Print-Bridge (v1.4, was ich bei euch bereits aktualisiert habe)\n" +
      "• EAN nirgends gefunden: Größe einmal manuel eintippen, wird gemerkt — beim nächsten Scan läuft es automatisch\n" +
      "• EAN Sammel-Liste: alle gescannten EANs landen in einer Liste mit „X bestellt / Y gescannt“ — kein Zettel und keine fotos mehr nötig. Position antippen zeigt die passenden Stock-IDs\n" +
      "• EANs am Stück durchscannen: jeder Scan geht sofort in die Liste und wird der Reihe nach nachgeschlagen (Ladekringel pro Position), nichts geht verloren wenn ihr schneller scannt als geladen wird\n" +
      "• Nicht gefundene EANs blockieren nicht mehr — sie bleiben orange in der Liste, Größe könnt ihr danach in Ruhe nachtragen\n" +
      "• Gebuchte Positionen verschwinden automatisch aus der EAN-Liste, sobald nichts mehr offen ist\n" +
      "• Reifen-Etikett: kein Barcode mehr drauf, dafür Reifenname unter der Größe (nur Text)\n\n" +
      "• Bitte drauf achten das wir die richtigen Reifen nehmen (stückzahl + Datum abgleichen -- älteste IMMER zuerst, außer Auto ist bereits fertiggestellt)"
  },
  {
    version: "2.2.8",
    date: "27.08.2026",
    notes:
      "• UPS + NORA Pakete: Tracking-Nummer aufm Paket scannen geht jetzt, lädt den Auftrag direkt. Stock-ID nicht mehr suchen/abtippen."
  },
  {
    version: "2.2.7",
    date: "24.08.2026",
    notes:
      "• ESC schließt jedes offene WMS-Fenster / Overlay (eines nach dem anderen, oben zuerst, bleibt in Session erhalten)\n" +
      "• Nachbestellung „Teilweise angeliefert“: Jetzt mit Kommentar pro Entry-ID, speichert in Spalte P — jeder sieht später welche Teile schon da sind"
  },
  {
    version: "2.2.6",
    date: "21.08.2026",
    notes:
      "• Fixed: Nachbestellung"
  },
  {
    version: "2.2.5",
    date: "21.08.2026",
    notes:
      "• Was neues ausprobiert, ist noch nicht fertig implementiert. Tdm mal Updaten."
  },
  {
    version: "2.2.4",
    date: "21.08.2026",
    notes:
      "• DYMO sollte wieder gehen, am besten über Refurbishment -> WMS neu öffnen.\n"
  },
  {
    version: "2.2.3",
    date: "20.08.2026",
    notes:
      "• WIP HUD „Regal Scan“ neues untermenü mit eigenem HUD zum umlagern von Lagerboxen easly auch mit dem Handy\n"
  },
  {
    version: "2.2.2",
    date: "11.08.2026",
    notes:
      "• Kleines Update für EXIT Nachbestellungen Info Lager Chat"
  }, 
  {
    version: "2.2.1",
    date: "07.08.2026",
    notes:
      "• Reifen Annahme JA-Buchung (Lieferschein / Scan / Paketdienst) schreibt die Stock-ID jetzt automatisch ins Reifen Kontrolle Sheet — kein manuelles eintippen mehr später im HUD\n" +
      "• Reifen Kontrolle im Sidebar-Menü unter Reifen mit drin, öffnet im neuen Tab wie Lager Kisten Klärung\n"
  },
  {
    version: "2.2.0",
    date: "05.08.2026",
    notes:
      "• Auto Focus in die Suchleiste ohne manuelles klicken auf die suchleiste nach einlagern einer Box (Neuer shortcut -> side Menu -> Shortcut\n" +
      "• WSS Einbuchen fenster, jetzt mit etiketten druck + kein eintrag in Refurbishment kann trotzdem eingebucht werden + Nachricht in WSS eingang Chat\n" +
      "• Cache von WSS einbuchen beschleunigt, keine endlosen ladezeiten, ging mir am sack.\n"
  },
  {
    version: "2.1.9",
    date: "04.08.2026",
    notes:
      "• False Konflikt meldung sollte endlich behoben sein, bescheid geben falls es nochmal passieren sollte am besten mit Screenshot zu mir danke! "
  },
  {
    version: "2.1.8",
    date: "31.07.2026",
    notes:
      "• WSS da / Gummileiste da sendet jetzt automatisch eine Chat-Nachricht (StockID -> WSS da / StockID -> Gummileiste da)\n" +
      "• Gilt für WSS übernehmen, Nachbestellung Vasold und WSS Einbuchen — nur bei tatsächlich neuen Buchungen, keine Duplikate bei erneutem Speichern"
  },
  {
    version: "2.1.7",
    date: "31.07.2026",
    notes:
      "• Neu im Menü unter „Lager Kisten Klärung“: „WSS Einbuchen“ — eigenes Fenster für Vasold, unabhängig vom geladenen Auftrag\n" +
      "• Suche darin per Stock-ID, Artikel-Nummer oder Belegnummer (wie bei Packzettel), findet den Auftrag auch wenn Schäden-Text kein „WSS ers“ enthält\n" +
      "• WSS da / Gummileiste da als Checkboxen wählbar — legt Zeile in Vasold WSS an oder aktualisiert sie wie gehabt\n" +
      "• Kommentar Anlieferung bekommt „WSS da //“ ans Ende angehängt statt vorne rein, ohne Farbe"
  },
  {
    version: "2.1.6",
    date: "31.07.2026",
    notes:
      "• Neu im Menü: „Shortcuts — alle Tastenkombis auf einen Blick, kurz erklärt\n" +
      "• Strg+Y = Auftrag beenden & Carol starten, Strg+R = Reifen Annahme auf\n" +
      "• Reifen Annahme Fenster minimierbar, taucht unten in der Leiste wieder auf (ging vorher nicht)\n" +
      "• Lieferschein sammelt jetzt auch in ner Liste wie Scan — Stück für Stück abarbeiten\n" +
      "• Buttons & Dropdowns glowen beim Hover" +
      "• Menü/Sidebar hängt jetzt immer oben drüber, auch wenn Fenster offen sind\n" +
      "• Fenster verstecken sich nicht mehr hinter Suchleiste & Kopfzeile\n" +
      "• Lagerkisten Klärung Tool im Menü (sidebar) integriert — öffnet in neuem Tab, WMS bleibt offen"
  },
  {
    version: "2.1.5",
    date: "30.07.2026",
    notes:
      "• Design aus Lagerkisten Klärung Tool in WMS integriert Kurwa"
  },
  {
    version: "2.1.4",
    date: "30.07.2026",
    notes:
      "• MADAFAKA"
  },
  {
    version: "2.1.3",
    date: "29.07.2026",
    notes:
      "• Paketdienst-Reifen können wieder über Reifensuche nach Größe (Paketdienst) verbucht werden\n" +
      "• Annahme-Scan blockiert Paketdienst weiterhin korrekt"
  },
  {
    version: "2.1.2",
    date: "28.07.2026",
    notes:
      "• Reifen scan zeigt pro position eine kennung eg. #1, #2 usw.\n" +
      "• Paketdienst wird jetzt bei Reifen Scan annahme ausgeschlossen\n" +
      "• Jede position kann jetzt auch einzeln gelöscht werden im sammel scan"
  },
  {
    version: "2.1.1",
    date: "21.07.2026",
    notes:
      "• Suche bleibt fokussiert nach Carol/Fertig — Suchleiste ready, kein manueller Klick\n" +
      "• Letzte Stock-IDs als Chips unter der Sucheleiste (1-Tap laden)\n" +
      "• NB: Button „Komplett + Carol“ + Prefetch(vorladen) wenn Zeile aufgeht\n" +
      "• Beep bei Save ok / Fehler — Augen können woanders sein\n" +
      "• ESC macht Busy/Regal/Lock-Overlays zu (falls WMS mal wieder hängt)\n" +
      "• 5 Sek Undo bei versehentlich Komplett angeliefert (zur sicherheit)\n" +
      "• Sidebar Changelog: Update infos immer verfügbar"
  },
  {
    version: "2.1.0",
    date: "21.07.2026",
    notes: "• Sidebar: Update manuell prüfen (Slider über Build-Nummer)"
  },
  {
    version: "2.0.9",
    date: "21.07.2026",
    notes: "• Alte wmsboot-Links werden automatisch auf den sauberen /exec Link umgeleitet"
  },
  {
    version: "2.0.8",
    date: "21.07.2026",
    notes: "• Carol-Link aus Hyperlink-Zellen wieder korrekt lesen (Nachbestellung → Carol)"
  },
  {
    version: "2.0.7",
    date: "21.07.2026",
    notes: "• Update öffnet nur noch den sauberen /exec Link (kein wmsboot-Chaos mehr)"
  },
  {
    version: "2.0.6",
    date: "20.07.2026",
    notes:
      "• Update-Hinweis für Kollegen: Popup wenn neue Version da ist\n" +
      "• Changelog auf dem Update-Fenster (nur wenn was drin steht)\n" +
      "• Build-Nummer unten im Menü — weißt immer worauf du stehst"
  }
];
const WMS_APP_VERSION = "2.2.40";
const WMS_APP_CHANGELOG = (function () {
  var want = WMS_APP_VERSION;
  for (var i = 0; i < WMS_CHANGELOG_HISTORY.length; i++) {
    if (String(WMS_CHANGELOG_HISTORY[i].version) === want) return String(WMS_CHANGELOG_HISTORY[i].notes || "");
  }
  return String((WMS_CHANGELOG_HISTORY[0] && WMS_CHANGELOG_HISTORY[0].notes) || "");
})();
const GMAIL_LOOKUP_SHEET_ID = "16QFzXPUkxvpTHwSSAtjRAeKYb5YdrQPhUrBWInygASE";
const GMAIL_LOOKUP_TAB = "Lookup";
const PACKZETTEL_TAB = "Packzettel";
const KOMMENTAR_VERLAUF_SHEET_ID = "11d2YPM4wqLbGMkTCL7-lZJ1GXcHydNiNjOvRmkSxPEM";
const KOMMENTAR_VERLAUF_TAB = "Kommentar Verlauf";
const AAG_LIEFERSCHEINE_SHEET_ID = "1CnV8VDxHAk-xzuOzfS2qjHgVR9zVtQYa90g0L7FHUXA";
const AAG_LIEFERSCHEINE_TAB = "History 2026";
const AAG_LIEFERSCHEINE_TAB_ID = 1753611365;
const ALFAH_OFFEN_SHEET_ID = "1Zf59jQxZpLLk-xpE-LQIk69ll3h5iqfZZu6cA7C8_h8";
const ALFAH_OFFEN_TAB = "Offen";
const INFO_LAGER_EXIT_WEBHOOK_URL = "https://chat.googleapis.com/v1/spaces/AAQAdKbE3vo/messages?key=AIzaSyDdI0hCZtE6vySjMm-WEfRq3CPzqKqqsHI&token=ZH4dELMG9ATRM5Il92TrSsPAx0IKSwtSdR63q6OZo0s";
const EXIT_HUD_WEB_APP_URL = "https://script.google.com/a/macros/auto1.com/s/AKfycbxAz9jQS2cpMcyaDr86zBx7pVaY0hxzdp7rupT_wcfxqU4jgwmvhvv-WtX0D7JcE1JsXA/exec";
const INFO_LAGER_EXIT_HUD_BUTTON = 0;

function isProtectedRefurbRegal_(val) {
  var s = String(val == null ? "" : val).trim().toLowerCase();
  if (!s) return false;
  if (s === "tagesliste" || s.indexOf("tagesliste") !== -1) return true;
  if (s === "lack" || s === "exit") return true;
  return false;
}

function normalizeRegalKeyForCount(val) {
  if (val === "" || val == null) return "";
  if (Object.prototype.toString.call(val) === "[object Date]" || val instanceof Date) {
    var dm = Utilities.formatDate(new Date(val), "Europe/Berlin", "d.M");
    var dp = dm.split(".");
    if (dp.length >= 2) {
      var da = parseInt(dp[0], 10);
      var mo = parseInt(dp[1], 10);
      if (!isNaN(da) && !isNaN(mo) && da >= 1 && da <= 9 && mo >= 1 && mo <= 8) return "Regal " + da + "." + mo;
    }
    return "";
  }
  if (typeof val === "number" && isFinite(val)) {
    var a = Math.floor(val);
    var rest = val - a;
    var b = Math.round(rest * 10 + 1e-6);
    if (a >= 1 && a <= 9 && b >= 1 && b <= 8) return "Regal " + a + "." + b;
    return "";
  }
  var s = String(val || "").trim().replace(/,/g, ".");
  if (!s) return "";
  if (isProtectedRefurbRegal_(s)) return "";
  var m = s.match(/^regal\s+(\d+)\s*\.\s*(\d+)$/i);
  if (m) return "Regal " + parseInt(m[1], 10) + "." + parseInt(m[2], 10);
  m = s.match(/^(\d+)\s*\.\s*(\d+)$/);
  if (m) {
    var a2 = parseInt(m[1], 10);
    var b2 = parseInt(m[2], 10);
    if (a2 >= 1 && a2 <= 9 && b2 >= 1 && b2 <= 8) return "Regal " + a2 + "." + b2;
  }
  return "";
}

function nachbestellungRegalUiFromCell(val) {
  var k = normalizeRegalKeyForCount(val);
  if (k) return k.replace(/^Regal /i, "");
  return String(val || "").trim();
}

function nachbestellungLagerortVerifyMatch(expected, cellValue) {
  var e = String(expected || "").trim();
  if (e === "" && (cellValue === "" || cellValue == null)) return true;
  if (cellValue === "" || cellValue == null) return e === "";
  if (typeof cellValue === "string" && e.toLowerCase() === cellValue.trim().toLowerCase()) return true;
  var lowE = e.toLowerCase();
  if ((lowE === "tagesliste" || lowE.indexOf("tagesliste") !== -1 || lowE === "lack" || lowE === "exit") && String(cellValue || "").trim().toLowerCase() === lowE) return true;
  if (lowE.indexOf("tagesliste") !== -1 && lowE.indexOf("automatik") !== -1) {
    var cvLow = String(cellValue || "").trim().toLowerCase();
    if (cvLow.indexOf("tagesliste") !== -1 && cvLow.indexOf("automatik") !== -1) return true;
  }
  var ne = normalizeRegalKeyForCount(e);
  var nv = normalizeRegalKeyForCount(cellValue);
  if (ne && nv && ne === nv) return true;
  return false;
}

function getColIndexExact(headerRow, exactTerms) {
  if (!headerRow) return -1;
  for (var i = 0; i < headerRow.length; i++) {
    var cellText = String(headerRow[i] || "").toLowerCase().replace(/[^a-z0-9äöüß]/g, "");
    for (var j = 0; j < exactTerms.length; j++) {
      var term = String(exactTerms[j] || "").toLowerCase().replace(/[^a-z0-9äöüß]/g, "");
      if (cellText === term) return i + 1;
    }
  }
  return -1;
}

function findNachbestellungSheetLayout(sheet) {
  var fallback = {
    headerRow: 2,
    dataStartRow: 3,
    statusCol: NACHBESTELL_STATUS_COL,
    lagerortCol: NACHBESTELL_REGAL_COL,
    kommentarCol: NACHBESTELL_KOMMENTAR_COL
  };
  if (!sheet) return fallback;
  var lastRow = Math.max(1, sheet.getLastRow());
  var lastCol = Math.max(1, Math.min(80, sheet.getLastColumn()));
  var headerScan = sheet.getRange(1, 1, Math.min(10, lastRow), lastCol).getValues();
  var h, bestIdx = -1, bestScore = 0;
  for (h = 0; h < headerScan.length; h++) {
    var row = headerScan[h];
    var stockCol = getColIndex(row, ["stockid", "stock"]);
    if (stockCol === -1) continue;
    var score = 1;
    var lagerortCol = getColIndex(row, ["lagerort", "regal"]);
    if (lagerortCol !== -1) score += 3;
    var statusCol = getColIndexExact(row, ["status"]);
    if (statusCol !== -1) score += 3;
    if (getColIndex(row, ["datum", "date"]) !== -1) score += 1;
    if (score > bestScore) {
      bestScore = score;
      bestIdx = h;
    }
  }
  if (bestIdx === -1) return fallback;
  var hdr = headerScan[bestIdx];
  var loCol = getColIndex(hdr, ["lagerort", "regal"]);
  var stCol = getColIndexExact(hdr, ["status"]);
  var kommCol = getColIndex(hdr, ["kommentar"]);
  return {
    headerRow: bestIdx + 1,
    dataStartRow: bestIdx + 2,
    statusCol: stCol !== -1 ? stCol : NACHBESTELL_STATUS_COL,
    lagerortCol: loCol !== -1 ? loCol : NACHBESTELL_REGAL_COL,
    kommentarCol: kommCol !== -1 ? kommCol : NACHBESTELL_KOMMENTAR_COL
  };
}

function findNachbestellungLagerortColumn(sheet) {
  return findNachbestellungSheetLayout(sheet).lagerortCol;
}

function findNachbestellungKommentarCol(sheet, layout) {
  if (layout && layout.kommentarCol > 0) return layout.kommentarCol;
  if (!sheet) return NACHBESTELL_KOMMENTAR_COL;
  var nbLayout = layout || findNachbestellungSheetLayout(sheet);
  return nbLayout.kommentarCol > 0 ? nbLayout.kommentarCol : NACHBESTELL_KOMMENTAR_COL;
}

function nachbestellungLagerortFallbackList() {
  var o = ["Tagesliste"];
  for (var i = 1; i <= 9; i++) {
    for (var j = 1; j <= 8; j++) {
      o.push("Regal " + i + "." + j);
    }
  }
  o.push("LACK");
  o.push("Exit");
  return o;
}

function extractDataValidationList(dv) {
  if (!dv) return null;
  if (dv.getCriteriaType() !== SpreadsheetApp.DataValidationCriteria.VALUE_IN_LIST) return null;
  var cv = dv.getCriteriaValues();
  if (!cv || cv.length === 0) return null;
  var first = cv[0];
  var out = [];
  if (Object.prototype.toString.call(first) === "[object Array]") {
    for (var i = 0; i < first.length; i++) {
      var cellVal = first[i];
      if (cellVal !== "" && cellVal != null) out.push(String(cellVal));
    }
  } else if (first !== "" && first != null) {
    out.push(String(first));
  }
  return out.length ? out : null;
}

function getNachbestellungLagerortAllowedList(sheet, col) {
  var lastRow = Math.max(2, sheet.getLastRow());
  var samples = [2, 3, 4, 5, 10, 15, 20, 50, 100, 500, 1000, 2000, 3000, 4000, 5000];
  for (var s = 0; s < samples.length; s++) {
    var rr = samples[s];
    if (rr > lastRow) continue;
    var list = extractDataValidationList(sheet.getRange(rr, col).getDataValidation());
    if (list && list.length) return list;
  }
  return nachbestellungLagerortFallbackList();
}

function nachbestellungStatusFallbackList() {
  return [
    "bestellt",
    "nicht bestellt",
    "teilweise angeliefert",
    "komplett angeliefert",
    "Lieferrückstand",
    "B2A1",
    "Fertiggestellt",
    "Konsi-Lager"
  ];
}

function getNachbestellungStatusAllowedList(sheet, col) {
  var lastRow = Math.max(2, sheet.getLastRow());
  var samples = [2, 3, 4, 5, 10, 15, 20, 50, 100, 500, 1000, 2000, 3000, 4000, 5000];
  for (var s = 0; s < samples.length; s++) {
    var rr = samples[s];
    if (rr > lastRow) continue;
    var list = extractDataValidationList(sheet.getRange(rr, col).getDataValidation());
    if (list && list.length) return list;
  }
  return nachbestellungStatusFallbackList();
}

function nachbestellungStatusToSheetValue(raw, allowedList) {
  raw = String(raw || "").trim();
  if (!raw) return "";
  var i;
  for (i = 0; i < allowedList.length; i++) {
    var opt = String(allowedList[i] != null ? allowedList[i] : "").trim();
    if (raw.toLowerCase() === opt.toLowerCase()) return String(allowedList[i]);
  }
  return null;
}

function nachbestellungIsClosedStatus(statusVal) {
  var s = String(statusVal || "").trim().toLowerCase();
  if (!s) return false;
  if (s === "angeliefert" || s === "fahrzeug rr") return true;
  if (s.indexOf("angeliefert/bereit") !== -1) return true;
  if (s.indexOf("komplett angeliefert") !== -1) return true;
  if (s === "fertiggestellt") return true;
  if (s === "konsi-lager" || s === "konsilager") return true;
  return false;
}

function nachbestellungTageslisteAutomatikSheetValue(allowedList) {
  var candidates = ["Tagesliste automatik", "Tagesliste Automatik", "Tagesliste"];
  var c;
  for (c = 0; c < candidates.length; c++) {
    var v = nachbestellungLagerortToSheetValue(candidates[c], allowedList);
    if (v !== null) return v;
  }
  for (c = 0; c < allowedList.length; c++) {
    var opt = String(allowedList[c] || "").trim().toLowerCase();
    if (opt.indexOf("tagesliste") !== -1 && opt.indexOf("automatik") !== -1) return String(allowedList[c]);
  }
  for (c = 0; c < allowedList.length; c++) {
    var opt2 = String(allowedList[c] || "").trim().toLowerCase();
    if (opt2 === "tagesliste" || opt2.indexOf("tagesliste") === 0) return String(allowedList[c]);
  }
  return null;
}

function nachbestellungLagerortToSheetValue(raw, allowedList) {
  raw = String(raw || "").trim();
  if (!raw) return "";
  var i;
  for (i = 0; i < allowedList.length; i++) {
    var opt = String(allowedList[i] != null ? allowedList[i] : "").trim();
    if (raw.toLowerCase() === opt.toLowerCase()) return String(allowedList[i]);
  }
  var rawNorm = normalizeRegalKeyForCount(raw);
  for (i = 0; i < allowedList.length; i++) {
    var opt2 = String(allowedList[i] != null ? allowedList[i] : "").trim();
    var optNorm = normalizeRegalKeyForCount(opt2);
    if (rawNorm && optNorm && rawNorm === optNorm) return String(allowedList[i]);
  }
  return null;
}

function normalizeStockId(value) {
    return String(value || "").replace(/\s+/g, "").toUpperCase();
  }

function linkUrlFromRichText_(rich) {
  if (!rich) return "";
  try {
    var direct = rich.getLinkUrl();
    if (direct) return String(direct).trim();
  } catch (e0) {}
  try {
    var runs = rich.getRuns();
    for (var i = 0; i < runs.length; i++) {
      var u = runs[i].getLinkUrl();
      if (u) return String(u).trim();
    }
  } catch (e1) {}
  return "";
}

function carolUrlFromSheetParts_(rich, formula, value) {
  var fromRich = linkUrlFromRichText_(rich);
  if (fromRich) return fromRich;
  var f = String(formula || "");
  var m = f.match(/HYPERLINK\s*\(\s*"([^"]+)"/i) || f.match(/HYPERLINK\s*\(\s*'([^']+)'/i);
  if (m && m[1]) return String(m[1]).trim();
  return String(value || "").trim();
}

function getSheetCarolUrl_(sheet, row) {
  if (!sheet || !(row > 0)) return "";
  var cell = sheet.getRange(row, 3);
  return carolUrlFromSheetParts_(cell.getRichTextValue(), cell.getFormula(), cell.getValue());
}

function cellMatchesStockId(cellVal, stockId) {
    var cv = normalizeStockId(cellVal);
    var sid = normalizeStockId(stockId);
    return sid !== "" && cv === sid;
  }

function getColIndex(headerRow, searchTerms) {
    if (!headerRow) return -1;
    for (var i = 0; i < headerRow.length; i++) {
      var cellText = String(headerRow[i] || "").toLowerCase().replace(/[^a-z0-9äöüß]/g, '');
      for (var j = 0; j < searchTerms.length; j++) {
        var term = String(searchTerms[j] || "").toLowerCase().replace(/[^a-z0-9äöüß]/g, '');
        if (cellText === term || cellText.indexOf(term) !== -1) return i + 1;
      }
    }
    return -1;
  }

function findHeaderRow(data, searchTerms) {
    for (var i = 0; i < Math.min(30, data.length); i++) {
      if (getColIndex(data[i], searchTerms) !== -1) return i;
    }
    return -1;
  }

function findRowFast(sheet, searchTermsHeader, stockId) {
    stockId = normalizeStockId(stockId);
    var lastRow = Math.max(1, sheet.getLastRow());
    var lastCol = Math.max(1, Math.min(80, sheet.getLastColumn()));
    var headerData = sheet.getRange(1, 1, Math.min(30, lastRow), lastCol).getValues();
    var headerIdx = findHeaderRow(headerData, searchTermsHeader);
    if (headerIdx === -1) return { row: -1, headerIdx: -1, stockCol: -1 };

    var stockCol = getColIndex(headerData[headerIdx], searchTermsHeader);
    if (stockCol === -1) return { row: -1, headerIdx: headerIdx, stockCol: -1 };

    var colData = sheet.getRange(1, stockCol, lastRow, 1).getValues();
    for (var i = headerIdx + 1; i < colData.length; i++) {
      if (cellMatchesStockId(colData[i][0], stockId)) {
        return { row: i + 1, headerIdx: headerIdx, stockCol: stockCol };
      }
    }
    return { row: -1, headerIdx: headerIdx, stockCol: stockCol };
  }

function canonicalTireSizeServer(str) {
    var m = String(str || "").match(/(\d{3})\s*\/\s*(\d{2})\s*[A-Z]{0,2}\s*R?\s*(\d{2})/i);
    return m ? (m[1] + "/" + m[2] + "/" + m[3]) : "";
  }

function isPaketdienstText_(val) {
    return String(val || "").toLowerCase().indexOf("paketdienst") !== -1;
  }

function rowHasPaketdienst_(row) {
    if (!row || !row.length) return false;
    for (var c = 0; c < row.length; c++) {
      if (isPaketdienstText_(row[c])) return true;
    }
    return false;
  }

function findReifenStockRowsDetailed(sheet, stockId) {
    stockId = normalizeStockId(stockId);
    var lastRow = Math.max(1, sheet.getLastRow());
    var lastCol = Math.max(1, Math.min(80, sheet.getLastColumn()));
    var headerData = sheet.getRange(1, 1, Math.min(30, lastRow), lastCol).getValues();
    var headerIdx = findHeaderRow(headerData, ["stockid", "stock"]);
    if (headerIdx === -1) return { headerIdx: -1, stockCol: -1, header: null, angeliefertCol: -1, matches: [] };
    var header = headerData[headerIdx];
    var stockCol = getColIndex(header, ["stockid", "stock"]);
    if (stockCol === -1) return { headerIdx: headerIdx, stockCol: -1, header: header, angeliefertCol: -1, matches: [] };
    var angeliefertCol = getColIndex(header, ["angeliefert"]);
    var groesseCol = getColIndex(header, ["größe", "groesse"]);
    var lastIndexCol = getColIndex(header, ["lastindex", "last"]);
    var gwIndexCol = getColIndex(header, ["gwindex", "gw"]);
    var mengeCol = getColIndex(header, ["menge", "anzahl"]);
    var startRow = headerIdx + 2;
    var numRows = lastRow - startRow + 1;
    var matches = [];
    if (numRows > 0) {
      var data = sheet.getRange(startRow, 1, numRows, lastCol).getValues();
      for (var i = 0; i < data.length; i++) {
        if (!cellMatchesStockId(data[i][stockCol - 1], stockId)) continue;
        var mengeVal = mengeCol !== -1 ? (parseInt(data[i][mengeCol - 1], 10) || 0) : 0;
        if (mengeVal < 1) mengeVal = 2;
        matches.push({
          row: startRow + i,
          status: angeliefertCol !== -1 ? String(data[i][angeliefertCol - 1] || "").trim().toLowerCase() : "",
          groesse: groesseCol !== -1 ? String(data[i][groesseCol - 1] || "").trim() : "",
          lastindex: lastIndexCol !== -1 ? String(data[i][lastIndexCol - 1] || "").trim() : "",
          gwindex: gwIndexCol !== -1 ? String(data[i][gwIndexCol - 1] || "").trim() : "",
          menge: mengeVal,
          paketdienst: rowHasPaketdienst_(data[i])
        });
      }
    }
    return { headerIdx: headerIdx, stockCol: stockCol, header: header, angeliefertCol: angeliefertCol, matches: matches };
  }

function pickReifenUnbookedRow(matches, sizeHint, allowPaketdienst) {
    var unbooked = [];
    for (var i = 0; i < matches.length; i++) {
      if (allowPaketdienst) {
        if (!matches[i].paketdienst) continue;
      } else if (matches[i].paketdienst) {
        continue;
      }
      if (matches[i].status !== "ja" && matches[i].status !== "nein") unbooked.push(matches[i]);
    }
    var sizeCanon = canonicalTireSizeServer(sizeHint);
    var chosen = null;
    if (sizeCanon) {
      for (var u = 0; u < unbooked.length; u++) {
        if (canonicalTireSizeServer(unbooked[u].groesse) === sizeCanon) { chosen = unbooked[u]; break; }
      }
    }
    if (!chosen && unbooked.length) chosen = unbooked[0];
    return { unbooked: unbooked, chosen: chosen };
  }

function getReifenSheet() {
    return SpreadsheetApp.openById(REIFEN_SHEET_ID);
  }

function getReifenSheetTab(tabName) {
    var ss = getReifenSheet();
    var name = String(tabName || "").trim();
    var sheet = ss.getSheetByName(name);
    if (sheet) return sheet;
    var sheets = ss.getSheets();
    var normalizedName = name.replace(/\s+/g, '').toLowerCase();
    for (var i = 0; i < sheets.length; i++) {
      var sn = sheets[i].getName().replace(/\s+/g, '').toLowerCase();
      if (sn === normalizedName) return sheets[i];
    }
    return null;
  }

function parseReifenTabDateMsFromName(name) {
    var trimmed = String(name || "").trim();
    var all = trimmed.match(/\d{2}\.\d{2}\.\d{4}/g);
    if (!all || !all.length) return null;
    var dateStr = all[all.length - 1];
    var p = dateStr.split(".");
    if (p.length !== 3) return null;
    var t = new Date(parseInt(p[2], 10), parseInt(p[1], 10) - 1, parseInt(p[0], 10)).getTime();
    return isNaN(t) ? null : t;
  }

function filterReifenSheetNamesByTabDateRange(startBound, endBound) {
    var ss = getReifenSheet();
    var sheetNames = ss.getSheets().map(function(sheet) {
      return sheet.getName();
    });
    var filtered = [];
    var i;
    for (i = 0; i < sheetNames.length; i++) {
      var name = sheetNames[i];
      var tabDate = parseReifenTabDateMsFromName(name);
      if (tabDate === null) continue;
      if (tabDate < startBound || tabDate > endBound) continue;
      filtered.push(name);
    }
    filtered.sort(function(a, b) {
      var ta = parseReifenTabDateMsFromName(a);
      var tb = parseReifenTabDateMsFromName(b);
      if (ta === null || tb === null) return 0;
      return tb - ta;
    });
    return filtered;
  }

function getReifenTabNamesForStockHudWindow() {
    var now = new Date();
    var y = now.getFullYear();
    var mo = now.getMonth();
    var d = now.getDate();
    var endBound = new Date(y, mo, d, 23, 59, 59, 999).getTime();
    var startBound = new Date(y, mo, d - 7, 0, 0, 0, 0).getTime();
    return filterReifenSheetNamesByTabDateRange(startBound, endBound);
  }

function getReifenTabNamesForPaketHudWindow() {
    var now = new Date();
    var y = now.getFullYear();
    var mo = now.getMonth();
    var d = now.getDate();
    var endBound = new Date(y, mo, d, 23, 59, 59, 999).getTime();
    var startBound = new Date(y, mo, d - 21, 0, 0, 0, 0).getTime();
    return filterReifenSheetNamesByTabDateRange(startBound, endBound);
  }

function getReifenTabOptions() {
    try {
      return { success: true, tabs: getReifenTabNamesForStockHudWindow() };
    } catch (err) {
      return { success: false, message: err.message, tabs: [] };
    }
  }

function appendPaketdienstRowsFromSheet_(sh, results) {
    var tabName = sh.getName();
    var lastRow = Math.max(1, sh.getLastRow());
    var lastCol = Math.max(1, Math.min(80, sh.getLastColumn()));
    if (lastRow < 3) return;

    var headerData = sh.getRange(1, 1, Math.min(30, lastRow), lastCol).getValues();
    var headerIdx = findHeaderRow(headerData, ["stockid", "stock"]);
    if (headerIdx === -1) return;
    var header = headerData[headerIdx];

    var stockCol = getColIndex(header, ["stockid", "stock"]);
    var groesseCol = getColIndex(header, ["größe", "groesse"]);
    var lastIndexCol = getColIndex(header, ["lastindex", "last"]);
    var gwIndexCol = getColIndex(header, ["gwindex", "gw"]);
    var mengeCol = getColIndex(header, ["menge", "anzahl"]);
    var angeliefertCol = getColIndex(header, ["angeliefert"]);
    if (stockCol === -1 || groesseCol === -1) return;

    var startRow = headerIdx + 2;
    var numRows = lastRow - startRow + 1;
    if (numRows <= 0) return;
    var data = sh.getRange(startRow, 1, numRows, lastCol).getValues();

    var i;
    for (i = 0; i < data.length; i++) {
      var row = data[i];
      var hasPaket = false;
      var c;
      for (c = 0; c < row.length; c++) {
        if (String(row[c] || "").toLowerCase().indexOf("paketdienst") !== -1) { hasPaket = true; break; }
      }
      if (!hasPaket) continue;

      if (angeliefertCol !== -1) {
        var aStatus = String(row[angeliefertCol - 1] || "").trim().toLowerCase();
        if (aStatus === "ja" || aStatus === "nein") continue;
      }

      var cellGroesse = String(row[groesseCol - 1] || "").trim();
      var cellLast = lastIndexCol !== -1 ? String(row[lastIndexCol - 1] || "").trim() : "";
      var cellGw = gwIndexCol !== -1 ? String(row[gwIndexCol - 1] || "").trim() : "";
      var cellStock = stockCol !== -1 ? normalizeStockId(row[stockCol - 1]) : "";
      var cellMenge = mengeCol !== -1 ? (parseInt(row[mengeCol - 1], 10) || 1) : 1;
      if (!cellStock) continue;

      results.push({
        tabName: tabName,
        stockId: cellStock,
        groesse: cellGroesse,
        lastindex: cellLast,
        gwIndex: cellGw,
        menge: cellMenge,
        row: startRow + i
      });
    }
  }

function sortPaketdienstResults_(results) {
    results.sort(function(a, b) {
      var ma = String(a.tabName).match(/(\d{2})\.(\d{2})\.(\d{4})$/);
      var mb = String(b.tabName).match(/(\d{2})\.(\d{2})\.(\d{4})$/);
      if (ma && mb) {
        var da = new Date(parseInt(ma[3], 10), parseInt(ma[2], 10) - 1, parseInt(ma[1], 10)).getTime();
        var db = new Date(parseInt(mb[3], 10), parseInt(mb[2], 10) - 1, parseInt(mb[1], 10)).getTime();
        return db - da;
      }
      return 0;
    });
  }

function collectPaketdienstReifenRowsForTabNames(tabNames) {
    var results = [];
    var si;
    for (si = 0; si < tabNames.length; si++) {
      var sh = getReifenSheetTab(tabNames[si]);
      if (!sh) continue;
      appendPaketdienstRowsFromSheet_(sh, results);
    }
    sortPaketdienstResults_(results);
    return results;
  }

function collectPaketdienstReifenRows() {
    return collectPaketdienstReifenRowsForTabNames(getReifenTabNamesForPaketHudWindow());
  }

function searchReifenBySize(query) {
    try {
      query = String(query || "").trim();
      if (!query || query.length < 3) return { success: false, message: "Suchbegriff zu kurz (min. 3 Zeichen)", results: [] };

      var queryParts = query.replace(/\s+/g, ' ').split(' ');
      var sizeQuery = "";
      var lastQuery = "";
      var gwQuery = "";
      for (var q = 0; q < queryParts.length; q++) {
        var p = queryParts[q];
        if (p.indexOf('/') !== -1 || /^r\d+/i.test(p) || /^\d{3}\//.test(p)) {
          sizeQuery += (sizeQuery ? " " : "") + p;
        } else if (/^\d{2,3}$/.test(p) && !lastQuery) {
          lastQuery = p;
        } else if (/^[A-Za-z]{1,2}$/.test(p) && !gwQuery) {
          gwQuery = p.toUpperCase();
        } else {
          sizeQuery += (sizeQuery ? " " : "") + p;
        }
      }
      if (!sizeQuery) sizeQuery = query;
      var sizeNorm = sizeQuery.replace(/\s+/g, '').toUpperCase();

      var all = collectPaketdienstReifenRows();
      var results = [];
      for (var ri = 0; ri < all.length; ri++) {
        var item = all[ri];
        var cellGroesseNorm = String(item.groesse || "").replace(/\s+/g, '').toUpperCase();
        if (cellGroesseNorm.indexOf(sizeNorm) === -1) continue;
        var cellLast = String(item.lastindex || "").trim();
        var cellGw = String(item.gwIndex || "").trim();
        if (lastQuery && cellLast.indexOf(lastQuery) === -1) continue;
        if (gwQuery && cellGw.toUpperCase().indexOf(gwQuery) === -1) continue;
        results.push(item);
      }

      return { success: true, results: results, message: results.length + " Reifen gefunden" };
    } catch (err) {
      return { success: false, message: "Fehler: " + err.message, results: [] };
    }
  }

function normalizeEan_(raw) {
    return String(raw == null ? "" : raw).replace(/\D/g, "");
  }

function isPlausibleEanLength_(ean) {
    return ean.length === 8 || ean.length === 12 || ean.length === 13 || ean.length === 14;
  }

function eanCheckDigitValid_(ean) {
    if (!isPlausibleEanLength_(ean)) return false;
    var digits = ean.split("");
    var check = parseInt(digits.pop(), 10);
    digits.reverse();
    var sum = 0;
    for (var i = 0; i < digits.length; i++) {
      var d = parseInt(digits[i], 10);
      sum += (i % 2 === 0) ? (d * 3) : d;
    }
    return ((10 - (sum % 10)) % 10) === check;
  }

function parseTireSizeText_(raw) {
    var s = String(raw || "").toUpperCase().replace(/\s+/g, " ").trim();
    var m = s.match(/(\d{2,3})\s*\/\s*(\d{2})\s*(ZR|R)\s*(\d{2})\s*(C)?(?:\s*(\d{2,3}(?:\/\d{2,3})?)\s*([A-Z]{1,2})(?![A-Z0-9]))?/);
    if (!m) return null;
    var groesse = m[1] + "/" + m[2] + " " + m[3] + m[4] + (m[5] || "");
    var lastIndex = m[6] ? String(m[6]) : "";
    var gwIndex = m[7] ? String(m[7]) : "";
    var lastPrimary = lastIndex.split("/")[0];
    var query = groesse;
    if (lastPrimary) query += " " + lastPrimary;
    if (gwIndex) query += " " + gwIndex;
    return {
      groesse: groesse,
      lastIndex: lastIndex,
      gwIndex: gwIndex,
      display: (groesse + " " + lastIndex + gwIndex).replace(/\s+/g, " ").trim(),
      searchQuery: query
    };
  }

function getReifenEanCacheSheet_() {
    var ss = SpreadsheetApp.openById(REIFEN_EAN_CACHE_SHEET_ID);
    var sheet = ss.getSheetByName(REIFEN_EAN_CACHE_TAB);
    if (!sheet) sheet = ss.insertSheet(REIFEN_EAN_CACHE_TAB);
    if (sheet.getLastRow() < 1) {
      sheet.getRange(1, 1, 1, 8).setValues([["EAN", "Größe", "Last Index", "GW Index", "Hersteller", "Modell", "Quelle", "Erfasst am"]]);
      sheet.setFrozenRows(1);
      sheet.setColumnWidth(1, 140);
      sheet.setColumnWidth(6, 260);
    }
    return sheet;
  }

function readReifenEanCacheRows_() {
    var sheet = getReifenEanCacheSheet_();
    var last = sheet.getLastRow();
    if (last < 2) return [];
    var values = sheet.getRange(2, 1, last - 1, 8).getDisplayValues();
    var out = [];
    for (var i = 0; i < values.length; i++) {
      var ean = normalizeEan_(values[i][0]);
      if (!ean) continue;
      out.push({
        row: i + 2,
        ean: ean,
        groesse: String(values[i][1] || "").trim(),
        lastIndex: String(values[i][2] || "").trim(),
        gwIndex: String(values[i][3] || "").trim(),
        hersteller: String(values[i][4] || "").trim(),
        modell: String(values[i][5] || "").trim(),
        quelle: String(values[i][6] || "").trim()
      });
    }
    return out;
  }

function invalidateReifenEanCache_() {
    try {
      CacheService.getScriptCache().remove(REIFEN_EAN_CACHE_KEY);
    } catch (err) {}
  }

function loadReifenEanCacheMap_() {
    var cache = null;
    try {
      cache = CacheService.getScriptCache();
      var raw = cache.get(REIFEN_EAN_CACHE_KEY);
      if (raw) return JSON.parse(raw);
    } catch (err) {}
    var rows = readReifenEanCacheRows_();
    var map = {};
    for (var i = 0; i < rows.length; i++) map[rows[i].ean] = rows[i];
    if (cache) {
      try {
        var payload = JSON.stringify(map);
        if (payload.length < 90000) cache.put(REIFEN_EAN_CACHE_KEY, payload, REIFEN_EAN_CACHE_TTL_SEC);
      } catch (err2) {}
    }
    return map;
  }

function upsertReifenEanCacheRow_(rec) {
    var sheet = getReifenEanCacheSheet_();
    var rows = readReifenEanCacheRows_();
    var existing = null;
    for (var i = 0; i < rows.length; i++) {
      if (rows[i].ean === rec.ean) { existing = rows[i]; break; }
    }
    var stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd.MM.yyyy HH:mm");
    var values = [[
      rec.ean, rec.groesse, rec.lastIndex, rec.gwIndex,
      rec.hersteller || "", rec.modell || "", rec.quelle || "", stamp
    ]];
    if (existing) sheet.getRange(existing.row, 1, 1, 8).setValues(values);
    else sheet.getRange(sheet.getLastRow() + 1, 1, 1, 8).setValues(values);
    invalidateReifenEanCache_();
  }

function lastRegexCapture_(text, re) {
    var found = "";
    var m;
    re.lastIndex = 0;
    while ((m = re.exec(text)) !== null) {
      found = String(m[1] || "").trim();
      if (m.index === re.lastIndex) re.lastIndex++;
    }
    return found;
  }

function parseReifenDeResult_(html, ean) {
    var marker = 'itemprop="mpn">' + ean + '<';
    var idx = String(html || "").indexOf(marker);
    if (idx === -1) return null;

    var head = html.substring(Math.max(0, idx - 4000), idx);
    var articleIdx = head.lastIndexOf('<article itemprop="item"');
    if (articleIdx !== -1) head = head.substring(articleIdx);

    var size = null;
    var titleRe = /search-result-desc-list-item"\s+title="([^"]+)"/g;
    var tm;
    while ((tm = titleRe.exec(head)) !== null) {
      var parsed = parseTireSizeText_(tm[1]);
      if (parsed && parsed.lastIndex && parsed.gwIndex) { size = parsed; break; }
    }
    if (!size) return null;

    var tail = html.substring(idx, idx + 400);
    var brand = tail.match(/itemprop="brand"[^>]*>\s*([^<]+?)\s*</);

    return {
      ean: ean,
      groesse: size.groesse,
      lastIndex: size.lastIndex,
      gwIndex: size.gwIndex,
      display: size.display,
      searchQuery: size.searchQuery,
      hersteller: brand ? String(brand[1]).trim() : "",
      modell: lastRegexCapture_(head, /itemprop="name">\s*([^<]+?)\s*</g),
      quelle: "reifen.de"
    };
  }

function isReifenDeBlocked_() {
    try {
      return !!CacheService.getScriptCache().get(REIFEN_DE_BLOCKED_KEY);
    } catch (err) {
      return false;
    }
  }

function markReifenDeBlocked_() {
    try {
      CacheService.getScriptCache().put(REIFEN_DE_BLOCKED_KEY, "1", REIFEN_DE_BLOCKED_TTL_SEC);
    } catch (err) {}
  }

function fetchTireFromReifenDe_(ean) {
    var response = UrlFetchApp.fetch(REIFEN_DE_SEARCH_URL + encodeURIComponent(ean), {
      method: "get",
      muteHttpExceptions: true,
      followRedirects: true,
      headers: {
        "Accept": "text/html,application/xhtml+xml",
        "Accept-Language": "de-DE,de;q=0.9"
      }
    });
    var code = response.getResponseCode();
    if (code !== 200) return { ok: false, blocked: (code === 403 || code === 429), code: code };
    return { ok: true, html: response.getContentText() };
  }

function lookupTireByEan(ean) {
    try {
      var clean = normalizeEan_(ean);
      if (!clean) return { success: false, message: "Kein Barcode erkannt." };
      if (!isPlausibleEanLength_(clean)) {
        return { success: false, message: "Kein gültiger EAN-Barcode (" + clean.length + " Ziffern)." };
      }
      if (!eanCheckDigitValid_(clean)) {
        return { success: false, message: "Barcode falsch gelesen (Prüfziffer stimmt nicht). Bitte nochmal scannen." };
      }

      var map = loadReifenEanCacheMap_();
      var hit = map[clean];
      if (hit && hit.groesse) {
        var cachedSize = parseTireSizeText_(hit.groesse + " " + hit.lastIndex + hit.gwIndex);
        return {
          success: true,
          found: true,
          source: "cache",
          ean: clean,
          groesse: hit.groesse,
          lastIndex: hit.lastIndex,
          gwIndex: hit.gwIndex,
          display: (hit.groesse + " " + hit.lastIndex + hit.gwIndex).replace(/\s+/g, " ").trim(),
          searchQuery: cachedSize ? cachedSize.searchQuery : hit.groesse,
          hersteller: hit.hersteller,
          modell: hit.modell
        };
      }

      if (isReifenDeBlocked_()) {
        return {
          success: true, found: false, needsManual: true, blocked: true, ean: clean,
          message: "reifen.de blockiert Google-Server."
        };
      }

      var fetched;
      try {
        fetched = fetchTireFromReifenDe_(clean);
      } catch (netErr) {
        return {
          success: true, found: false, needsManual: true, blocked: true, ean: clean,
          message: "reifen.de nicht erreichbar."
        };
      }
      if (!fetched.ok) {
        if (fetched.blocked) markReifenDeBlocked_();
        return {
          success: true, found: false, needsManual: true, blocked: true, ean: clean,
          message: fetched.blocked
            ? "reifen.de blockiert die Abfrage (HTTP " + fetched.code + ")."
            : "reifen.de antwortet nicht (HTTP " + fetched.code + ")."
        };
      }

      var rec = parseReifenDeResult_(fetched.html, clean);
      if (!rec) {
        return {
          success: true, found: false, needsManual: true, ean: clean,
          message: "EAN " + clean + " ist bei reifen.de nicht hinterlegt."
        };
      }

      try {
        upsertReifenEanCacheRow_(rec);
      } catch (writeErr) {}

      rec.success = true;
      rec.found = true;
      rec.source = "reifen.de";
      return rec;
    } catch (err) {
      return { success: false, message: "Fehler: " + (err && err.message ? err.message : String(err)) };
    }
  }

function storeTireEanRecord_(ean, sizeText, hersteller, modell, quelle, source) {
    var clean = normalizeEan_(ean);
    if (!clean || !isPlausibleEanLength_(clean)) return { success: false, message: "Kein gültiger EAN-Barcode." };
    var size = parseTireSizeText_(sizeText);
    if (!size) return { success: false, message: "Größe nicht lesbar. Beispiel: 225/50 R17 103 H" };

    var rec = {
      ean: clean,
      groesse: size.groesse,
      lastIndex: size.lastIndex,
      gwIndex: size.gwIndex,
      hersteller: String(hersteller || "").trim(),
      modell: String(modell || "").trim(),
      quelle: quelle
    };
    upsertReifenEanCacheRow_(rec);

    return {
      success: true,
      found: true,
      source: source,
      ean: clean,
      groesse: size.groesse,
      lastIndex: size.lastIndex,
      gwIndex: size.gwIndex,
      display: size.display,
      searchQuery: size.searchQuery,
      hersteller: rec.hersteller,
      modell: rec.modell
    };
  }

function saveTireEanManual(ean, sizeText) {
    try {
      return storeTireEanRecord_(ean, sizeText, "", "", "manuell", "manuell");
    } catch (err) {
      return { success: false, message: "Fehler: " + (err && err.message ? err.message : String(err)) };
    }
  }

function saveTireEanFromBridge(ean, sizeText, hersteller, modell) {
    try {
      return storeTireEanRecord_(ean, sizeText, hersteller, modell, "reifen.de (Bridge)", "reifen.de");
    } catch (err) {
      return { success: false, message: "Fehler: " + (err && err.message ? err.message : String(err)) };
    }
  }

function getPaketdienstReifenCachePayload() {
    try {
      var rows = collectPaketdienstReifenRows();
      return { success: true, version: Date.now(), paketdienstRows: rows };
    } catch (err) {
      return { success: false, message: err.message, paketdienstRows: [] };
    }
  }

function getReifenWindowStocksCachePayload() {
    try {
      var tabsRes = getReifenTabOptions();
      if (!tabsRes.success) {
        return { success: false, message: tabsRes.message || "Tabs", tabs: [], stocksByTab: {} };
      }
      var tabs = tabsRes.tabs || [];
      var stocksByTab = {};
      var ti;
      for (ti = 0; ti < tabs.length; ti++) {
        var tn = tabs[ti];
        var idRes = getAvailableReifenStockIds(tn);
        stocksByTab[tn] = (idRes.success && idRes.ids) ? idRes.ids : [];
      }
      return { success: true, version: Date.now(), tabs: tabs, stocksByTab: stocksByTab };
    } catch (err) {
      return { success: false, message: err.message, tabs: [], stocksByTab: {} };
    }
  }

function getAvailableReifenStockIds(tabName) {
    try {
      var sheet = getReifenSheetTab(tabName);
      if (!sheet) return { success: false, message: "Tabellenblatt nicht gefunden!", ids: [] };
      var search = findRowFast(sheet, ["stockid", "stock"], "___NEVER_MATCH___");
      if (search.headerIdx === -1 || search.stockCol === -1) {
        return { success: false, message: "Kopfzeile 'Stock ID' nicht gefunden!", ids: [] };
      }

      var lastRow = Math.max(1, sheet.getLastRow());
      var startRow = search.headerIdx + 2;
      var numRows = lastRow - startRow + 1;
      if (numRows <= 0) return { success: true, ids: [] };

      var headerRow = sheet.getRange(search.headerIdx + 1, 1, 1, Math.max(1, Math.min(80, sheet.getLastColumn()))).getValues()[0];
      var angeliefertCol = getColIndex(headerRow, ["angeliefert"]);
      var groesseCol = getColIndex(headerRow, ["größe", "groesse"]);
      var lastIndexCol = getColIndex(headerRow, ["lastindex", "last"]);
      var gwIndexCol = getColIndex(headerRow, ["gwindex", "gw"]);
      var mengeCol = getColIndex(headerRow, ["menge", "anzahl"]);
      var kommentarCol = getColIndex(headerRow, ["kommentar", "comment"]);
      var stockData = sheet.getRange(startRow, search.stockCol, numRows, 1).getValues();
      var statusData = angeliefertCol !== -1 ? sheet.getRange(startRow, angeliefertCol, numRows, 1).getValues() : [];
      var groesseData = groesseCol !== -1 ? sheet.getRange(startRow, groesseCol, numRows, 1).getValues() : [];
      var lastIndexData = lastIndexCol !== -1 ? sheet.getRange(startRow, lastIndexCol, numRows, 1).getValues() : [];
      var gwIndexData = gwIndexCol !== -1 ? sheet.getRange(startRow, gwIndexCol, numRows, 1).getValues() : [];
      var mengeData = mengeCol !== -1 ? sheet.getRange(startRow, mengeCol, numRows, 1).getValues() : [];
      var kommentarData = kommentarCol !== -1 ? sheet.getRange(startRow, kommentarCol, numRows, 1).getValues() : [];
      var ids = [];
      for (var i = 0; i < stockData.length; i++) {
        var val = normalizeStockId(stockData[i][0]);
        if (val) {
          var mengeVal = mengeCol !== -1 ? (parseInt(mengeData[i][0], 10) || 0) : 0;
          if (mengeVal < 1) mengeVal = 2;
          var isPaket = kommentarCol !== -1 && isPaketdienstText_(kommentarData[i][0]);
          ids.push({
            id: val,
            status: angeliefertCol !== -1 ? String(statusData[i][0] || "").trim().toLowerCase() : "",
            groesse: groesseCol !== -1 ? String(groesseData[i][0] || "").trim() : "",
            lastindex: lastIndexCol !== -1 ? String(lastIndexData[i][0] || "").trim() : "",
            gwindex: gwIndexCol !== -1 ? String(gwIndexData[i][0] || "").trim() : "",
            menge: mengeVal,
            paketdienst: isPaket
          });
        }
      }
      return { success: true, ids: ids };
    } catch (err) {
      return { success: false, message: err.message, ids: [] };
    }
  }

function checkReifenStock(tabName, stockId) {
    try {
      stockId = normalizeStockId(stockId);
      if (!stockId) return { found: false, message: "Bitte eine Stock-ID eingeben." };

      var sheet = getReifenSheetTab(tabName);
      if (!sheet) return { found: false, message: "Bitte ein gültiges Tabellenblatt auswählen." };

      var det = findReifenStockRowsDetailed(sheet, stockId);
      if (det.headerIdx === -1) return { found: false, message: "Kopfzeile 'Stock ID' in Reifenliste nicht gefunden!" };
      if (!det.matches.length) return { found: false, message: "Stock-ID '" + stockId + "' in '" + sheet.getName() + "' nicht gefunden!" };
      var onlyPaket = true;
      for (var mi = 0; mi < det.matches.length; mi++) {
        if (!det.matches[mi].paketdienst) { onlyPaket = false; break; }
      }
      if (onlyPaket) {
        return { found: false, message: "Stock-ID '" + stockId + "' ist Paketdienst – bitte über Reifensuche nach Größe verbuchen." };
      }
      var pick = pickReifenUnbookedRow(det.matches, null);
      if (!pick.chosen) {
        return { found: false, message: "Stock-ID '" + stockId + "' wurde in '" + sheet.getName() + "' bereits verbucht!" };
      }
      return { found: true, message: "Stock-ID gefunden! Bitte Status auswählen:" };
    } catch (err) {
      return { found: false, message: "Systemfehler: " + err.message };
    }
  }

function formatReifenRegalLabel(val) {
    var s = String(val || "").trim();
    if (!s || String(s).toLowerCase() === "tagesliste") return "";
    var m = s.match(/^Regal\s+(\d+)\.(\d+)$/i);
    if (m) return "Regal " + m[1] + "." + m[2];
    m = s.match(/^(\d+)\.(\d+)$/);
    if (m) return "Regal " + m[1] + "." + m[2];
    return "";
  }

function appendStockIdToReifenKontrolle_(stockId) {
  try {
    stockId = normalizeStockId(stockId);
    if (!stockId) return { added: false, skipped: true };
    var ss = SpreadsheetApp.openById(REIFEN_KONTROLLE_SHEET_ID);
    var sheet = ss.getSheetByName(REIFEN_KONTROLLE_TAB);
    if (!sheet) return { added: false, skipped: true, message: "Tab fehlt" };
    var last = sheet.getLastRow();
    if (last >= 2) {
      var data = sheet.getRange(2, 1, last, 1).getDisplayValues();
      for (var i = 0; i < data.length; i++) {
        if (normalizeStockId(data[i][0]) === stockId) {
          return { added: false, skipped: true, already: true };
        }
      }
    }
    sheet.appendRow([stockId, ""]);
    return { added: true, skipped: false };
  } catch (err) {
    return { added: false, skipped: true, message: String(err && err.message ? err.message : err) };
  }
}

function processReifenStock(tabName, stockId, isDelivered, sizeHint, allowPaketdienst) {
    try {
      stockId = normalizeStockId(stockId);
      allowPaketdienst = !!allowPaketdienst;
      var sheetSeng = getReifenSheetTab(tabName);
      if (!sheetSeng) return { success: false, message: "Bitte ein gültiges Tabellenblatt auswählen." };

      var sheetHemau = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Refurbisment List");
      if (!sheetHemau) return { success: false, message: "Reiter 'Refurbisment List' fehlt!" };

      var tireInfo = "UNBEKANNT _X";
      var mengeValNum = 1;
      var det = findReifenStockRowsDetailed(sheetSeng, stockId);
      if (det.headerIdx === -1) return { success: false, message: "Kopfzeile 'Stock ID' in Reifenliste nicht gefunden!" };
      if (!det.matches.length) return { success: false, message: "Stock-ID '" + stockId + "' in '" + sheetSeng.getName() + "' nicht gefunden!" };
      if (!allowPaketdienst) {
        var onlyPaketProcess = true;
        for (var mpi = 0; mpi < det.matches.length; mpi++) {
          if (!det.matches[mpi].paketdienst) { onlyPaketProcess = false; break; }
        }
        if (onlyPaketProcess) {
          return { success: false, message: "Stock-ID '" + stockId + "' ist Paketdienst – nicht über Annahme verbuchen." };
        }
      }
      var pick = pickReifenUnbookedRow(det.matches, sizeHint, allowPaketdienst);
      if (!pick.chosen) return { success: false, message: "Stock-ID '" + stockId + "' wurde in '" + sheetSeng.getName() + "' bereits verbucht!" };

      var search = { row: pick.chosen.row, headerIdx: det.headerIdx, stockCol: det.stockCol };
      var headerRow = det.header;
      var angeliefertCol = det.angeliefertCol;
      var mengeCol = getColIndex(headerRow, ["menge", "anzahl"]);
      var groesseCol = getColIndex(headerRow, ["größe", "groesse"]);
      var lastIndexCol = getColIndex(headerRow, ["lastindex", "last"]);
      var gwIndexCol = getColIndex(headerRow, ["gwindex", "gw"]);

      var remaining = [];
      for (var ri = 0; ri < pick.unbooked.length; ri++) {
        if (pick.unbooked[ri].row !== search.row) remaining.push(pick.unbooked[ri]);
      }
      var remainingNext = remaining.length ? remaining[0] : null;

      var mengeVal = mengeCol !== -1 ? sheetSeng.getRange(search.row, mengeCol).getValue() : "1";
      mengeValNum = parseInt(mengeVal, 10) || 1;
      var groesseVal = groesseCol !== -1 ? sheetSeng.getRange(search.row, groesseCol).getValue() : "GRÖSSE";
      var lastIndexVal = lastIndexCol !== -1 ? sheetSeng.getRange(search.row, lastIndexCol).getValue() : "";
      var gwIndexVal = gwIndexCol !== -1 ? sheetSeng.getRange(search.row, gwIndexCol).getValue() : "";
      tireInfo = String(groesseVal).trim() + " " + String(lastIndexVal).trim() + String(gwIndexVal).trim() + " _" + String(mengeVal).trim();

      if (angeliefertCol !== -1) {
        var statusSeng = isDelivered ? "Ja" : "Nein";
        var colorSeng = isDelivered ? "#00FF00" : "#FF0000";
        sheetSeng.getRange(search.row, angeliefertCol).setValue(statusSeng);
        var startCol = Math.min(search.stockCol, angeliefertCol);
        var numCols = Math.abs(angeliefertCol - search.stockCol) + 1;
        sheetSeng.getRange(search.row, startCol, 1, numCols).setBackground(colorSeng);
      }

      var hemauDataStock = sheetHemau.getRange(1, 2, Math.max(1, sheetHemau.getLastRow()), 1).getValues();
      var hemauRow = -1;
      for (var i = 0; i < hemauDataStock.length; i++) {
        if (cellMatchesStockId(hemauDataStock[i][0], stockId)) {
          hemauRow = i + 1;
          break;
        }
      }

      var hemauMsg = "";
      var locationText = "Lagerplatz unbekannt";
      var regalLabel = "";
      var writtenComment = "";
      var reifenDaReady = false;
      var verlaufEntry = null;
      if (hemauRow !== -1) {
        var oldLocation = String(sheetHemau.getRange(hemauRow, 28).getValue() || "").trim();
        regalLabel = formatReifenRegalLabel(oldLocation);
        if (regalLabel) locationText = "Kiste steht in " + regalLabel;
        else if (oldLocation !== "") locationText = "Kiste steht in " + oldLocation;

        var currentComment = String(sheetHemau.getRange(hemauRow, 25).getValue() || "");
        if (isDelivered) {
          writtenComment = currentComment;
          if (currentComment.indexOf("Reifen da //") === -1) {
            writtenComment = currentComment ? "Reifen da // " + currentComment : "Reifen da // ";
            writtenComment = formatAnlieferungPartLines_(writtenComment);
            sheetHemau.getRange(hemauRow, 25).setValue(writtenComment);
          } else {
            writtenComment = formatAnlieferungPartLines_(currentComment);
          }
          reifenDaReady = true;
          sheetHemau.getRange(hemauRow, 30).setValue("Werkstatt 1");
          hemauMsg = "Reifen als da gebucht & Refurbishment aktualisiert!";
          var reifenTxt = [String(groesseVal || "").trim(), (String(lastIndexVal || "").trim() + String(gwIndexVal || "").trim())].filter(function (p) { return p; }).join(" ");
          verlaufEntry = logReifenVerlauf_(stockId, "Reifen da // " + (reifenTxt ? reifenTxt + " · " : "") + mengeValNum + " Stk über Reifen Annahme", oldLocation);
        } else {
          sheetHemau.getRange(hemauRow, 30).setValue("Reifen nicht vorhanden");
          hemauMsg = "Reifen als fehlend gebucht & Refurbishment aktualisiert!";
        }
      } else {
        hemauMsg = "Reifen gebucht (Refurbishment übersprungen: ID nicht gefunden)";
      }

      SpreadsheetApp.flush();
      var kontrolle = { added: false };
      if (isDelivered) {
        kontrolle = appendStockIdToReifenKontrolle_(stockId);
      }
      return {
        success: true,
        message: hemauMsg,
        stockId: stockId,
        tireInfo: tireInfo,
        locationText: locationText,
        regal: regalLabel,
        menge: mengeValNum,
        remainingUnbooked: remaining.length,
        remainingSize: remainingNext ? remainingNext.groesse : "",
        remainingLast: remainingNext ? remainingNext.lastindex : "",
        remainingGw: remainingNext ? remainingNext.gwindex : "",
        remainingMenge: remainingNext ? (parseInt(remainingNext.menge, 10) || 2) : 0,
        reifenKontrolleAdded: !!(kontrolle && kontrolle.added),
        reifenKontrolleSkipped: !!(kontrolle && kontrolle.skipped),
        reifenDaReady: reifenDaReady,
        kommAnlieferung: writtenComment,
        verlaufEntry: verlaufEntry
      };
    } catch (err) {
      return { success: false, message: "Fehler: " + err.message };
    }
  }

function extractHuDateOnlyFromNachuntersuchungSegment(segment) {
  var s = String(segment || "").trim();
  if (!s) return "";
  var mNum = s.match(/(\d{1,2}\.\s*\d{1,2}\.\s*\d{2,4})/);
  if (mNum) {
    var p = mNum[1].match(/(\d{1,2})\s*\.\s*(\d{1,2})\s*\.\s*(\d{2,4})/);
    if (p) return p[1] + "." + p[2] + "." + p[3];
  }
  var reDotMo = /(\d{1,2}\.\s*(?:Jan|Feb|Mär|Mrz|Apr|Mai|Jun|Jul|Aug|Sep|Okt|Nov|Dez|Januar|Februar|März|April|Juni|Juli|September|Oktober|November|Dezember)[a-zä]*\.?\s*\d{4})/i;
  var mDot = s.match(reDotMo);
  if (mDot) return mDot[1].replace(/\s+/g, " ").trim();
  var reSpMo = /(\d{1,2}\s+(?:Jan|Feb|Mär|Mrz|Apr|Mai|Jun|Jul|Aug|Sep|Okt|Nov|Dez|Januar|Februar|März|April|Juni|Juli|September|Oktober|November|Dezember)[a-zä]*\.?\s*\d{4})/i;
  var mSp = s.match(reSpMo);
  if (mSp) return mSp[1].replace(/\s+/g, " ").trim();
  return "";
}

function notifyWssGummiChat_(stockId, wssNew, gummiNew) {
  if (!wssNew && !gummiNew) return { success: true, skipped: true };
  var lines = [];
  if (wssNew) lines.push(stockId + " -> WSS da");
  if (gummiNew) lines.push(stockId + " -> Gummileiste da");
  var res;
  try {
    res = UrlFetchApp.fetch(WSS_CHAT_WEBHOOK_URL, {
      method: "post",
      contentType: "application/json",
      payload: JSON.stringify({ text: lines.join("\n") }),
      muteHttpExceptions: true
    });
  } catch (err) {
    return { success: false, message: err && err.message ? err.message : String(err) };
  }
  var code = 0;
  try { code = res.getResponseCode(); } catch (eCode) { code = 0; }
  if (code < 200 || code >= 300) {
    var body = "";
    try { body = String(res.getContentText() || "").replace(/\s+/g, " ").trim().slice(0, 160); } catch (eBody) {}
    return { success: false, message: "Chat HTTP " + code + (body ? " — " + body : "") };
  }
  return { success: true };
}

function huVasoldValueFromSchaedenText(wText) {
  var dash = "---------------";
  var m = String(wText || "").match(/Nachuntersuchung\s*bis\s*:\s*([^\n\r]+)/i);
  if (!m) return dash;
  var rest = String(m[1] || "").trim();
  if (!rest) return dash;
  var dateOnly = extractHuDateOnlyFromNachuntersuchungSegment(rest);
  if (!dateOnly) return dash;
  return dateOnly;
}

function processWssVasoldBooking(stockId, carolUrlOpt, markeOpt, gummiVorhanden) {
  try {
    stockId = normalizeStockId(stockId);
    if (!stockId) return { success: false, message: "Keine Stock-ID" };
    carolUrlOpt = String(carolUrlOpt || "").trim();
    markeOpt = String(markeOpt || "").trim();
    var gummiYes = gummiVorhanden === true || gummiVorhanden === "true";

    var sheetRef = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Refurbisment List");
    if (!sheetRef) return { success: false, message: "Reiter 'Refurbisment List' fehlt!" };

    var lastRef = Math.max(2, sheetRef.getLastRow());
    var stockCol = sheetRef.getRange(1, 2, lastRef, 1).getValues();
    var refurbRow = -1;
    for (var ir = 1; ir < stockCol.length; ir++) {
      if (cellMatchesStockId(stockCol[ir][0], stockId)) {
        refurbRow = ir + 1;
        break;
      }
    }
    if (refurbRow === -1) return { success: false, message: "Stock-ID in Refurbisment List nicht gefunden!" };

    var wText = String(sheetRef.getRange(refurbRow, 23).getValue() || "");
    if (!/wss\s*ers/i.test(wText)) {
      return { success: false, message: "Kein „WSS ers“ in Schaden (Spalte W)." };
    }

    var carol = carolUrlOpt || getSheetCarolUrl_(sheetRef, refurbRow) || String(sheetRef.getRange(refurbRow, 3).getValue() || "").trim();
    var marke = markeOpt || String(sheetRef.getRange(refurbRow, 13).getValue() || "").trim();
    if (!carol) return { success: false, message: "Carol-Link fehlt oder konnte nicht gelesen werden — bitte aus Carol kopieren und im Dialog eintragen." };
    if (!marke) return { success: false, message: "Marke & Model fehlt oder konnte nicht gelesen werden — bitte aus Carol kopieren und im Dialog eintragen." };

    var huVasold = huVasoldValueFromSchaedenText(wText);

    var ssV = SpreadsheetApp.openById(TAGESLISTE_SHEET_ID);
    var sheetV = ssV.getSheetByName(VASOLD_WSS_TAB);
    if (!sheetV) return { success: false, message: "Tab „" + VASOLD_WSS_TAB + "“ in Hemau Tageslisten nicht gefunden!" };

    var searchV = findRowFast(sheetV, ["stockid", "stock"], stockId);
    if (searchV.headerIdx === -1) {
      return { success: false, message: "Vasold WSS: Kopfzeile mit Stock-ID nicht gefunden!" };
    }

    var hdr1 = searchV.headerIdx + 1;
    var targetRow;
    var isNew = false;
    if (searchV.row === -1) {
      isNew = true;
      var lrV = sheetV.getLastRow();
      targetRow = Math.max(lrV, hdr1) + 1;
    } else {
      targetRow = searchV.row;
    }

    var priorEVal = "", priorFVal = "";
    if (!isNew) {
      var priorE = sheetV.getRange(targetRow, 5).getValue();
      var priorF = sheetV.getRange(targetRow, 6).getValue();
      priorEVal = String(priorE != null ? priorE : "").trim().toLowerCase();
      priorFVal = String(priorF != null ? priorF : "").trim().toLowerCase();
    }
    var wasWssJa = priorEVal === "ja";
    var wasGummiDa = priorFVal === "vorhanden" || priorFVal === "da" || priorFVal.indexOf("vorhanden") !== -1;

    sheetV.getRange(targetRow, 1).setValue(stockId);
    sheetV.getRange(targetRow, 2).setValue(carol);
    sheetV.getRange(targetRow, 3).setValue(marke);
    sheetV.getRange(targetRow, 4).setValue(huVasold);
    sheetV.getRange(targetRow, 5).setValue("Ja");
    if (gummiYes) sheetV.getRange(targetRow, 6).setValue("Vorhanden");

    var curCom = String(sheetRef.getRange(refurbRow, 25).getValue() || "");
    if (!/wss\s+da\b/i.test(curCom)) {
      var wssCom = formatAnlieferungPartLines_(curCom ? "WSS da // " + curCom : "WSS da // ");
      sheetRef.getRange(refurbRow, 25).setValue(wssCom);
      logKommentarVerlauf_(stockId, curCom, wssCom, "wss", String(sheetRef.getRange(refurbRow, 28).getValue() || ""));
    }

    SpreadsheetApp.flush();
    notifyWssGummiChat_(stockId, !wasWssJa, gummiYes && !wasGummiDa);
    return {
      success: true,
      message: (isNew ? "Vasold WSS: neue Zeile. " : "Vasold WSS: Zeile aktualisiert. ") + "Kommentar Anlieferung: WSS da //",
      stockId: stockId,
      isNew: isNew,
      row: targetRow
    };
  } catch (err) {
    return { success: false, message: "Fehler: " + err.message };
  }
}

function getVasoldWssSyncState(stockId) {
  try {
    stockId = normalizeStockId(stockId);
    if (!stockId) return { success: false, rowFound: false, message: "Keine Stock-ID" };

    var ssV = SpreadsheetApp.openById(TAGESLISTE_SHEET_ID);
    var sheetV = ssV.getSheetByName(VASOLD_WSS_TAB);
    if (!sheetV) return { success: false, rowFound: false, message: "Tab fehlt" };

    var searchV = findRowFast(sheetV, ["stockid", "stock"], stockId);
    if (searchV.headerIdx === -1) {
      return { success: true, rowFound: false, frontscheibeJa: false, gummileisteDa: false };
    }
    if (searchV.row === -1) {
      return { success: true, rowFound: false, frontscheibeJa: false, gummileisteDa: false };
    }

    var eRaw = sheetV.getRange(searchV.row, 5).getValue();
    var fRaw = sheetV.getRange(searchV.row, 6).getValue();
    var eVal = String(eRaw != null ? eRaw : "").trim().toLowerCase();
    var fVal = String(fRaw != null ? fRaw : "").trim().toLowerCase();

    var frontscheibeJa = eVal === "ja";
    var gummileisteDa = fVal === "vorhanden" || fVal === "da" || fVal.indexOf("vorhanden") !== -1;

    return {
      success: true,
      rowFound: true,
      frontscheibeJa: frontscheibeJa,
      gummileisteDa: gummileisteDa
    };
  } catch (err) {
    return { success: false, rowFound: false, message: err.message };
  }
}

function processNachbestellVasoldWss(stockId, toggleWssJa, toggleGummi) {
  try {
    stockId = normalizeStockId(stockId);
    if (!stockId) return { success: false, message: "Keine Stock-ID" };
    var wssYes = toggleWssJa === true || toggleWssJa === "true";
    var gummiYes = toggleGummi === true || toggleGummi === "true";
    if (!wssYes && !gummiYes) {
      return { success: false, message: "Keine Option zum Übernehmen gewählt." };
    }

    var sheetRef = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Refurbisment List");
    if (!sheetRef) return { success: false, message: "Reiter 'Refurbisment List' fehlt!" };

    var lastRef = Math.max(2, sheetRef.getLastRow());
    var stockCol = sheetRef.getRange(1, 2, lastRef, 1).getValues();
    var refurbRow = -1;
    for (var ir = 1; ir < stockCol.length; ir++) {
      if (cellMatchesStockId(stockCol[ir][0], stockId)) {
        refurbRow = ir + 1;
        break;
      }
    }
    if (refurbRow === -1) return { success: false, message: "Stock-ID in Refurbisment List nicht gefunden!" };

    var wText = String(sheetRef.getRange(refurbRow, 23).getValue() || "");
    var carol = getSheetCarolUrl_(sheetRef, refurbRow) || String(sheetRef.getRange(refurbRow, 3).getValue() || "").trim();
    var marke = String(sheetRef.getRange(refurbRow, 13).getValue() || "").trim();
    if (!carol) return { success: false, message: "Carol-Link fehlt in Refurbishment." };
    if (!marke) return { success: false, message: "Marke & Model fehlt in Refurbishment." };

    var huVasold = huVasoldValueFromSchaedenText(wText);

    var ssV = SpreadsheetApp.openById(TAGESLISTE_SHEET_ID);
    var sheetV = ssV.getSheetByName(VASOLD_WSS_TAB);
    if (!sheetV) return { success: false, message: "Tab „" + VASOLD_WSS_TAB + "“ in Hemau Tageslisten nicht gefunden!" };

    var searchV = findRowFast(sheetV, ["stockid", "stock"], stockId);
    if (searchV.headerIdx === -1) {
      return { success: false, message: "Vasold WSS: Kopfzeile mit Stock-ID nicht gefunden!" };
    }

    var hdr1 = searchV.headerIdx + 1;
    var targetRow;
    var isNew = false;
    if (searchV.row === -1) {
      isNew = true;
      var lrV = sheetV.getLastRow();
      targetRow = Math.max(lrV, hdr1) + 1;
    } else {
      targetRow = searchV.row;
    }

    var eRaw = sheetV.getRange(targetRow, 5).getValue();
    var fRaw = sheetV.getRange(targetRow, 6).getValue();
    var eVal = String(eRaw != null ? eRaw : "").trim().toLowerCase();
    var fVal = String(fRaw != null ? fRaw : "").trim().toLowerCase();
    var eHasJa = eVal === "ja";
    var fHasGummi = fVal === "vorhanden" || fVal === "da" || fVal.indexOf("vorhanden") !== -1;

    var needWssWrite = wssYes && (isNew || !eHasJa);
    var needGummiWrite = gummiYes && (isNew || !fHasGummi);
    if (!needWssWrite && !needGummiWrite) {
      return {
        success: true,
        skipped: true,
        message: "Vasold hatte die gewählten Werte bereits — nichts geändert."
      };
    }

    sheetV.getRange(targetRow, 1).setValue(stockId);
    sheetV.getRange(targetRow, 2).setValue(carol);
    sheetV.getRange(targetRow, 3).setValue(marke);
    sheetV.getRange(targetRow, 4).setValue(huVasold);
    if (needWssWrite) {
      sheetV.getRange(targetRow, 5).setValue("Ja");
    }
    if (needGummiWrite) {
      sheetV.getRange(targetRow, 6).setValue("Vorhanden");
    }

    var wroteEJa = needWssWrite;
    if (wroteEJa) {
      var curCom = String(sheetRef.getRange(refurbRow, 25).getValue() || "");
      if (!/wss\s+da\b/i.test(curCom)) {
        var wssCom2 = formatAnlieferungPartLines_(curCom ? "WSS da // " + curCom : "WSS da // ");
        sheetRef.getRange(refurbRow, 25).setValue(wssCom2);
        logKommentarVerlauf_(stockId, curCom, wssCom2, "wss", String(sheetRef.getRange(refurbRow, 28).getValue() || ""));
      }
    }

    SpreadsheetApp.flush();
    notifyWssGummiChat_(stockId, needWssWrite, needGummiWrite);
    var parts = [];
    if (needWssWrite) parts.push("WSS Ja");
    if (needGummiWrite) parts.push("Gummileiste");
    return {
      success: true,
      skipped: false,
      message: "Vasold WSS: " + parts.join(", ") + (isNew ? " (neue Zeile)" : " — Zeile aktualisiert"),
      stockId: stockId,
      isNew: isNew,
      row: targetRow
    };
  } catch (err) {
    return { success: false, message: "Fehler: " + err.message };
  }
}

function getWssEinbuchenLookup(stockId) {
  try {
    stockId = normalizeStockId(stockId);
    if (!stockId) return { success: false, message: "Keine Stock-ID" };

    var sheetRef = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Refurbisment List");
    if (!sheetRef) return { success: false, message: "Reiter 'Refurbisment List' fehlt!" };

    var lastRef = Math.max(2, sheetRef.getLastRow());
    var stockCol = sheetRef.getRange(1, 2, lastRef, 1).getValues();
    var refurbRow = -1;
    for (var ir = 1; ir < stockCol.length; ir++) {
      if (cellMatchesStockId(stockCol[ir][0], stockId)) {
        refurbRow = ir + 1;
        break;
      }
    }

    var carol = "", marke = "", huVasold = "";
    if (refurbRow !== -1) {
      carol = getSheetCarolUrl_(sheetRef, refurbRow) || String(sheetRef.getRange(refurbRow, 3).getValue() || "").trim();
      marke = String(sheetRef.getRange(refurbRow, 13).getValue() || "").trim();
      var wText = String(sheetRef.getRange(refurbRow, 23).getValue() || "");
      huVasold = huVasoldValueFromSchaedenText(wText);
    }

    var vasold = getVasoldWssSyncState(stockId);

    return {
      success: true,
      found: refurbRow !== -1,
      stockId: stockId,
      carolUrl: carol,
      markeModel: marke,
      huVasold: huVasold,
      vasoldRowFound: !!(vasold && vasold.rowFound),
      frontscheibeJa: !!(vasold && vasold.frontscheibeJa),
      gummileisteDa: !!(vasold && vasold.gummileisteDa)
    };
  } catch (err) {
    return { success: false, message: "Fehler: " + err.message };
  }
}

function processWssEinbuchenBooking(stockId, carolUrlOpt, markeOpt, wssJa, gummiDa) {
  try {
    stockId = normalizeStockId(stockId);
    if (!stockId) return { success: false, message: "Keine Stock-ID" };
    var wssYes = wssJa === true || wssJa === "true";
    var gummiYes = gummiDa === true || gummiDa === "true";
    if (!wssYes && !gummiYes) {
      return { success: false, message: "Bitte „WSS da“ und/oder „Gummileiste da“ auswählen." };
    }
    carolUrlOpt = String(carolUrlOpt || "").trim();
    markeOpt = String(markeOpt || "").trim();

    var sheetRef = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Refurbisment List");
    if (!sheetRef) return { success: false, message: "Reiter 'Refurbisment List' fehlt!" };

    var lastRef = Math.max(2, sheetRef.getLastRow());
    var stockCol = sheetRef.getRange(1, 2, lastRef, 1).getValues();
    var refurbRow = -1;
    for (var ir = 1; ir < stockCol.length; ir++) {
      if (cellMatchesStockId(stockCol[ir][0], stockId)) {
        refurbRow = ir + 1;
        break;
      }
    }

    var wText = refurbRow !== -1 ? String(sheetRef.getRange(refurbRow, 23).getValue() || "") : "";
    var carol = carolUrlOpt || (refurbRow !== -1 ? (getSheetCarolUrl_(sheetRef, refurbRow) || String(sheetRef.getRange(refurbRow, 3).getValue() || "").trim()) : "");
    var marke = markeOpt || (refurbRow !== -1 ? String(sheetRef.getRange(refurbRow, 13).getValue() || "").trim() : "");
    var huVasold = refurbRow !== -1 ? huVasoldValueFromSchaedenText(wText) : "";

    var ssV = SpreadsheetApp.openById(TAGESLISTE_SHEET_ID);
    var sheetV = ssV.getSheetByName(VASOLD_WSS_TAB);
    if (!sheetV) return { success: false, message: "Tab „" + VASOLD_WSS_TAB + "“ in Hemau Tageslisten nicht gefunden!" };

    var searchV = findRowFast(sheetV, ["stockid", "stock"], stockId);
    if (searchV.headerIdx === -1) {
      return { success: false, message: "Vasold WSS: Kopfzeile mit Stock-ID nicht gefunden!" };
    }

    var hdr1 = searchV.headerIdx + 1;
    var targetRow;
    var isNew = false;
    if (searchV.row === -1) {
      isNew = true;
      var lrV = sheetV.getLastRow();
      targetRow = Math.max(lrV, hdr1) + 1;
    } else {
      targetRow = searchV.row;
    }

    var eRaw = sheetV.getRange(targetRow, 5).getValue();
    var fRaw = sheetV.getRange(targetRow, 6).getValue();
    var eVal = String(eRaw != null ? eRaw : "").trim().toLowerCase();
    var fVal = String(fRaw != null ? fRaw : "").trim().toLowerCase();
    var eHasJa = eVal === "ja";
    var fHasGummi = fVal === "vorhanden" || fVal === "da" || fVal.indexOf("vorhanden") !== -1;

    var needWssWrite = wssYes && (isNew || !eHasJa);
    var needGummiWrite = gummiYes && (isNew || !fHasGummi);
    if (!needWssWrite && !needGummiWrite) {
      return {
        success: true,
        skipped: true,
        isNew: isNew,
        message: "Vasold hatte die gewählten Werte bereits — nichts geändert."
      };
    }

    sheetV.getRange(targetRow, 1).setValue(stockId);
    if (carol) sheetV.getRange(targetRow, 2).setValue(carol);
    if (marke) sheetV.getRange(targetRow, 3).setValue(marke);
    if (huVasold) sheetV.getRange(targetRow, 4).setValue(huVasold);
    if (needWssWrite) sheetV.getRange(targetRow, 5).setValue("Ja");
    if (needGummiWrite) sheetV.getRange(targetRow, 6).setValue("Vorhanden");

    if (needWssWrite && refurbRow !== -1) {
      var curCom = String(sheetRef.getRange(refurbRow, 25).getValue() || "");
      if (!/wss\s+da\b/i.test(curCom)) {
        var wssCom = formatAnlieferungPartLines_(curCom ? (curCom + " // WSS da //") : "WSS da //");
        sheetRef.getRange(refurbRow, 25).setValue(wssCom);
        logKommentarVerlauf_(stockId, curCom, wssCom, "wss", String(sheetRef.getRange(refurbRow, 28).getValue() || ""));
      }
    }

    SpreadsheetApp.flush();

    var wroteStock = String(sheetV.getRange(targetRow, 1).getValue() || "").trim();
    if (!cellMatchesStockId(wroteStock, stockId)) {
      return { success: false, message: "Vasold-Zeile nicht bestätigt." };
    }
    if (needWssWrite) {
      var wroteE = String(sheetV.getRange(targetRow, 5).getValue() || "").trim().toLowerCase();
      if (wroteE !== "ja") return { success: false, message: "Vasold: WSS „Ja“ nicht bestätigt." };
    }
    if (needGummiWrite) {
      var wroteF = String(sheetV.getRange(targetRow, 6).getValue() || "").trim().toLowerCase();
      var gummiOk = wroteF === "vorhanden" || wroteF === "da" || wroteF.indexOf("vorhanden") !== -1;
      if (!gummiOk) return { success: false, message: "Vasold: Gummileiste nicht bestätigt." };
    }
    if (needWssWrite && refurbRow !== -1) {
      var wroteCom = String(sheetRef.getRange(refurbRow, 25).getValue() || "");
      if (!/wss\s+da\b/i.test(wroteCom)) {
        return { success: false, message: "Refurbishment-Kommentar nicht bestätigt." };
      }
    }

    var chat = notifyWssGummiChat_(stockId, needWssWrite, needGummiWrite);
    var parts = [];
    if (needWssWrite) parts.push("WSS Ja");
    if (needGummiWrite) parts.push("Gummileiste");
    var baseMsg = "Vasold WSS: " + parts.join(", ") + (isNew ? " (neue Zeile)" : " — Zeile aktualisiert");
    if (!chat || !chat.success) {
      return {
        success: false,
        sheetsSaved: true,
        chatFailed: true,
        message: baseMsg + ". Chat fehlgeschlagen: " + ((chat && chat.message) || "unbekannt")
      };
    }
    var commentNote = "";
    if (needWssWrite && refurbRow !== -1) commentNote = " Kommentar: WSS da //.";
    else if (needWssWrite) commentNote = " Kein Refurbishment-Eintrag, Kommentar übersprungen.";
    return {
      success: true,
      skipped: false,
      isNew: isNew,
      stockId: stockId,
      row: targetRow,
      message: baseMsg + "." + commentNote + " Chat gesendet."
    };
  } catch (err) {
    return { success: false, message: "Fehler: " + err.message };
  }
}

function forceNotifyWssEinbuchenChat(stockId, wssSelected, gummiSelected) {
  try {
    stockId = normalizeStockId(stockId);
    if (!stockId) return { success: false, message: "Keine Stock-ID" };
    var wssYes = wssSelected === true || wssSelected === "true";
    var gummiYes = gummiSelected === true || gummiSelected === "true";
    if (!wssYes && !gummiYes) {
      return { success: false, message: "Nichts zum Senden ausgewählt." };
    }
    var chat = notifyWssGummiChat_(stockId, wssYes, gummiYes);
    if (!chat || !chat.success) {
      return { success: false, chatFailed: true, message: "Chat fehlgeschlagen: " + ((chat && chat.message) || "unbekannt") };
    }
    var parts = [];
    if (wssYes) parts.push("WSS Ja");
    if (gummiYes) parts.push("Gummileiste");
    return { success: true, message: "Chat-Nachricht gesendet: " + parts.join(", ") + "." };
  } catch (err) {
    return { success: false, message: "Fehler: " + err.message };
  }
}

  function onOpen() {
    SpreadsheetApp.getUi().createMenu('WMS')
      .addItem('Öffne Warehouse Management System', 'openWMS')
      .addToUi();
  }
  
  function include(filename) {
    return HtmlService.createHtmlOutputFromFile(filename).getContent();
  }

  function compareWmsAppVersion_(a, b) {
    var pa = String(a || "").split(".");
    var pb = String(b || "").split(".");
    var n = Math.max(pa.length, pb.length);
    for (var i = 0; i < n; i++) {
      var x = parseInt(pa[i], 10);
      var y = parseInt(pb[i], 10);
      if (isNaN(x)) x = 0;
      if (isNaN(y)) y = 0;
      if (x > y) return 1;
      if (x < y) return -1;
    }
    return 0;
  }

  function getWmsWebAppUrl_() {
    return (WMS_WEB_APP_URL && String(WMS_WEB_APP_URL).trim()) || ScriptApp.getService().getUrl() || "";
  }

  function checkWmsAppUpdate(clientVersion) {
    var serverVersion = String(WMS_APP_VERSION || "");
    return {
      updateAvailable: compareWmsAppVersion_(serverVersion, clientVersion) > 0,
      latestVersion: serverVersion,
      clientVersion: String(clientVersion || ""),
      url: getWmsWebAppUrl_(),
      changelog: String(WMS_APP_CHANGELOG || "")
    };
  }

  function getRegalScanAppUrl_() {
    var base = String(getWmsWebAppUrl_() || "").split("?")[0].split("#")[0];
    if (!base) return "";
    return base + "?page=regal";
  }

  function getCastAppUrl_(bind) {
    var base = String(getWmsWebAppUrl_() || "").split("?")[0].split("#")[0];
    if (!base) return "";
    var url = base + "?page=cast";
    var code = String(bind || "").trim().toUpperCase();
    if (code) url += "&bind=" + encodeURIComponent(code);
    return url;
  }

  function doGet(e) {
    var p = e && e.parameter || {};
    var page = String(p.page || p.view || "").toLowerCase();
    if (page === "regal" || page === "scan" || page === "regalscan") {
      return HtmlService.createHtmlOutputFromFile("WMS_RegalScan")
        .setTitle("Regal Scan")
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
        .addMetaTag("viewport", "width=device-width, initial-scale=1, viewport-fit=cover");
    }
    if (page === "cast" || page === "handy" || page === "mobilecast") {
      var ct = HtmlService.createTemplateFromFile("WMS_Cast");
      ct.bindCode = String(p.bind || p.code || "").trim().toUpperCase();
      ct.appUrl = getWmsWebAppUrl_();
      return ct.evaluate()
        .setTitle("WMS Cast")
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
        .addMetaTag("viewport", "width=device-width, initial-scale=1, viewport-fit=cover");
    }
    var mode = String(p.mode || 'standalone').toLowerCase();
    if (mode !== 'overlay' && mode !== 'standalone') mode = 'standalone';
    var t = HtmlService.createTemplateFromFile('WMS_App');
    t.mode = mode;
    t.appVersion = String(WMS_APP_VERSION || "");
    t.appUrl = getWmsWebAppUrl_();
    t.cacheNonce = String(Date.now());
    t.stripBoot = !!(p.wmsboot || p._wms_v);
    t.changelogHistoryJson = JSON.stringify(WMS_CHANGELOG_HISTORY || []);
    return t.evaluate()
      .setTitle('Warehouse Management System')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }

  function openWMS() {
    var url = getWmsWebAppUrl_();
    if (!url) {
      SpreadsheetApp.getUi().alert("Keine Web-App-URL. Bitte WMS_WEB_APP_URL setzen oder Web-App bereitstellen.");
      return;
    }
    var html = HtmlService.createHtmlOutput(
      "<!DOCTYPE html><html><body style=\"margin:0\"><script>" +
      "window.onload=function(){window.open(" + JSON.stringify(url) + ",\"_blank\");google.script.host.close();};" +
      "</script></body></html>"
    );
    SpreadsheetApp.getUi().showModalDialog(html, "Warehouse Management System");
  }

  function openRegalScan() {
    var url = getRegalScanAppUrl_();
    if (!url) {
      SpreadsheetApp.getUi().alert("Keine Web-App-URL. Bitte WMS_WEB_APP_URL setzen oder Web-App bereitstellen.");
      return;
    }
    var html = HtmlService.createHtmlOutput(
      "<!DOCTYPE html><html><body style=\"margin:0\"><script>" +
      "window.onload=function(){window.open(" + JSON.stringify(url) + ",\"_blank\");google.script.host.close();};" +
      "</script></body></html>"
    );
    SpreadsheetApp.getUi().showModalDialog(html, "Regal Scan");
  }

  function openCast() {
    var url = getCastAppUrl_("");
    if (!url) {
      SpreadsheetApp.getUi().alert("Keine Web-App-URL. Bitte WMS_WEB_APP_URL setzen oder Web-App bereitstellen.");
      return;
    }
    var html = HtmlService.createHtmlOutput(
      "<!DOCTYPE html><html><body style=\"margin:0\"><script>" +
      "window.onload=function(){window.open(" + JSON.stringify(url) + ",\"_blank\");google.script.host.close();};" +
      "</script></body></html>"
    );
    SpreadsheetApp.getUi().showModalDialog(html, "WMS Cast");
  }

  function applyTrackingDateIfEmpty(stockId) {
    try {
      stockId = normalizeStockId(stockId);
      if (!stockId) return { success: false, updated: false, message: "Keine Stock-ID" };
      var trackingSs = SpreadsheetApp.openById(TAGESLISTE_SHEET_ID);
      var sheet = trackingSs.getSheetByName("Stock ID extern Tracking");
      if (!sheet) return { success: false, updated: false, message: "Reiter 'Stock ID extern Tracking' fehlt!" };

      var lastRow = Math.max(2, sheet.getLastRow());
      var colRange = sheet.getRange(1, 1, lastRow, 1);
      var targetRow = -1;
      var finder = colRange.createTextFinder(stockId).matchEntireCell(false);
      var match = finder.findNext();
      var guard = 0;
      while (match && guard < 25) {
        guard++;
        if (cellMatchesStockId(match.getValue(), stockId)) {
          targetRow = match.getRow();
          break;
        }
        match = finder.findNext();
      }
      if (targetRow === -1) {
        var colVals = colRange.getValues();
        for (var i = 0; i < colVals.length; i++) {
          if (cellMatchesStockId(colVals[i][0], stockId)) {
            targetRow = i + 1;
            break;
          }
        }
      }
      if (targetRow === -1) {
        return { success: false, updated: false, message: "Stock-ID in Stock ID extern Tracking nicht gefunden!" };
      }

      var dateCell = sheet.getRange(targetRow, 9);
      var currentDate = String(dateCell.getValue() || "").trim();
      if (currentDate !== "") {
        return { success: true, updated: false, message: "Datum bereits gesetzt" };
      }
      var dateStr = Utilities.formatDate(new Date(), "Europe/Berlin", "dd.MM.yyyy");
      dateCell.setValue(dateStr);
      SpreadsheetApp.flush();
      return { success: true, updated: true, message: "Datum gesetzt" };
    } catch (err) {
      return { success: false, updated: false, message: "Tracking-Datum Fehler: " + (err && err.message ? err.message : String(err)) };
    }
  }
  
  function stelPushLookupKey_(keys, seen, raw) {
    var s = String(raw == null ? "" : raw).replace(/\s+/g, "").toUpperCase();
    if (!s || s.length < 6 || s.length > 48) return;
    if (/^(NEX|NLX|NEXIVE|HEMAU|AUTOHERO|STELLANTIS|DISTRIGO|DEUTSCHLAND|GMBH)$/.test(s)) return;
    if (/^\d{5}$/.test(s) || /^\d{1,2}:\d{2}$/.test(s)) return;
    if (seen[s]) return;
    seen[s] = true;
    keys.push(s);
    var noZero = s.replace(/^0+/, "");
    if (noZero && noZero.length >= 6 && noZero !== s && !seen[noZero]) {
      seen[noZero] = true;
      keys.push(noZero);
    }
    var intPart = s.split(/[.,]/)[0].replace(/^0+/, "");
    if (/^\d{6,14}$/.test(intPart) && !seen[intPart]) {
      seen[intPart] = true;
      keys.push(intPart);
    }
  }

  function stelLooksTracking_(v) {
    var t = String(v || "").replace(/\s+/g, "").toUpperCase();
    return t.length >= 16 && t.length <= 40 && /^\d{8,}[A-Z][A-Z0-9]{3,}$/.test(t);
  }

  function looksLikeNoxTracking_(v) {
    var t = String(v || "").replace(/\s+/g, "");
    return /^\d{18,28}$/.test(t);
  }

  function looksLikeUpsTracking_(v) {
    var t = String(v || "").replace(/\s+/g, "").toUpperCase();
    return /^1Z[A-Z0-9]{16}$/.test(t);
  }

  function stelStripPrefix_(s) {
    s = String(s || "").trim();
    s = s.replace(/^[\x1d\x1e]+/, "");
    s = s.replace(/^\\[0-9]{1,8}/, "");
    s = s.replace(/^\][A-Za-z0-9]{1,3}/, "");
    return s.trim();
  }

  function parseStellantisPayload_(raw) {
    var original = String(raw == null ? "" : raw).trim();
    if (!original) return null;
    var s = stelStripPrefix_(original);
    var upper = s.toUpperCase();
    var looksStel = /STELLANTIS|DISTRIGO|NEXIVE/.test(upper);

    var jsonStart = s.indexOf("[");
    var jsonEnd = s.lastIndexOf("]");
    if (jsonStart !== -1 && jsonEnd > jsonStart) {
      try {
        var arr = JSON.parse(s.substring(jsonStart, jsonEnd + 1));
        if (Object.prototype.toString.call(arr) === "[object Array]" && arr.length) {
          var hay = arr.join("|").toUpperCase();
          var tracking = String(arr[0] || "").replace(/\s+/g, "").toUpperCase();
          if (looksStel || /AUTOHERO/.test(hay) || stelLooksTracking_(tracking)) {
            var keys = [];
            var seen = {};
            stelPushLookupKey_(keys, seen, tracking);
            return { kind: "package", stockId: "", tracking: tracking, keys: keys };
          }
        }
      } catch (e0) {}
    }

    if (s.indexOf("|") !== -1 && (looksStel || /AUTOHERO/.test(upper))) {
      var parts = s.split("|");
      var stockId = "";
      var i;
      for (i = parts.length - 1; i >= 0; i--) {
        var p = String(parts[i] || "");
        var m = p.match(/\/\s*([A-Z]{2}\d{4,})\b/i) || p.match(/\b([A-Z]{2}\d{4,})\s+HEMAU\b/i);
        if (m && m[1]) { stockId = String(m[1]).toUpperCase(); break; }
      }
      var keys2 = [];
      var seen2 = {};
      var pick = [13, 14, 18, 19, 20];
      for (i = 0; i < pick.length; i++) {
        if (parts[pick[i]] != null) stelPushLookupKey_(keys2, seen2, parts[pick[i]]);
      }
      var lastBits = String(parts[parts.length - 1] || parts[parts.length - 2] || "").split("/")[0];
      stelPushLookupKey_(keys2, seen2, lastBits);
      return { kind: "label", stockId: stockId, tracking: "", keys: keys2 };
    }

    var compact = original.replace(/\s+/g, "").toUpperCase();
    if (stelLooksTracking_(compact)) {
      return { kind: "barcode", stockId: "", tracking: compact, keys: [compact] };
    }
    if (looksLikeNoxTracking_(compact)) {
      return { kind: "nox", stockId: "", tracking: compact, keys: [compact] };
    }
    if (looksLikeUpsTracking_(compact)) {
      return { kind: "ups", stockId: "", tracking: compact, keys: [compact] };
    }
    return null;
  }

  function lookupKeyMatchesQuery_(key, query) {
    var k = String(key || "").replace(/\s+/g, "").toUpperCase();
    var q = String(query || "").replace(/\s+/g, "").toUpperCase();
    if (!k || !q) return false;
    var k2 = k.replace(/^N4P/, "");
    var q2 = q.replace(/^N4P/, "");
    var k0 = k2.replace(/^0+/, "");
    var q0 = q2.replace(/^0+/, "");
    if (k === q || k2 === q2) return true;
    if (k0 && q0 && k0 === q0) return true;
    if (q0.length >= 6 && (k.indexOf(q) !== -1 || k.indexOf(q2) !== -1 || (k0 && k0.indexOf(q0) !== -1))) return true;
    if (k0.length >= 6 && q0.length >= 6 && q.indexOf(k0) !== -1) return true;
    return false;
  }

  function extractStockIdFromEmailText_(text) {
    var t = String(text || "");
    var m = t.match(/STOCK[\s_-]*ID\s*[:.]?\s*([A-Z]{2}\d{3,})/i);
    if (m && m[1]) return String(m[1]).replace(/\s+/g, "").toUpperCase();
    m = t.match(/\/([A-Z]{2}\d{4,})\b/);
    if (m && m[1]) return String(m[1]).replace(/\s+/g, "").toUpperCase();
    m = t.match(/\b([A-Z]{2}\d{4,})\s+HEMAU\b/i);
    if (m && m[1]) return String(m[1]).replace(/\s+/g, "").toUpperCase();
    m = t.match(/Ext\.?\s*Beleg(?:nr|nummer)?\.?[:\s]+([A-Z]{2,3}\d{4,8})\b/i);
    if (m && m[1]) return String(m[1]).replace(/\s+/g, "").toUpperCase();
    m = t.match(/Ihre\s*Referenz[:\s]+([A-Z]{2,3}[-]?\d{4,8})\b/i);
    if (m && m[1]) {
      var ref = String(m[1]).replace(/[\s-]+/g, "").toUpperCase();
      if (/^[A-Z]{2,3}\d{4,8}$/.test(ref)) return ref;
    }
    return "";
  }

  function hayContainsQuery_(hay, query) {
    var h = String(hay || "").toUpperCase().replace(/\s+/g, "");
    var q = String(query || "").toUpperCase().replace(/\s+/g, "");
    if (!h || !q) return false;
    if (h.indexOf(q) !== -1) return true;
    var q0 = q.replace(/^N4P/, "").replace(/^0+/, "");
    return !!(q0 && q0.length >= 6 && h.indexOf(q0) !== -1);
  }

  function searchOrderNumberInPackzettel_(query) {
    query = String(query || "").replace(/\s+/g, "").toUpperCase();
    if (!query || query.length < 6) return { found: false };
    try {
      var data = readPackzettelSheet_();
      var values = data && data.values ? data.values : [];
      var n4pMap = pzBuildN4pOrderToStockMap_(values);
      var i;
      for (i = 0; i < values.length; i++) {
        var row = values[i];
        var hay = [
          row[3], row[4], row[5], row[6], row[8], row[1], row[7], row[13]
        ].join(" ");
        if (!hayContainsQuery_(hay, query)) continue;
        var stockId = pzIsN4pRow_(row)
          ? pzN4pReferenzStock_(row)
          : (pzIsGettygoRow_(row) ? pzResolveGettygoStock_(row, n4pMap) : String(row[5] || "").trim());
        if (!stockId) {
          var fromText = extractStockIdFromEmailText_(hay);
          if (fromText) stockId = fromText;
        }
        if (!stockId) continue;
        return {
          found: true,
          stockId: normalizeStockId(stockId),
          message: "Gefunden via Belege",
          source: "packzettel"
        };
      }
    } catch (err) {}
    return { found: false };
  }

  function collectSearchQueries_(query) {
    var out = [];
    var seen = {};
    function add(v) {
      var s = String(v || "").replace(/\s+/g, "").toUpperCase();
      if (!s || s.length < 4 || s.length > 48 || seen[s]) return;
      seen[s] = true;
      out.push(s);
    }
    var parsed = parseStellantisPayload_(query);
    if (parsed) {
      if (parsed.stockId) add(parsed.stockId);
      if (parsed.tracking) add(parsed.tracking);
      if (parsed.keys) {
        var k;
        for (k = 0; k < parsed.keys.length; k++) add(parsed.keys[k]);
      }
      return { parsed: parsed, queries: out };
    }
    add(query);
    var compact = String(query || "").replace(/\s+/g, "").toUpperCase();
    add(compact);
    add(compact.replace(/^N4P/i, ""));
    add(compact.replace(/^N4P/i, "").replace(/^0+/, ""));
    return { parsed: parsed, queries: out };
  }

  function searchOrderNumberInGmailLookup_(query) {
    query = String(query || "").replace(/\s+/g, "").toUpperCase();
    if (!query) return { found: false, message: "Keine Suchanfrage" };

    var cleanQuery = query.replace(/^N4P/i, "");
    if (!cleanQuery || cleanQuery.length < 4) {
      return { found: false, message: "Suchanfrage zu kurz (min. 4 Zeichen)" };
    }

    var ss = SpreadsheetApp.openById(GMAIL_LOOKUP_SHEET_ID);
    var sheet = ss.getSheetByName(GMAIL_LOOKUP_TAB);
    if (!sheet || sheet.getLastRow() < 2) {
      return { found: false, message: "Gmail Lookup leer — Sync auf lager.hemau starten." };
    }

    var lastRow = sheet.getLastRow();
    var lastCol = Math.max(2, Math.min(4, sheet.getLastColumn()));
    var data = sheet.getRange(2, 1, lastRow, lastCol).getValues();
    for (var i = 0; i < data.length; i++) {
      var key = String(data[i][0] || "");
      var subject = lastCol >= 3 ? String(data[i][2] || "") : "";
      if (!lookupKeyMatchesQuery_(key, query) && !(subject && lookupKeyMatchesQuery_(subject.replace(/\s+/g, ""), query))) continue;
      var stockId = String(data[i][1] || "").trim();
      if (!stockId) continue;
      return {
        found: true,
        stockId: normalizeStockId(stockId),
        message: "Gefunden via Gmail Lookup",
        source: "gmail"
      };
    }

    return { found: false, message: "Bestellnummer '" + query + "' nicht in Gmail Lookup gefunden." };
  }

  function rememberStellantisTracking(tracking, stockId) {
    tracking = String(tracking || "").replace(/\s+/g, "").toUpperCase();
    stockId = normalizeStockId(stockId);
    if (!tracking || tracking.length < 10 || !stockId) return { success: false, message: "Keine Sendung/Stock-ID" };
    try {
      var ss = SpreadsheetApp.openById(GMAIL_LOOKUP_SHEET_ID);
      var sheet = ss.getSheetByName(GMAIL_LOOKUP_TAB);
      if (!sheet) return { success: false, message: "Gmail Lookup Tab fehlt" };
      var lastRow = sheet.getLastRow();
      if (lastRow >= 2) {
        var data = sheet.getRange(2, 1, lastRow, 2).getValues();
        var i;
        for (i = 0; i < data.length; i++) {
          var key = String(data[i][0] || "").replace(/\s+/g, "").toUpperCase();
          if (key !== tracking) continue;
          sheet.getRange(i + 2, 2).setValue(stockId);
          sheet.getRange(i + 2, 3).setValue("Stellantis Scan");
          sheet.getRange(i + 2, 4).setValue(new Date());
          SpreadsheetApp.flush();
          return { success: true, updated: true, tracking: tracking, stockId: stockId };
        }
      }
      sheet.appendRow([tracking, stockId, "Stellantis Scan", new Date()]);
      SpreadsheetApp.flush();
      return { success: true, updated: false, tracking: tracking, stockId: stockId };
    } catch (err) {
      return { success: false, message: err.message };
    }
  }

  function testGmailLookupFromWms() {
    var result = searchOrderNumberInGmailLookup_("2611233477");
    Logger.log(JSON.stringify(result, null, 2));
    return result;
  }

function mapNbHeaderCols_(header, layout) {
  var cols = {
    stock: -1,
    url: -1,
    typ: -1,
    teil: -1,
    artikel: -1,
    kommentar: -1,
    status: layout.statusCol - 1,
    lagerort: layout.lagerortCol - 1
  };
  for (var c = 0; c < header.length; c++) {
    var txt = String(header[c] || "").toLowerCase().replace(/[^a-z0-9äöüß]/g, "");
    if (cols.stock < 0 && txt.indexOf("stock") !== -1) cols.stock = c;
    if (cols.url < 0 && (txt.indexOf("carol") !== -1 || txt.indexOf("url") !== -1 || txt.indexOf("link") !== -1)) cols.url = c;
    if (cols.typ < 0 && (txt === "typ" || txt.indexOf("artder") !== -1 || txt.indexOf("beschreibung") !== -1)) cols.typ = c;
    if (cols.artikel < 0 && (txt.indexOf("artikelnr") !== -1 || txt.indexOf("artikelnummer") !== -1 || txt.indexOf("teilenr") !== -1)) cols.artikel = c;
    if (cols.teil < 0 && (txt.indexOf("ersatzteil") !== -1 || txt.indexOf("benennung") !== -1 || txt === "teil")) cols.teil = c;
    if (cols.kommentar < 0 && (txt.indexOf("kommentar") !== -1 || txt.indexOf("notiz") !== -1 || txt.indexOf("bemerkung") !== -1 || txt.indexOf("anmerkung") !== -1)) cols.kommentar = c;
  }
  return cols;
}

function loadNachbestellungGrid_() {
  var ss = SpreadsheetApp.openById(NACHBESTELL_SHEET_ID);
  var sheet = ss.getSheetByName(NACHBESTELL_TAB);
  if (!sheet) return null;
  var layout = findNachbestellungSheetLayout(sheet);
  var lastRow = Math.max(2, sheet.getLastRow());
  var lastCol = Math.max(1, Math.min(80, sheet.getLastColumn()));
  var data = sheet.getRange(1, 1, lastRow, lastCol).getValues();
  var headerIdx = layout.headerRow - 1;
  var header = data[headerIdx];
  var cols = mapNbHeaderCols_(header, layout);
  if (cols.stock < 0) {
    for (var bc = 0; bc < header.length; bc++) {
      var sample = String(data[headerIdx + 1] ? data[headerIdx + 1][bc] : "").trim();
      if (/^[A-Z]{2}\d{4,}/.test(sample)) { cols.stock = bc; break; }
    }
  }
  if (cols.stock < 0) return null;
  return { ss: ss, sheet: sheet, layout: layout, lastCol: lastCol, data: data, headerIdx: headerIdx, cols: cols };
}

function getNbCarolUrl_(sheet, row, urlCol1) {
  if (!sheet || !(row > 0) || !(urlCol1 > 0)) return "";
  var cell = sheet.getRange(row, urlCol1);
  return carolUrlFromSheetParts_(cell.getRichTextValue(), cell.getFormula(), cell.getValue());
}

function searchNachbestellungByQuery_(query) {
  query = String(query || "").replace(/\s+/g, "").toUpperCase();
  if (!query || query.length < 4) return { found: false };
  var cleanQuery = query.replace(/^N4P/i, "");
  var grid = loadNachbestellungGrid_();
  if (!grid) return { found: false };
  var cols = grid.cols;
  var openHit = null;
  var anyHit = null;
  for (var i = grid.headerIdx + 1; i < grid.data.length; i++) {
    var row = grid.data[i];
    var stockId = normalizeStockId(row[cols.stock]);
    if (!stockId) continue;
    var closed = nachbestellungIsClosedStatus(cols.status >= 0 ? row[cols.status] : "");
    var hay = "";
    for (var c = 0; c < row.length; c++) {
      hay += String(row[c] || "").replace(/\s+/g, "").toUpperCase();
    }
    var hit = stockId === query || hay.indexOf(query) !== -1 || (cleanQuery.length >= 4 && hay.indexOf(cleanQuery) !== -1);
    if (!hit) continue;
    var pack = { found: true, stockId: stockId, message: "Gefunden in Nachbestellung", source: "nachbestellung" };
    if (!closed && !openHit) openHit = pack;
    if (!anyHit) anyHit = pack;
  }
  return openHit || anyHit || { found: false };
}

function fetchWmsDataFromNachbestellung_(stockId, includeClosed) {
  var want = normalizeStockId(stockId);
  if (!want) return { success: false };
  var grid = loadNachbestellungGrid_();
  if (!grid) return { success: false };
  var cols = grid.cols;
  var openRows = [];
  var anyRows = [];
  for (var i = grid.headerIdx + 1; i < grid.data.length; i++) {
    if (!cellMatchesStockId(grid.data[i][cols.stock], want)) continue;
    var rec = { idx: i, row: i + 1, data: grid.data[i] };
    anyRows.push(rec);
    if (!nachbestellungIsClosedStatus(cols.status >= 0 ? grid.data[i][cols.status] : "")) openRows.push(rec);
  }
  var use = (includeClosed || !openRows.length) ? anyRows : openRows;
  if (!use.length) return { success: false };

  var typs = [];
  var artikels = [];
  var teils = [];
  var comments = [];
  var regal = "";
  var status = "";
  var carolUrl = "";
  var u;
  for (u = 0; u < use.length; u++) {
    var d = use[u].data;
    if (cols.typ >= 0 && String(d[cols.typ] || "").trim()) typs.push(String(d[cols.typ]).trim());
    if (cols.artikel >= 0 && String(d[cols.artikel] || "").trim()) artikels.push(String(d[cols.artikel]).trim());
    if (cols.teil >= 0 && String(d[cols.teil] || "").trim()) teils.push(String(d[cols.teil]).trim());
    if (cols.kommentar >= 0 && String(d[cols.kommentar] || "").trim()) comments.push(String(d[cols.kommentar]).trim());
    if (!regal && cols.lagerort >= 0) {
      var rk = normalizeRegalKeyForCount(d[cols.lagerort]);
      regal = rk || nachbestellungRegalUiFromCell(d[cols.lagerort]);
    }
    if (!status && cols.status >= 0) status = String(d[cols.status] || "").trim();
    if (!carolUrl && cols.url >= 0) carolUrl = String(d[cols.url] || "").trim();
  }
  var commentText = comments.length ? comments.join("\n") : teils.join("\n");
  return {
    success: true,
    source: "nachbestellung",
    carolUrl: carolUrl,
    schaeden: typs.join("\n"),
    kommBestellung: artikels.join("\n"),
    kommAnlieferung: commentText,
    status: status,
    regal: regal,
    reifenStatus: "",
    markeModel: ""
  };
}

function saveNachbestellungKommentarUndRegal_(stockId, text, regal, expectedKommentar, expectedRegal, includeClosed) {
  var want = normalizeStockId(stockId);
  if (!want) return null;
  var grid = loadNachbestellungGrid_();
  if (!grid) return null;
  var cols = grid.cols;
  var openRows = [];
  var anyRows = [];
  var r;
  for (r = grid.headerIdx + 1; r < grid.data.length; r++) {
    if (!cellMatchesStockId(grid.data[r][cols.stock], want)) continue;
    var rec = { idx: r, row: r + 1, data: grid.data[r] };
    anyRows.push(rec);
    if (!nachbestellungIsClosedStatus(cols.status >= 0 ? grid.data[r][cols.status] : "")) openRows.push(rec);
  }
  var use = (includeClosed || !openRows.length) ? anyRows : openRows;
  if (!use.length) return null;

  var currentComments = [];
  var currentRegal = "";
  for (r = 0; r < use.length; r++) {
    var d0 = use[r].data;
    if (cols.kommentar >= 0 && String(d0[cols.kommentar] || "").trim()) currentComments.push(String(d0[cols.kommentar]).trim());
    else if (cols.teil >= 0 && String(d0[cols.teil] || "").trim()) currentComments.push(String(d0[cols.teil]).trim());
    if (!currentRegal && cols.lagerort >= 0) {
      currentRegal = normalizeRegalKeyForCount(d0[cols.lagerort]) || nachbestellungRegalUiFromCell(d0[cols.lagerort]);
    }
  }
  var joinedComment = currentComments.join("\n");
  var sheetRegalKey = normalizeRegalKeyForCount(currentRegal) || String(currentRegal || "").trim();
  var expRegalKey = normalizeRegalKeyForCount(expectedRegal) || String(expectedRegal || "").trim();
  var regalNorm = String(regal || "").trim();
  var wantRegalKey = normalizeRegalKeyForCount(regalNorm) || regalNorm;
  text = formatAnlieferungPartLines_(text);
  if (formatAnlieferungPartLines_(joinedComment || "") !== formatAnlieferungPartLines_(expectedKommentar == null ? joinedComment : expectedKommentar)
      || sheetRegalKey !== expRegalKey) {
    var commentAlready = (text == null) || (formatAnlieferungPartLines_(joinedComment || "") === text);
    var regalAlready = !wantRegalKey || (sheetRegalKey === wantRegalKey);
    if (commentAlready && regalAlready) {
      return {
        success: true,
        alreadySaved: true,
        message: "Nachbestellung bereits gespeichert.",
        savedKommentar: joinedComment,
        savedRegal: regalNorm || currentRegal,
        source: "nachbestellung"
      };
    }
    return buildConcurrencyConflict_(joinedComment, currentRegal);
  }

  if (regalNorm) {
    var nbRegal = assignRegalToNachbestellungen_(want, regalNorm);
    if (nbRegal && nbRegal.success === false) {
      return { success: false, message: nbRegal.message || "Nachbestellung Regal fehlgeschlagen" };
    }
  }

  if (cols.kommentar >= 0 && text != null) {
    for (r = 0; r < use.length; r++) {
      grid.sheet.getRange(use[r].row, cols.kommentar + 1).setValue(text);
    }
    SpreadsheetApp.flush();
  }

  var msg = regalNorm
    ? "Nachbestellung gespeichert."
    : "Nachbestellung gespeichert.";
  if (regalNorm) msg = "Nachbestellung: Regal gespeichert.";
  if (cols.kommentar >= 0) msg = regalNorm ? "Nachbestellung: Kommentar und Regal gespeichert." : "Nachbestellung: Kommentar gespeichert.";
  return {
    success: true,
    message: msg,
    savedKommentar: text,
    savedRegal: regalNorm || currentRegal,
    source: "nachbestellung"
  };
}

  function searchByOrderNumber(query) {
    try {
      var pack = collectSearchQueries_(query);
      var parsed = pack.parsed;
      if (parsed && parsed.stockId && /^[A-Z]{2}\d{3,}/i.test(parsed.stockId)) {
        return {
          found: true,
          stockId: normalizeStockId(parsed.stockId),
          message: "Gefunden im Stellantis-Label",
          source: "stellantis-label"
        };
      }

      var queries = pack.queries || [];
      if (!queries.length) {
        var raw = String(query || "").replace(/\s+/g, "").toUpperCase();
        if (raw) queries = [raw];
      }
      var minLenOk = false;
      var qi;
      for (qi = 0; qi < queries.length; qi++) {
        if (queries[qi] && queries[qi].length >= 4) { minLenOk = true; break; }
      }
      if (!minLenOk) return { found: false, message: "Suchanfrage zu kurz (min. 4 Zeichen)" };

      var ss = SpreadsheetApp.getActiveSpreadsheet();
      var sheet = ss.getSheetByName("Refurbisment List");
      if (!sheet) return { found: false, message: "Reiter 'Refurbisment List' fehlt!" };

      var lastRow = Math.max(2, sheet.getLastRow());
      var kommData = sheet.getRange(1, 24, lastRow, 1).getValues();
      var stockData = sheet.getRange(1, 2, lastRow, 1).getValues();

      for (qi = 0; qi < queries.length; qi++) {
        var q = queries[qi];
        if (!q || q.length < 4) continue;
        var q0 = q.replace(/^N4P/i, "").replace(/^0+/, "");
        for (var i = 1; i < kommData.length; i++) {
          var cellText = String(kommData[i][0] || "").replace(/\s+/g, "").toUpperCase();
          if (!cellText) continue;
          if (cellText.indexOf(q) !== -1 || (q0.length >= 4 && cellText.indexOf(q0) !== -1) || lookupKeyMatchesQuery_(cellText, q)) {
            var stockId = String(stockData[i][0] || "").trim();
            if (stockId) {
              return { found: true, stockId: stockId, message: "Gefunden via Bestellnummer in Zeile " + (i + 1), source: "sheet" };
            }
          }
        }
      }

      for (qi = 0; qi < queries.length; qi++) {
        if (!queries[qi] || queries[qi].length < 4) continue;
        var gmailHit = searchOrderNumberInGmailLookup_(queries[qi]);
        if (gmailHit && gmailHit.found && gmailHit.stockId) return gmailHit;
      }

      for (qi = 0; qi < queries.length; qi++) {
        if (!queries[qi] || queries[qi].length < 4) continue;
        var nbHit = searchNachbestellungByQuery_(queries[qi]);
        if (nbHit && nbHit.found && nbHit.stockId) return nbHit;
      }

      for (qi = 0; qi < queries.length; qi++) {
        if (!queries[qi] || queries[qi].length < 6) continue;
        var pzHit = searchOrderNumberInPackzettel_(queries[qi]);
        if (pzHit && pzHit.found && pzHit.stockId) return pzHit;
      }

      var shown = queries[0] || String(query || "");
      return { found: false, message: "Sendung/Bestellnummer '" + shown + "' weder im Sheet, Gmail Lookup, Nachbestellung noch in Belegen gefunden." };
    } catch (err) {
      return { found: false, message: "Fehler: " + err.message };
    }
  }

  function fetchWmsData(stockId, source) {
    try {
      stockId = normalizeStockId(stockId);
      source = String(source || "").toLowerCase();
      if (!stockId) return { success: false, message: "Keine Stock-ID" };
      if (source === "nachbestellung") {
        var forced = fetchWmsDataFromNachbestellung_(stockId, true);
        if (forced && forced.success) return forced;
        return { success: false, message: "Stock-ID nicht in Nachbestellung gefunden!" };
      }
  
      var ss = SpreadsheetApp.getActiveSpreadsheet();
      var sheet = ss.getSheetByName("Refurbisment List");
      if (!sheet) return { success: false, message: "Reiter 'Refurbisment List' fehlt!" };
  
      var lastRow = Math.max(2, sheet.getLastRow());
      var stockColData = sheet.getRange(1, 2, lastRow, 1).getValues();
      var result = { success: false };
      var hitRow = -1;

      for (var s = 1; s < stockColData.length; s++) {
        if (cellMatchesStockId(stockColData[s][0], stockId)) {
          hitRow = s + 1;
          break;
        }
      }
  
      if (hitRow > 0) {
        var rowData = sheet.getRange(hitRow, 1, 1, 30).getValues()[0];
        result.success = true;
        result.source = "refurbishment";
        result.carolUrl = getSheetCarolUrl_(sheet, hitRow) || String(rowData[2] || "").trim();
        result.schaeden = String(rowData[22] || "");
        result.kommBestellung = String(rowData[23] || "");
        result.kommAnlieferung = String(rowData[24] || "");
        result.status = String(rowData[25] || "");
        result.regal = String(rowData[27] || "");
        result.reifenStatus = String(rowData[29] || "");
        result.markeModel = String(rowData[12] || "");
        return result;
      }

      result.message = "Stock-ID in Refurbisment List nicht gefunden!";
      return result;
    } catch (err) {
      return { success: false, message: err.message };
    }
  }

function getActiveUserEmail_() {
  try {
    var email = Session.getActiveUser().getEmail();
    if (email) return email;
    return Session.getEffectiveUser().getEmail() || "unbekannt";
  } catch (e) {
    return "unbekannt";
  }
}

var WMS_STOCK_LOCK_TTL_SEC = 60;
var WMS_STOCK_LOCK_STALE_MS = 45000;
var WMS_STOCK_LOCK_PREFIX = "wmsLock:";

function stockEditLockKey_(stockId) {
  return WMS_STOCK_LOCK_PREFIX + normalizeStockId(stockId);
}

function parseStockEditLock_(raw) {
  var s = String(raw || "");
  if (!s) return null;
  var pipe = s.indexOf("|");
  if (pipe < 0) return { email: s, ts: 0 };
  return {
    email: s.substring(0, pipe),
    ts: parseInt(s.substring(pipe + 1), 10) || 0
  };
}

function encodeStockEditLock_(email) {
  return String(email || "unbekannt") + "|" + Date.now();
}

function isStockEditLockStale_(existing) {
  if (!existing) return true;
  if (!existing.ts) return true;
  return (Date.now() - existing.ts) > WMS_STOCK_LOCK_STALE_MS;
}

function claimStockEditLock(stockId) {
  try {
    stockId = normalizeStockId(stockId);
    if (!stockId) return { success: false, message: "Keine Stock-ID" };
    var email = getActiveUserEmail_();
    var cache = CacheService.getScriptCache();
    var key = stockEditLockKey_(stockId);
    var existing = parseStockEditLock_(cache.get(key));
    if (existing && existing.email && existing.email !== email && !isStockEditLockStale_(existing)) {
      return { success: true, occupied: true, email: existing.email, stockId: stockId };
    }
    cache.put(key, encodeStockEditLock_(email), WMS_STOCK_LOCK_TTL_SEC);
    return { success: true, occupied: false, email: email, stockId: stockId };
  } catch (err) {
    return { success: false, message: err.message || String(err) };
  }
}

function heartbeatStockEditLock(stockId) {
  try {
    stockId = normalizeStockId(stockId);
    if (!stockId) return { success: false, message: "Keine Stock-ID" };
    var email = getActiveUserEmail_();
    var cache = CacheService.getScriptCache();
    var key = stockEditLockKey_(stockId);
    var existing = parseStockEditLock_(cache.get(key));
    if (existing && existing.email && existing.email !== email && !isStockEditLockStale_(existing)) {
      return { success: true, occupied: true, email: existing.email, stockId: stockId };
    }
    cache.put(key, encodeStockEditLock_(email), WMS_STOCK_LOCK_TTL_SEC);
    return { success: true, occupied: false, email: email, stockId: stockId };
  } catch (err) {
    return { success: false, message: err.message || String(err) };
  }
}

function releaseStockEditLock(stockId) {
  try {
    stockId = normalizeStockId(stockId);
    if (!stockId) return { success: false, message: "Keine Stock-ID" };
    var email = getActiveUserEmail_();
    var cache = CacheService.getScriptCache();
    var key = stockEditLockKey_(stockId);
    var existing = parseStockEditLock_(cache.get(key));
    if (existing && existing.email && existing.email !== email && !isStockEditLockStale_(existing)) {
      return { success: true, released: false, email: existing.email, stockId: stockId };
    }
    cache.remove(key);
    return { success: true, released: true, stockId: stockId };
  } catch (err) {
    return { success: false, message: err.message || String(err) };
  }
}

function forceTakeoverStockEditLock(stockId) {
  try {
    stockId = normalizeStockId(stockId);
    if (!stockId) return { success: false, message: "Keine Stock-ID" };
    var email = getActiveUserEmail_();
    var cache = CacheService.getScriptCache();
    var key = stockEditLockKey_(stockId);
    var existing = parseStockEditLock_(cache.get(key));
    var previousEmail = (existing && existing.email) ? existing.email : "";
    cache.put(key, encodeStockEditLock_(email), WMS_STOCK_LOCK_TTL_SEC);
    return {
      success: true,
      occupied: false,
      takenOver: true,
      email: email,
      previousEmail: previousEmail,
      stockId: stockId
    };
  } catch (err) {
    return { success: false, message: err.message || String(err) };
  }
}

var WMS_CAST_TTL_SEC = 180;
var WMS_CAST_JOB_TTL_SEC = 90;
var WMS_CAST_PHONE_STALE_MS = 75000;
var WMS_CAST_PC_STALE_MS = 75000;
var WMS_CAST_BIND_CHARS = "23456789ABCDEFGHJKLMNPQRSTUVWXYZ";

function castEmailNorm_(email) {
  return String(email || "").trim().toLowerCase();
}

function castWsKey_(wsId) {
  return "castW:" + String(wsId || "");
}

function castEmailKey_(email) {
  return "castE:" + castEmailNorm_(email);
}

function castBindKey_(bind) {
  return "castB:" + String(bind || "").toUpperCase();
}

function castJobKey_(wsId) {
  return "castJ:" + String(wsId || "");
}

function castParseJson_(raw) {
  if (!raw) return null;
  try {
    return JSON.parse(String(raw));
  } catch (e) {
    return null;
  }
}

function castRand_(chars, len) {
  var s = "";
  var n = len || 8;
  var alphabet = chars || "abcdefghijklmnopqrstuvwxyz0123456789";
  for (var i = 0; i < n; i++) {
    s += alphabet.charAt(Math.floor(Math.random() * alphabet.length));
  }
  return s;
}

function castSanitizeWsId_(wsId) {
  return String(wsId || "").replace(/[^a-zA-Z0-9_-]/g, "").slice(0, 32);
}

function castSanitizeBind_(bind) {
  return String(bind || "").trim().toUpperCase().replace(/[^A-Z0-9]/g, "").slice(0, 8);
}

function castReadWs_(cache, wsId) {
  if (!wsId) return null;
  var rec = castParseJson_(cache.get(castWsKey_(wsId)));
  if (!rec || !rec.wsId) return null;
  return rec;
}

function castWriteWs_(cache, rec) {
  if (!rec || !rec.wsId) return;
  cache.put(castWsKey_(rec.wsId), JSON.stringify(rec), WMS_CAST_TTL_SEC);
  if (rec.email) cache.put(castEmailKey_(rec.email), rec.wsId, WMS_CAST_TTL_SEC);
  if (rec.bind) cache.put(castBindKey_(rec.bind), rec.wsId, WMS_CAST_TTL_SEC);
}

function castReadJob_(cache, wsId) {
  return castParseJson_(cache.get(castJobKey_(wsId)));
}

function castWriteJob_(cache, wsId, job) {
  if (!wsId) return;
  if (!job) {
    cache.remove(castJobKey_(wsId));
    return;
  }
  cache.put(castJobKey_(wsId), JSON.stringify(job), WMS_CAST_JOB_TTL_SEC);
}

function castPhoneConnected_(rec) {
  if (!rec || !rec.phoneAt) return false;
  return (Date.now() - Number(rec.phoneAt || 0)) < WMS_CAST_PHONE_STALE_MS;
}

function castPcAlive_(rec) {
  if (!rec || !rec.pcAt) return false;
  return (Date.now() - Number(rec.pcAt || 0)) < WMS_CAST_PC_STALE_MS;
}

function castOwnWs_(rec, email) {
  return !!(rec && rec.email && rec.email === castEmailNorm_(email));
}

function castPublicState_(rec, job, extra) {
  rec = rec || {};
  extra = extra || {};
  var out = {
    success: true,
    wsId: rec.wsId || "",
    email: rec.email || "",
    bind: rec.bind || "",
    castUrl: rec.bind ? getCastAppUrl_(rec.bind) : getCastAppUrl_(""),
    connected: castPhoneConnected_(rec),
    phoneOk: castPhoneConnected_(rec),
    pcOk: castPcAlive_(rec),
    phoneAt: rec.phoneAt || 0,
    pcAt: rec.pcAt || 0,
    job: job || null
  };
  if (extra.claimed) out.claimed = true;
  if (extra.message) out.message = extra.message;
  return out;
}

function castPcHeartbeat(wsId) {
  try {
    wsId = castSanitizeWsId_(wsId);
    if (!wsId) return { success: false, message: "Keine Session" };
    var email = castEmailNorm_(getActiveUserEmail_());
    if (!email || email === "unbekannt") return { success: false, message: "Kein Google-Konto" };
    var cache = CacheService.getScriptCache();
    var rec = castReadWs_(cache, wsId);
    if (!rec || rec.email !== email) {
      rec = {
        wsId: wsId,
        email: email,
        bind: castRand_(WMS_CAST_BIND_CHARS, 6),
        pcAt: Date.now(),
        phoneAt: 0
      };
    } else {
      rec.pcAt = Date.now();
      rec.email = email;
      if (!rec.bind) rec.bind = castRand_(WMS_CAST_BIND_CHARS, 6);
    }
    castWriteWs_(cache, rec);
    var job = castReadJob_(cache, wsId);
    var claimed = false;
    if (job && job.status === "queued") {
      job.status = "running";
      job.claimedAt = Date.now();
      castWriteJob_(cache, wsId, job);
      claimed = true;
    }
    return castPublicState_(rec, job, { claimed: claimed });
  } catch (err) {
    return { success: false, message: err.message || String(err) };
  }
}

function castPcLeave(wsId) {
  try {
    wsId = castSanitizeWsId_(wsId);
    if (!wsId) return { success: false, message: "Keine Session" };
    var email = castEmailNorm_(getActiveUserEmail_());
    var cache = CacheService.getScriptCache();
    var rec = castReadWs_(cache, wsId);
    if (rec && rec.email && rec.email !== email) {
      return { success: false, message: "Fremde Session" };
    }
    cache.remove(castWsKey_(wsId));
    cache.remove(castJobKey_(wsId));
    if (rec && rec.bind) cache.remove(castBindKey_(rec.bind));
    if (rec && rec.email && String(cache.get(castEmailKey_(rec.email)) || "") === wsId) {
      cache.remove(castEmailKey_(rec.email));
    }
    return { success: true };
  } catch (err) {
    return { success: false, message: err.message || String(err) };
  }
}

function castDropPhone(wsId) {
  try {
    wsId = castSanitizeWsId_(wsId);
    if (!wsId) return { success: false, message: "Keine Session" };
    var email = castEmailNorm_(getActiveUserEmail_());
    var cache = CacheService.getScriptCache();
    var rec = castReadWs_(cache, wsId);
    if (!rec || !castOwnWs_(rec, email)) return { success: false, message: "Session ungültig" };
    rec.phoneAt = 0;
    rec.pcAt = Date.now();
    castWriteWs_(cache, rec);
    return castPublicState_(rec, null);
  } catch (err) {
    return { success: false, message: err.message || String(err) };
  }
}

function castPhoneJoin(bind) {
  try {
    var email = castEmailNorm_(getActiveUserEmail_());
    if (!email || email === "unbekannt") return { success: false, message: "Kein Google-Konto am Handy" };
    var cache = CacheService.getScriptCache();
    var code = castSanitizeBind_(bind);
    var wsId = "";
    if (code) wsId = String(cache.get(castBindKey_(code)) || "");
    if (!wsId) wsId = String(cache.get(castEmailKey_(email)) || "");
    if (!wsId) return { success: false, message: "Kein PC verbunden. QR im WMS-Menü scannen." };
    var rec = castReadWs_(cache, wsId);
    if (!rec || !castPcAlive_(rec)) return { success: false, message: "PC-Session offline. WMS am PC öffnen." };
    if (!castOwnWs_(rec, email)) return { success: false, message: "Anderes Google-Konto. Mit dem Konto vom PC anmelden." };
    rec.phoneAt = Date.now();
    castWriteWs_(cache, rec);
    return castPublicState_(rec, castReadJob_(cache, rec.wsId));
  } catch (err) {
    return { success: false, message: err.message || String(err) };
  }
}

function castPhoneHeartbeat(wsId) {
  try {
    wsId = castSanitizeWsId_(wsId);
    if (!wsId) return { success: false, message: "Keine Session" };
    var email = castEmailNorm_(getActiveUserEmail_());
    var cache = CacheService.getScriptCache();
    var rec = castReadWs_(cache, wsId);
    if (!rec || !castOwnWs_(rec, email)) return { success: false, message: "Session ungültig. Neu verbinden." };
    if (!castPcAlive_(rec)) return { success: false, pcOk: false, message: "PC-Session offline." };
    rec.phoneAt = Date.now();
    castWriteWs_(cache, rec);
    return castPublicState_(rec, castReadJob_(cache, wsId));
  } catch (err) {
    return { success: false, message: err.message || String(err) };
  }
}

function castPhoneLeave(wsId) {
  try {
    wsId = castSanitizeWsId_(wsId);
    if (!wsId) return { success: true };
    var email = castEmailNorm_(getActiveUserEmail_());
    var cache = CacheService.getScriptCache();
    var rec = castReadWs_(cache, wsId);
    if (rec && castOwnWs_(rec, email)) {
      rec.phoneAt = 0;
      castWriteWs_(cache, rec);
    }
    return { success: true };
  } catch (err) {
    return { success: false, message: err.message || String(err) };
  }
}

function castEnqueueJob(wsId, type, payload) {
  try {
    wsId = castSanitizeWsId_(wsId);
    type = String(type || "").trim().toLowerCase();
    payload = payload || {};
    if (!wsId) return { success: false, message: "Keine Session" };
    if (type !== "dymo" && type !== "carol" && type !== "open" && type !== "werkstatt" && type !== "nbprocess") return { success: false, message: "Unbekannter Befehl" };
    var email = castEmailNorm_(getActiveUserEmail_());
    var cache = CacheService.getScriptCache();
    var rec = castReadWs_(cache, wsId);
    if (!rec || !castOwnWs_(rec, email)) return { success: false, message: "Session ungültig" };
    if (!castPcAlive_(rec)) return { success: false, message: "PC nicht verbunden" };
    rec.phoneAt = Date.now();
    castWriteWs_(cache, rec);
    var existing = castReadJob_(cache, wsId);
    if (existing && (existing.status === "queued" || existing.status === "running")) {
      return { success: false, message: "PC arbeitet noch an einem Befehl" };
    }
    var stockId = normalizeStockId(payload.stockId);
    if (!stockId) return { success: false, message: "Keine Stock-ID" };
    var copies = parseInt(payload.copies, 10);
    if (isNaN(copies) || copies < 1) copies = 1;
    if (copies > 9) copies = 9;
    var comment = String(payload.comment == null ? "" : payload.comment);
    if (comment.length > 2500) comment = comment.substring(0, 2500);
    var src = String(payload.source || "").toLowerCase() === "nachbestellung" ? "nachbestellung" : (String(payload.source || "").toLowerCase() === "refurbishment" ? "refurbishment" : "");
    if (type === "carol" && !comment.trim() && src !== "nachbestellung") return { success: false, message: "Bitte erst Kommentar eintragen" };
    var teil = String(payload.teil == null ? "" : payload.teil);
    if (teil.length > 400) teil = teil.substring(0, 400);
    var typ = String(payload.typ == null ? "" : payload.typ);
    if (typ.length > 200) typ = typ.substring(0, 200);
    var job = {
      id: castRand_("abcdefghijklmnopqrstuvwxyz0123456789", 10),
      type: type,
      stockId: stockId,
      copies: copies,
      comment: comment,
      carolUrl: String(payload.carolUrl || "").trim(),
      expectedKommentar: payload.expectedKommentar == null ? undefined : String(payload.expectedKommentar),
      expectedRegal: payload.expectedRegal == null ? undefined : String(payload.expectedRegal),
      source: src,
      doCarol: !!payload.doCarol || type === "carol",
      doDymo: !!payload.doDymo || type === "dymo",
      doWerkstatt: !!payload.doWerkstatt || type === "werkstatt",
      teil: teil,
      typ: typ,
      status: "queued",
      at: Date.now(),
      result: null,
      message: ""
    };
    var printB64 = String(payload.printB64 || "");
    if (printB64 && (JSON.stringify(job).length + printB64.length) < 90000) {
      job.printB64 = printB64;
    }
    castWriteJob_(cache, wsId, job);
    return { success: true, job: job };
  } catch (err) {
    return { success: false, message: err.message || String(err) };
  }
}

function castAckJob(wsId, jobId, ok, message) {
  try {
    wsId = castSanitizeWsId_(wsId);
    jobId = String(jobId || "");
    if (!wsId || !jobId) return { success: false, message: "Kein Job" };
    var email = castEmailNorm_(getActiveUserEmail_());
    var cache = CacheService.getScriptCache();
    var rec = castReadWs_(cache, wsId);
    if (!rec || !castOwnWs_(rec, email)) return { success: false, message: "Session ungültig" };
    var job = castReadJob_(cache, wsId);
    if (!job || String(job.id) !== jobId) return { success: true, missing: true };
    job.status = "done";
    job.result = ok ? "ok" : "err";
    job.message = String(message || "");
    job.doneAt = Date.now();
    castWriteJob_(cache, wsId, job);
    rec.pcAt = Date.now();
    castWriteWs_(cache, rec);
    return { success: true, job: job };
  } catch (err) {
    return { success: false, message: err.message || String(err) };
  }
}

function buildConcurrencyConflict_(currentKommentar, currentRegal) {
  return {
    success: false,
    conflict: true,
    currentKommentar: String(currentKommentar == null ? "" : currentKommentar),
    currentRegal: String(currentRegal == null ? "" : currentRegal).trim(),
    message: "Konflikt: Ein Kollege hat Kommentar/Regal bereits geändert. Daten neu geladen – bitte prüfen und erneut speichern."
  };
}

function readRefurbRowState_(sheet, row) {
  var vals = sheet.getRange(row, 25, 1, 4).getValues()[0];
  var bg = String(sheet.getRange(row, 25).getBackground() || "");
  return {
    kommentar: String(vals[0] == null ? "" : vals[0]),
    farbe: bg,
    status: String(vals[1] == null ? "" : vals[1]),
    regal: String(vals[3] == null ? "" : vals[3]).trim()
  };
}

function readRefurbPriorSnapshot_(sheet, row) {
  return readRefurbRowState_(sheet, row);
}

function joergPanikRestore(stockId, snapshot) {
  stockId = normalizeStockId(stockId);
  snapshot = snapshot || {};
  if (!stockId) return { success: false, message: "Keine Stock-ID" };
  var locked = withRefurbStockLock_(stockId, function() {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Refurbisment List");
    if (!sheet) return { success: false, message: "Reiter 'Refurbisment List' fehlt!" };
    var lastRow = Math.max(2, sheet.getLastRow());
    var data = sheet.getRange(1, 2, lastRow, 1).getValues();
    var i;
    for (i = 1; i < data.length; i++) {
      if (!cellMatchesStockId(data[i][0], stockId)) continue;
      var row = i + 1;
      var beforeRegal = String(sheet.getRange(row, 28).getValue() || "").trim();
      var kommentar = String(snapshot.kommentar == null ? "" : snapshot.kommentar);
      var farbe = String(snapshot.farbe || "").trim();
      var status = String(snapshot.status == null ? "" : snapshot.status);
      var regal = String(snapshot.regal == null ? "" : snapshot.regal).trim();
      sheet.getRange(row, 25, 1, 2).setValues([[kommentar, status]]);
      if (/^#[0-9a-fA-F]{6}$/.test(farbe)) sheet.getRange(row, 25).setBackground(farbe);
      sheet.getRange(row, 28).setValue(regal);
      SpreadsheetApp.flush();
      var verify = sheet.getRange(row, 25, 1, 4).getValues()[0];
      var checkKommentar = String(verify[0] == null ? "" : verify[0]);
      var checkStatus = String(verify[1] == null ? "" : verify[1]);
      var checkRegal = String(verify[3] == null ? "" : verify[3]).trim();
      if (checkKommentar !== kommentar || checkStatus !== status || checkRegal !== regal) {
        return { success: false, message: "Zurücksetzen nicht verifiziert" };
      }
      return {
        success: true,
        beforeRegal: beforeRegal,
        savedKommentar: kommentar,
        savedRegal: regal
      };
    }
    return { success: false, message: "Stock-ID nicht gefunden!" };
  });
  if (!locked || !locked.success) return locked || { success: false, message: "Zurücksetzen fehlgeschlagen" };
  var verlaufEntry = logPanikVerlauf_(stockId, locked.beforeRegal);
  return {
    success: true,
    message: stockId + " zurückgesetzt (Kommentar, Farbe, Status, Regal).",
    savedKommentar: locked.savedKommentar,
    savedRegal: locked.savedRegal,
    verlaufEntry: verlaufEntry
  };
}

function formatAnlieferungPartLines_(text) {
  var s = String(text == null ? "" : text).replace(/\r\n/g, "\n").replace(/\r/g, "\n");
  s = s.replace(/(^|[^:])\/\/[ \t]*\n+[ \t]*/g, "$1//\n");
  s = s.replace(/(^|[^:])\/\/[ \t]+(?=\S)/g, "$1//\n");
  s = s.replace(/(^|[^:])\/\/(?=\S)/g, "$1//\n");
  return s;
}

function baselinesMatch_(sheetKommentar, sheetRegal, expectedKommentar, expectedRegal) {
  if (expectedKommentar === undefined && expectedRegal === undefined) return true;
  var expC = formatAnlieferungPartLines_(expectedKommentar);
  var expR = String(expectedRegal == null ? "" : expectedRegal).trim();
  var curC = formatAnlieferungPartLines_(sheetKommentar);
  var curR = String(sheetRegal == null ? "" : sheetRegal).trim();
  return expC === curC && expR === curR;
}

var WMS_REFURB_LOCK_PREFIX = "wmsRefurbWriteLock:";
var WMS_REFURB_LOCK_TTL_SEC = 35;

function withRefurbStockLock_(stockId, fn) {
  var sid = normalizeStockId(stockId || "");
  var key = WMS_REFURB_LOCK_PREFIX + (sid || "__GLOBAL__");
  var token = String(Date.now()) + "-" + Math.random().toString(36).slice(2, 10);
  var cache = null;
  try { cache = CacheService.getScriptCache(); } catch (e) { cache = null; }
  var acquired = false;
  var deadline = Date.now() + 20000;

  if (cache) {
    while (Date.now() < deadline) {
      var scriptLock = null;
      var gotScriptLock = false;
      try {
        scriptLock = LockService.getScriptLock();
        gotScriptLock = scriptLock.tryLock(2500);
      } catch (lockErr) {
        gotScriptLock = false;
      }
      try {
        var cur = cache.get(key);
        if (!cur) {
          cache.put(key, token, WMS_REFURB_LOCK_TTL_SEC);
          acquired = true;
        }
      } catch (cacheErr) {
        acquired = true;
      } finally {
        if (gotScriptLock && scriptLock) {
          try { scriptLock.releaseLock(); } catch (relErr) {}
        }
      }
      if (acquired) break;
      Utilities.sleep(250 + Math.floor(Math.random() * 200));
    }
    if (!acquired) {
      return { success: false, message: "Speichern für " + (sid || "Auftrag") + " gerade beschäftigt – bitte kurz erneut versuchen" };
    }
  }

  try {
    return fn();
  } catch (err) {
    return { success: false, message: "Fehler: " + (err.message || String(err)) };
  } finally {
    if (cache && acquired) {
      try {
        if (cache.get(key) === token) cache.remove(key);
      } catch (rmErr) {}
    }
  }
}

function formatVerlaufTimestamp_(date) {
  return Utilities.formatDate(date || new Date(), "Europe/Berlin", "dd.MM.yyyy HH:mm");
}

function verlaufTimestampStr_(v) {
  if (v instanceof Date || Object.prototype.toString.call(v) === "[object Date]") {
    return formatVerlaufTimestamp_(v);
  }
  var s = String(v || "").trim();
  if (!s) return "";
  if (/^\d{2}\.\d{2}\.\d{4} \d{2}:\d{2}$/.test(s)) return s;
  try {
    var d = new Date(s);
    if (!isNaN(d.getTime())) return formatVerlaufTimestamp_(d);
  } catch (e) {}
  return s.replace(/\s*GMT[^\)]*(\([^)]*\))?/gi, "").trim();
}

function computeKommentarVerlaufDelta_(oldText, newText) {
  var oldT = String(oldText == null ? "" : oldText);
  var newT = String(newText == null ? "" : newText);
  if (oldT === newT) return null;

  if (newT.length > oldT.length && newT.indexOf(oldT) === 0) {
    return newT.substring(oldT.length);
  }
  if (oldT.length > newT.length && oldT.indexOf(newT) === 0) {
    return "-" + oldT.substring(newT.length);
  }
  if (oldT.length > 0 && newT.length > oldT.length && newT.slice(-oldT.length) === oldT) {
    return "+" + newT.substring(0, newT.length - oldT.length);
  }
  if (oldT.length > 0 && newT.length < oldT.length && oldT.slice(-newT.length) === newT) {
    return "-" + oldT.substring(0, oldT.length - newT.length);
  }

  var pi = 0;
  var maxP = Math.min(oldT.length, newT.length);
  while (pi < maxP && oldT.charAt(pi) === newT.charAt(pi)) pi++;

  var oRem = oldT.length - pi;
  var nRem = newT.length - pi;
  var si = 0;
  while (si < oRem && si < nRem && oldT.charAt(oldT.length - 1 - si) === newT.charAt(newT.length - 1 - si)) si++;

  var removed = oldT.substring(pi, oldT.length - si);
  var added = newT.substring(pi, newT.length - si);
  var parts = [];
  if (removed) parts.push("-" + removed);
  if (added) parts.push("+" + added);
  if (parts.length) return parts.join(" ");
  return newT;
}

function getKommentarVerlaufSpreadsheet_() {
  if (!KOMMENTAR_VERLAUF_SHEET_ID) return null;
  return SpreadsheetApp.openById(KOMMENTAR_VERLAUF_SHEET_ID);
}

function getKommentarVerlaufSheet_() {
  var ss = getKommentarVerlaufSpreadsheet_();
  if (!ss) return null;
  var sheet = ss.getSheetByName(KOMMENTAR_VERLAUF_TAB);
  if (!sheet) sheet = ss.getSheets()[0];
  return sheet || null;
}

var WMS_VERLAUF_HDR_CACHE_KEY = "wms_verlauf_hdr_ok_v1";

function ensureKommentarVerlaufSheet_() {
  var sheet = getKommentarVerlaufSheet_();
  if (!sheet) return null;
  var cache = null;
  try { cache = CacheService.getScriptCache(); } catch (e) { cache = null; }
  if (cache) {
    try {
      if (cache.get(WMS_VERLAUF_HDR_CACHE_KEY) === "1") return sheet;
    } catch (e2) {}
  }
  var hdr = sheet.getRange(1, 1, 1, 6).getValues()[0];
  var header = String(hdr[0] || "").trim();
  if (sheet.getLastRow() < 1 || header === "") {
    sheet.getRange(1, 1, 1, 6).setValues([["Zeitstempel", "Stock-ID", "Email", "Änderung", "Aktion", "Regal"]]);
    sheet.setFrozenRows(1);
  } else if (!String(hdr[5] || "").trim()) {
    sheet.getRange(1, 6).setValue("Regal");
  }
  if (cache) {
    try { cache.put(WMS_VERLAUF_HDR_CACHE_KEY, "1", 21600); } catch (e3) {}
  }
  return sheet;
}

function logKommentarAndRegalVerlauf_(stockId, oldText, newText, commentAction, fromRegal, toRegal, regalAction) {
  try {
    stockId = normalizeStockId(stockId);
    if (!stockId) return { verlaufEntry: null, verlaufRegalEntry: null };
    var delta = computeKommentarVerlaufDelta_(oldText, newText);
    var hasComment = delta !== null && delta !== "";
    var fromTxt = verlaufRegalBadgeLabel_(fromRegal);
    var toTxt = toRegal ? verlaufRegalBadgeLabel_(toRegal) : fromTxt;
    var hasRegal = !!toRegal && fromTxt !== toTxt;
    if (!hasComment && !hasRegal) return { verlaufEntry: null, verlaufRegalEntry: null };
    var sheet = ensureKommentarVerlaufSheet_();
    if (!sheet) return { verlaufEntry: null, verlaufRegalEntry: null };
    var tsStr = formatVerlaufTimestamp_(new Date());
    var email = getActiveUserEmail_();
    var rows = [];
    var verlaufEntry = null;
    var verlaufRegalEntry = null;
    if (hasComment) {
      var actC = String(commentAction || "speichern");
      rows.push([tsStr, stockId, email, delta, actC, fromTxt]);
      verlaufEntry = { ts: tsStr, stockId: stockId, email: email, text: delta, action: actC, regal: fromTxt };
    }
    if (hasRegal) {
      var actR = String(regalAction || "speichern+regal");
      var textR = "von " + fromTxt + " nach " + toTxt;
      rows.push([tsStr, stockId, email, textR, actR, fromTxt]);
      verlaufRegalEntry = { ts: tsStr, stockId: stockId, email: email, text: textR, action: actR, regal: fromTxt };
    }
    if (rows.length === 1) {
      sheet.appendRow(rows[0]);
    } else if (rows.length > 1) {
      var startRow = Math.max(2, sheet.getLastRow() + 1);
      sheet.getRange(startRow, 1, rows.length, 6).setValues(rows);
    }
    return { verlaufEntry: verlaufEntry, verlaufRegalEntry: verlaufRegalEntry };
  } catch (e) {
    return { verlaufEntry: null, verlaufRegalEntry: null };
  }
}

function verlaufRegalBadgeLabel_(raw) {
  var norm = normalizeRegalKeyForCount(raw);
  if (norm) return norm;
  var s = String(raw || "").trim();
  if (!s) return "kein Platz";
  return s;
}

function logRegalVerlauf_(stockId, fromRegal, toRegal, action) {
  try {
    stockId = normalizeStockId(stockId);
    if (!stockId) return null;
    var fromTxt = verlaufRegalBadgeLabel_(fromRegal);
    var toTxt = verlaufRegalBadgeLabel_(toRegal);
    if (fromTxt === toTxt) return null;
    var sheet = ensureKommentarVerlaufSheet_();
    if (!sheet) return null;
    var tsStr = formatVerlaufTimestamp_(new Date());
    var email = getActiveUserEmail_();
    var text = "von " + fromTxt + " nach " + toTxt;
    var regalLabel = fromTxt;
    sheet.appendRow([tsStr, stockId, email, text, action || "speichern+regal", regalLabel]);
    return { ts: tsStr, stockId: stockId, email: email, text: text, action: action || "speichern+regal", regal: regalLabel };
  } catch (e) {
    return null;
  }
}

function logKommentarVerlauf_(stockId, oldText, newText, action, previousRegal) {
  try {
    stockId = normalizeStockId(stockId);
    action = String(action || "speichern");
    if (!stockId) return null;
    var delta = computeKommentarVerlaufDelta_(oldText, newText);
    if (delta === null || delta === "") return null;
    var sheet = ensureKommentarVerlaufSheet_();
    if (!sheet) return null;
    var tsStr = formatVerlaufTimestamp_(new Date());
    var email = getActiveUserEmail_();
    var regalLabel = previousRegal === undefined ? "" : verlaufRegalBadgeLabel_(previousRegal);
    sheet.appendRow([tsStr, stockId, email, delta, action, regalLabel]);
    return { ts: tsStr, stockId: stockId, email: email, text: delta, action: action, regal: regalLabel };
  } catch (e) {
    return null;
  }
}

function logReifenVerlauf_(stockId, text, previousRegal) {
  try {
    stockId = normalizeStockId(stockId);
    if (!stockId || !text) return null;
    var sheet = ensureKommentarVerlaufSheet_();
    if (!sheet) return null;
    var tsStr = formatVerlaufTimestamp_(new Date());
    var email = getActiveUserEmail_();
    var regalLabel = verlaufRegalBadgeLabel_(previousRegal);
    sheet.appendRow([tsStr, stockId, email, text, "reifen-annahme", regalLabel]);
    return { ts: tsStr, stockId: stockId, email: email, text: text, action: "reifen-annahme", regal: regalLabel };
  } catch (e) {
    return null;
  }
}

function logPanikVerlauf_(stockId, previousRegal) {
  try {
    stockId = normalizeStockId(stockId);
    if (!stockId) return null;
    var sheet = ensureKommentarVerlaufSheet_();
    if (!sheet) return null;
    var tsStr = formatVerlaufTimestamp_(new Date());
    var email = getActiveUserEmail_();
    var regalLabel = verlaufRegalBadgeLabel_(previousRegal);
    var text = "Jörg Panik — zurückgesetzt";
    sheet.appendRow([tsStr, stockId, email, text, "panik", regalLabel]);
    return { ts: tsStr, stockId: stockId, email: email, text: text, action: "panik", regal: regalLabel };
  } catch (e) {
    return null;
  }
}

function getKommentarVerlaufCachePayload() {
  try {
    if (!KOMMENTAR_VERLAUF_SHEET_ID) {
      return { success: true, version: Date.now(), rows: [], configured: false };
    }
    var sheet = getKommentarVerlaufSheet_();
    if (!sheet || sheet.getLastRow() < 2) {
      return { success: true, version: Date.now(), rows: [], configured: true };
    }
    var lastRow = sheet.getLastRow();
    var data = sheet.getRange(2, 1, lastRow, 6).getValues();
    var rows = [];
    var i;
    for (i = data.length - 1; i >= 0; i--) {
      var r = data[i];
      var sid = normalizeStockId(r[1]);
      if (!sid) continue;
      rows.push([
        sid,
        verlaufTimestampStr_(r[0]),
        String(r[2] || ""),
        String(r[3] || ""),
        String(r[4] || "speichern"),
        String(r[5] || "")
      ]);
    }
    return { success: true, version: Date.now(), rows: rows, configured: true };
  } catch (err) {
    return { success: false, message: err.message, rows: [], configured: !!KOMMENTAR_VERLAUF_SHEET_ID };
  }
}

function getRefurbishmentCachePayload() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName("Refurbisment List");
    if (!sheet) return { success: false, message: "Reiter 'Refurbisment List' fehlt!" };

    var lastRow = Math.max(2, sheet.getLastRow());
    var rowCount = Math.max(1, lastRow - 1);
    var rawRows = [];
    var carolRich = [];
    var carolFormulas = [];
    if (lastRow >= 2) {
      rawRows = sheet.getRange(2, 1, rowCount, 30).getValues();
      carolRich = sheet.getRange(2, 3, rowCount, 1).getRichTextValues();
      carolFormulas = sheet.getRange(2, 3, rowCount, 1).getFormulas();
    }
    var rows = [];
    var ri;
    for (ri = 0; ri < rawRows.length; ri++) {
      var r = rawRows[ri];
      var carolCell = carolUrlFromSheetParts_(
        carolRich[ri] ? carolRich[ri][0] : null,
        carolFormulas[ri] ? carolFormulas[ri][0] : "",
        r[2]
      );
      rows.push([
        r[1], carolCell, r[22], r[23], r[24], r[25], r[27], r[29], r[12]
      ]);
    }

    var gmailLookup = [];
    try {
      var lookupSs = SpreadsheetApp.openById(GMAIL_LOOKUP_SHEET_ID);
      var lookupSheet = lookupSs.getSheetByName(GMAIL_LOOKUP_TAB);
      if (lookupSheet && lookupSheet.getLastRow() >= 2) {
        var lookupLastRow = lookupSheet.getLastRow();
        gmailLookup = lookupSheet.getRange(2, 1, lookupLastRow, 2).getValues();
      }
    } catch (lookupErr) {}

    return {
      success: true,
      version: Date.now(),
      lastRow: lastRow,
      rows: rows,
      gmailLookup: gmailLookup
    };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

  function packzettelDateStr_(v) {
    if (v instanceof Date || Object.prototype.toString.call(v) === "[object Date]") {
      return Utilities.formatDate(new Date(v), "Europe/Berlin", "dd.MM.yyyy HH:mm");
    }
    return String(v || "");
  }

  function pzRowPlainText_(row) {
    var plain = [row[4], row[8], row[12], row[13]].join("\n");
    return plain.replace(/<[^>]+>/g, " ").replace(/&nbsp;/gi, " ").replace(/\s+/g, " ");
  }

  function pzIsWorkshopStockId_(v) {
    var s = normalizeStockId(v);
    if (!/^[A-Z]{2,3}\d{3,8}$/.test(s)) return "";
    if (/^N4P/.test(s) || /^(PDE|RDE)/.test(s)) return "";
    return s;
  }

  function pzWorkshopIdsIn_(text) {
    var re = /(?:^|[^A-Z0-9])([A-Z]{2,3})\s?(\d{3,8})(?!\d)/ig;
    var out = [];
    var seen = {};
    var m;
    while ((m = re.exec(String(text || "")))) {
      var id = pzIsWorkshopStockId_(String(m[1] || "") + String(m[2] || ""));
      if (!id || seen[id]) continue;
      seen[id] = true;
      out.push(id);
    }
    return out;
  }

  function pzIdsAfterLabel_(plain, labelRe) {
    var re = new RegExp(labelRe, "ig");
    var out = [];
    var seen = {};
    var m;
    while ((m = re.exec(plain))) {
      var tail = plain.slice(m.index + m[0].length, m.index + m[0].length + 180);
      var ids = pzWorkshopIdsIn_(tail);
      for (var i = 0; i < ids.length; i++) {
        if (seen[ids[i]]) continue;
        seen[ids[i]] = true;
        out.push(ids[i]);
      }
    }
    return out;
  }

  function pzPickWorkshopId_(candidates, prefer) {
    var i;
    if (prefer) {
      for (i = 0; i < candidates.length; i++) {
        if (candidates[i] === prefer) return prefer;
      }
    }
    return candidates.length ? candidates[0] : "";
  }

  function pzN4pReferenzStock_(row) {
    if (!pzIsN4pRow_(row)) return "";
    var plain = pzRowPlainText_(row);
    var refs = pzIdsAfterLabel_(plain, "referenz\\s*-?\\s*(?:nummer|nr\\.?)\\b");
    var ihre = pzIdsAfterLabel_(plain, "ihre\\s+referenz\\b");
    var kzList = pzIdsAfterLabel_(plain, "kennzeichen\\b");
    var kz = kzList.length ? kzList[0] : "";
    var labeled = refs.concat(ihre);
    var picked = pzPickWorkshopId_(labeled, kz);
    if (picked) return picked;
    var storedRef = pzIsWorkshopStockId_(row && row[4]);
    var storedStock = pzIsWorkshopStockId_(row && row[5]);
    if (kz && (storedRef === kz || storedStock === kz)) return kz;
    if (storedRef) return storedRef;
    if (storedStock) return storedStock;
    if (kz) return kz;
    return "";
  }

  function pzN4pKennzeichen_(row) {
    var plain = pzRowPlainText_(row);
    var kzList = pzIdsAfterLabel_(plain, "kennzeichen\\b");
    if (kzList.length) return kzList[0];
    return pzIsWorkshopStockId_(row && row[6]);
  }

  function packzettelRowLight_(row, rowNumber, n4pMap) {
    var isN4 = pzIsN4pRow_(row);
    var isGg = !isN4 && pzIsGettygoRow_(row);
    var refStock = isN4 ? pzN4pReferenzStock_(row) : "";
    var ggStock = isGg ? pzResolveGettygoStock_(row, n4pMap) : "";
    var kennzeichen = String(row[6] || "").trim();
    var shownStock = isN4
      ? (refStock || String(row[5] || "").trim())
      : (isGg ? (ggStock || String(row[5] || "").trim()) : String(row[5] || "").trim());
    return {
      row: rowNumber,
      messageDate: packzettelDateStr_(row[0]),
      source: String(row[1] || ""),
      kind: String(row[2] || ""),
      orderNumber: String(row[3] || "").trim(),
      referenceNumber: refStock || String(row[4] || "").trim(),
      stockId: shownStock,
      kennzeichen: kennzeichen,
      orderDate: String(row[7] || "").trim(),
      subject: String(row[8] || "").trim(),
      previewUrl: String(row[10] || "").trim(),
      downloadUrl: String(row[11] || "").trim()
    };
  }

  function pzDedupByOrder_(entries) {
    var seen = {};
    var out = [];
    for (var i = 0; i < entries.length; i++) {
      var on = String(entries[i].orderNumber || "").toUpperCase().replace(/\s+/g, "");
      if (on) {
        if (seen[on]) continue;
        seen[on] = true;
      }
      out.push(entries[i]);
    }
    return out;
  }

  function readPackzettelSheet_() {
    var ss = SpreadsheetApp.openById(GMAIL_LOOKUP_SHEET_ID);
    var sheet = ss.getSheetByName(PACKZETTEL_TAB);
    if (!sheet || sheet.getLastRow() < 2) return { sheet: null, values: [] };
    var lastRow = sheet.getLastRow();
    return { sheet: sheet, values: sheet.getRange(2, 1, lastRow - 1, 15).getValues() };
  }

  function packzettelRowMatchesQuery_(row, query, resolvedStock) {
    if (!query) return true;
    var haystack = [
      row[3], row[4], row[5], row[6], row[8], row[1], row[7], row[12], row[13], resolvedStock || ""
    ].join(" ").toLowerCase().replace(/\s+/g, "");
    return haystack.indexOf(query) !== -1;
  }

  function getPackzettelList(query) {
    try {
      var q = String(query || "").toLowerCase().replace(/\s+/g, "");
      var data = readPackzettelSheet_();
      var values = data.values;
      var n4pMap = pzBuildN4pOrderToStockMap_(values);
      var matched = [];
      for (var i = 0; i < values.length; i++) {
        var row = values[i];
        if (!String(row[8] || "").trim() && !String(row[9] || "").trim() && !String(row[3] || "").trim()) continue;
        var resolvedStock = pzIsGettygoRow_(row) ? pzResolveGettygoStock_(row, n4pMap) : "";
        if (!packzettelRowMatchesQuery_(row, q, resolvedStock)) continue;
        matched.push(packzettelRowLight_(row, i + 2, n4pMap));
      }
      matched.sort(function(a, b) {
        return String(b.messageDate).localeCompare(String(a.messageDate));
      });
      matched = pzDedupByOrder_(matched);
      return { success: true, entries: matched.slice(0, 200), total: matched.length };
    } catch (err) {
      return { success: false, message: err.message, entries: [] };
    }
  }

  function getPackzettelForStock(stockId) {
    try {
      var want = normalizeStockId(stockId);
      if (!want) return { success: true, entries: [], count: 0 };
      var data = readPackzettelSheet_();
      var values = data.values;
      var n4pMap = pzBuildN4pOrderToStockMap_(values);
      var out = [];
      for (var i = 0; i < values.length; i++) {
        var row = values[i];
        if (pzIsN4pRow_(row)) {
          if (pzN4pReferenzStock_(row) === want) out.push(packzettelRowLight_(row, i + 2, n4pMap));
          continue;
        }
        if (pzIsGettygoRow_(row)) {
          if (pzResolveGettygoStock_(row, n4pMap) === want) out.push(packzettelRowLight_(row, i + 2, n4pMap));
          continue;
        }
        var idNorm = normalizeStockId(row[5]);
        var rawHas = row[13] && normalizeStockId(row[13]).indexOf(want) !== -1;
        var subjHas = row[8] && normalizeStockId(row[8]).indexOf(want) !== -1;
        if (idNorm === want || rawHas || subjHas) out.push(packzettelRowLight_(row, i + 2, n4pMap));
      }
      out.sort(function(a, b) {
        return String(b.messageDate).localeCompare(String(a.messageDate));
      });
      out = pzDedupByOrder_(out);
      return { success: true, entries: out, count: out.length };
    } catch (err) {
      return { success: false, message: err.message, entries: [] };
    }
  }

  function getPackzettelForKeys(keys) {
    try {
      var normKeys = [];
      var seen = {};
      for (var k = 0; k < (keys || []).length; k++) {
        var nk = String(keys[k] || "").toUpperCase().replace(/\s+/g, "");
        if (nk.length >= 4 && !seen[nk]) { seen[nk] = true; normKeys.push(nk); }
      }
      if (!normKeys.length) return { success: true, entries: [], count: 0 };

      var data = readPackzettelSheet_();
      var values = data.values;
      var n4pMap = pzBuildN4pOrderToStockMap_(values);
      var out = [];
      for (var i = 0; i < values.length; i++) {
        var row = values[i];
        if (pzIsN4pRow_(row)) {
          var refStock = pzN4pReferenzStock_(row);
          var orderKey = String(row[3] || "").toUpperCase().replace(/\s+/g, "");
          var hitN4 = false;
          for (var n = 0; n < normKeys.length; n++) {
            if (refStock && refStock === normKeys[n]) { hitN4 = true; break; }
            if (orderKey && orderKey === normKeys[n]) { hitN4 = true; break; }
          }
          if (hitN4) out.push(packzettelRowLight_(row, i + 2, n4pMap));
          continue;
        }
        if (pzIsGettygoRow_(row)) {
          var ggStock = pzResolveGettygoStock_(row, n4pMap);
          var ggHay = [row[3], row[4], row[5], row[8], row[13], ggStock]
            .join(" ").toUpperCase().replace(/\s+/g, "");
          var hitGg = false;
          for (var g = 0; g < normKeys.length; g++) {
            if ((ggStock && ggStock === normKeys[g]) || ggHay.indexOf(normKeys[g]) !== -1) { hitGg = true; break; }
          }
          if (hitGg) out.push(packzettelRowLight_(row, i + 2, n4pMap));
          continue;
        }
        var haystack = [row[3], row[4], row[5], row[8], row[13]]
          .join(" ").toUpperCase().replace(/\s+/g, "");
        var hit = false;
        for (var j = 0; j < normKeys.length; j++) {
          if (haystack.indexOf(normKeys[j]) !== -1) { hit = true; break; }
        }
        if (hit) out.push(packzettelRowLight_(row, i + 2, n4pMap));
      }
      out.sort(function(a, b) {
        return String(b.messageDate).localeCompare(String(a.messageDate));
      });
      out = pzDedupByOrder_(out);
      return { success: true, entries: out, count: out.length };
    } catch (err) {
      return { success: false, message: err.message, entries: [], count: 0 };
    }
  }

  function getPackzettelDoc(rowNumber) {
    try {
      var n = parseInt(rowNumber, 10);
      if (!n || n < 2) return { success: false, message: "Ungültige Zeile" };
      var ss = SpreadsheetApp.openById(GMAIL_LOOKUP_SHEET_ID);
      var sheet = ss.getSheetByName(PACKZETTEL_TAB);
      if (!sheet || n > sheet.getLastRow()) return { success: false, message: "Beleg nicht gefunden" };
      var row = sheet.getRange(n, 1, 1, 15).getValues()[0];
      return {
        success: true,
        kind: String(row[2] || ""),
        previewUrl: String(row[10] || "").trim(),
        downloadUrl: String(row[11] || "").trim(),
        bodyHtml: String(row[12] || ""),
        rawText: String(row[13] || "")
      };
    } catch (err) {
      return { success: false, message: err.message };
    }
  }

function pzIsGettygoRow_(row) {
  if (String((row && row[2]) || "") === "wm-order") return false;
  var source = String((row && row[1]) || "").toLowerCase();
  if (source.indexOf("gettygo") !== -1) return true;
  var raw = String((row && row[13]) || "");
  if (/gettygo\s+gmbh/i.test(raw) && /lieferscheinnummer/i.test(raw) && !/herstellername/i.test(raw)) return true;
  return false;
}

function pzIsN4pRow_(row) {
  if (String((row && row[2]) || "") === "wm-order") return false;
  if (pzIsGettygoRow_(row)) return false;
  var source = String((row && row[1]) || "").toLowerCase();
  var order = String((row && row[3]) || "").toUpperCase().replace(/\s+/g, "");
  var raw = String((row && row[13]) || "").toUpperCase();
  if (source.indexOf("n4.parts") !== -1 || source.indexOf("n4parts") !== -1) return true;
  if (/^N4P\d{4,}/.test(order)) return true;
  if (/\bN4P\d{4,}/.test(raw)) return true;
  return false;
}

function pzBuildN4pOrderToStockMap_(values) {
  var byOrder = {};
  function put(key, sid) {
    var k = String(key || "").replace(/\s+/g, "").toUpperCase();
    if (!k || k.length < 5 || !sid) return;
    if (!byOrder[k]) byOrder[k] = sid;
  }
  for (var i = 0; i < (values || []).length; i++) {
    var row = values[i];
    if (!pzIsN4pRow_(row)) continue;
    var sid = pzN4pReferenzStock_(row);
    if (!sid) continue;
    var text = [row[3], row[4], row[8], row[13]].join("\n");
    var n4s = text.match(/N4P\s?\d{4,}/gi) || [];
    for (var j = 0; j < n4s.length; j++) {
      var full = String(n4s[j]).replace(/\s+/g, "").toUpperCase();
      put(full, sid);
      put(full.replace(/^N4P/, ""), sid);
    }
    var banRe = /\b(?:gettygo(?:\s+gmbh)?|[A-Z][A-Z0-9]*(?:_[A-Z0-9]+)+)\s*[-–—]\s*([A-Z0-9]{6,})\s*[-–—]\s*(\d{6,})/ig;
    var bm;
    while ((bm = banRe.exec(text))) {
      var o1 = String(bm[1] || "").replace(/\s+/g, "").toUpperCase();
      var o2 = String(bm[2] || "").replace(/\s+/g, "").toUpperCase();
      put(o1, sid);
      var o1z = o1.replace(/^0+/, "");
      if (o1z.length >= 6) put(o1z, sid);
      put(o2, sid);
      var o2z = o2.replace(/^0+/, "");
      if (o2z.length >= 6) put(o2z, sid);
    }
  }
  return { byOrder: byOrder };
}

function pzResolveGettygoStock_(row, n4pMap) {
  var direct = pzIsWorkshopStockId_(row && row[5]) || pzIsWorkshopStockId_(row && row[4]);
  if (direct) return direct;
  var byOrder = n4pMap && n4pMap.byOrder ? n4pMap.byOrder : null;
  if (!byOrder) return "";
  var hay = [row && row[3], row && row[4], row && row[8], row && row[13]].join("\n");
  var n4s = hay.match(/N4P\s?\d{4,}/gi) || [];
  var i;
  for (i = 0; i < n4s.length; i++) {
    var k = String(n4s[i]).replace(/\s+/g, "").toUpperCase();
    if (byOrder[k]) return byOrder[k];
    var k2 = k.replace(/^N4P/, "");
    if (byOrder[k2]) return byOrder[k2];
  }
  var nums = hay.match(/\b\d{7,14}\b/g) || [];
  for (i = 0; i < nums.length; i++) {
    var n = String(nums[i]);
    if (byOrder[n]) return byOrder[n];
    var n0 = n.replace(/^0+/, "");
    if (n0.length >= 6 && byOrder[n0]) return byOrder[n0];
  }
  return "";
}

function pzIsAagConfirmRow_(row) {
  var source = String((row && row[1]) || "").toLowerCase();
  var raw = String((row && row[13]) || "");
  if (!/artikel\s*nr\.?\s*\/\s*marke\s*\/\s*bezeichnung/i.test(raw)) return false;
  if (source.indexOf("allianceautomotive") !== -1) return true;
  return /AAG\s+Distribution/i.test(raw);
}

function pzIsWmOrderRow_(row) {
  return String((row && row[2]) || "") === "wm-order";
}

function pzDecodeHtmlEntities_(s) {
  var named = { amp: "&", lt: "<", gt: ">", quot: "\"", apos: "'", nbsp: " ", auml: "ä", ouml: "ö", uuml: "ü", Auml: "Ä", Ouml: "Ö", Uuml: "Ü", szlig: "ß", euro: "€" };
  return String(s || "")
    .replace(/&#(\d+);/g, function(_, n) { return String.fromCharCode(parseInt(n, 10)); })
    .replace(/&#x([0-9a-f]+);/gi, function(_, n) { return String.fromCharCode(parseInt(n, 16)); })
    .replace(/&([a-z]+);/gi, function(m, n) { return named.hasOwnProperty(n) ? named[n] : m; });
}

function pzHtmlCellLines_(cellHtml) {
  var t = String(cellHtml || "").replace(/<br\s*\/?>/gi, "\n").replace(/<\/(p|div)>/gi, "\n").replace(/<[^>]+>/g, " ");
  t = pzDecodeHtmlEntities_(t);
  var lines = t.split(/\n/);
  var out = [];
  for (var i = 0; i < lines.length; i++) {
    var l = lines[i].replace(/\s+/g, " ").trim();
    if (l) out.push(l);
  }
  return out;
}

function pzParseWmOrderParts_(html) {
  var h = String(html || "");
  if (!h) return [];
  var rowRe = /<tr\b[^>]*>((?:(?!<tr\b)[\s\S])*?)<\/tr>/gi;
  var cellRe = /<t[dh]\b[^>]*>([\s\S]*?)<\/t[dh]>/gi;
  var rows = [];
  var m;
  while ((m = rowRe.exec(h))) {
    var cells = [];
    var c;
    cellRe.lastIndex = 0;
    while ((c = cellRe.exec(m[1]))) cells.push(pzHtmlCellLines_(c[1]));
    if (cells.length) rows.push(cells);
  }
  var col = null;
  var out = [];
  for (var r = 0; r < rows.length; r++) {
    var cells2 = rows[r];
    var heads = cells2.map(function(x) { return String(x.join(" ")).toLowerCase(); });
    if (!col) {
      var kat = -1, txt = -1, pos = -1, hlk = -1, qty = -1;
      for (var k = 0; k < heads.length; k++) {
        if (/katalog/.test(heads[k])) kat = k;
        else if (/^text$/.test(heads[k])) txt = k;
        else if (/^pos/.test(heads[k])) pos = k;
        else if (/^hlk$/.test(heads[k])) hlk = k;
        else if (/bestell\s*me/.test(heads[k])) qty = k;
      }
      if (kat >= 0 && txt >= 0) col = { kat: kat, txt: txt, pos: pos, hlk: hlk, qty: qty };
      continue;
    }
    if (col.pos >= 0 && !/^\d{1,3}$/.test(String((cells2[col.pos] || [])[0] || ""))) continue;
    var txtLines = cells2[col.txt] || [];
    var name = "";
    for (var t = 0; t < txtLines.length; t++) {
      if (/^(verf(ü|ue)gbar|tour$|abholung$|lieferung$)/i.test(txtLines[t])) continue;
      name = txtLines[t];
      break;
    }
    if (!name || !/[a-zäöüß]/i.test(name)) continue;
    var artnr = String((cells2[col.kat] || [])[0] || "");
    var hersteller = col.hlk >= 0 ? String((cells2[col.hlk] || [])[0] || "") : "";
    var menge = "";
    if (col.qty >= 0) {
      var q = String((cells2[col.qty] || [])[0] || "").match(/^(\d+)(?:,(\d+))?$/);
      if (q) menge = (!q[2] || /^0+$/.test(q[2])) ? q[1] : q[1] + "," + q[2];
    }
    out.push({
      name: name,
      tag: "WM",
      supplier: "Wessels Müller",
      hersteller: hersteller,
      herstellerArtnr: artnr,
      menge: menge
    });
  }
  return pzDedupeParts_(out);
}

function pzIsPartsSourceRow_(row) {
  if (pzIsWmOrderRow_(row)) return true;
  if (pzIsN4pRow_(row)) return true;
  if (pzIsGettygoRow_(row)) return true;
  if (pzIsAlfahRow_(row)) return true;
  if (pzIsAagConfirmRow_(row)) return true;
  return pzHasArtikelTable_(row);
}

function pzParseRowParts_(row) {
  if (pzIsWmOrderRow_(row)) return pzParseWmOrderParts_(row[12]);
  if (pzIsAlfahRow_(row)) return pzParseAlfahPartsFromText_(row[13]);
  if (pzIsGettygoRow_(row)) return pzParseGettygoPartsFromText_(row[13]);
  if (!pzIsN4pRow_(row) && pzIsAagConfirmRow_(row)) return pzParseAagConfirmParts_(row[13]);
  return pzParseN4pPartsFromText_(row[13]);
}

function pzSplitGettygoBrandAndName_(text) {
  var s = String(text || "").replace(/\s+/g, " ").trim();
  if (!s) return { hersteller: "", name: "" };
  var tokens = s.split(/\s+/);
  var brandBits = [];
  var i = 0;
  while (i < tokens.length - 1) {
    var tok = String(tokens[i] || "").replace(/[,.:;]+$/g, "");
    if (!tok || /\d/.test(tok)) break;
    var allCaps = /^[A-ZÄÖÜ][A-ZÄÖÜ0-9+&.-]{1,20}$/.test(tok) && !/[a-zäöüß]/.test(tok);
    var known = pzIsBrandToken_(tok);
    if (!allCaps && !known) break;
    brandBits.push(tokens[i]);
    i++;
  }
  var name = tokens.slice(i).join(" ").trim();
  if (!name || !/[a-zäöüß]/i.test(name)) return { hersteller: "", name: s };
  return { hersteller: brandBits.join(" ").trim(), name: name };
}

function pzParseGettygoPartsFromText_(raw) {
  var text = String(raw || "").replace(/\r/g, "\n");
  if (!text.trim()) return [];
  var headMatch = text.match(/\bPos\.?[\s\S]{0,100}\bMenge\b/i);
  var slice = headMatch ? text.slice(headMatch.index + headMatch[0].length) : text;
  var stopAt = slice.search(/\b(registergericht|ust-?idnr|geschäftsführer|geschaeftsfuehrer|iban|bic|steuernummer|seite\s+\d+\s+von)\b/i);
  if (stopAt > 0) slice = slice.slice(0, stopAt);
  var lines = slice.split(/\n/);
  var items = [];
  var cur = null;
  var expectedPos = 1;
  var kommRe = /\b(?:N4P\s?\d{4,}(?:\s*\/\s*\d{6,})?|\d{7,}\s*\/\s*\d{7,})\b/i;
  var stockKommRe = /(?:^|\)\s+)([A-Z]{2}\d{4,8})(?:\s*\/\s*[A-Z0-9]+)?(?:\s+(\d{1,3}))?\s*$/;

  function flushItem() {
    if (!cur) return;
    var descRaw = cur.descLines.join(" ").replace(/\s+/g, " ").trim();
    var artnr = String(cur.artnr || "").trim();
    var parenMatch = descRaw.match(/\(([^,()]+),\s*\d+\)\s*$/);
    if (!artnr && parenMatch && parenMatch[1]) artnr = String(parenMatch[1]).trim();
    var descClean = descRaw.replace(/\s*\([^()]*\)\s*$/, "").replace(/\s+/g, " ").trim();
    var split = pzSplitGettygoBrandAndName_(descClean);
    if (split.name && /[a-zäöüß]/i.test(split.name)) {
      items.push({
        name: split.name,
        tag: "GETTYGO",
        supplier: "GettyGo",
        hersteller: split.hersteller,
        herstellerArtnr: artnr,
        menge: String(cur.menge || "1")
      });
    }
    cur = null;
  }

  function processContentLine(item, line) {
    var hm = line.match(/Hersteller-?Nr\.?\s*:\s*(.+)$/i);
    if (hm && hm[1]) {
      item.artnr = String(hm[1]).replace(/\s+/g, " ").trim();
      return;
    }
    if (/^GTIN\s*:/i.test(line)) return;
    var km = line.match(kommRe);
    if (km) {
      var before = line.slice(0, km.index).trim();
      var after = line.slice(km.index + km[0].length).trim();
      if (before) item.descLines.push(before);
      item.hasKomm = true;
      var qm = after.match(/^(\d{1,3})\b/);
      if (qm && qm[1] && !item.menge) item.menge = qm[1];
      return;
    }
    var sm = line.match(stockKommRe);
    if (sm && pzIsWorkshopStockId_(sm[1])) {
      var cutAt = sm.index + (line.charAt(sm.index) === ")" ? 1 : 0);
      var beforeS = line.slice(0, cutAt).trim();
      if (beforeS) item.descLines.push(beforeS);
      item.hasKomm = true;
      if (sm[2] && !item.menge) item.menge = sm[2];
      return;
    }
    item.descLines.push(line);
  }

  for (var i = 0; i < lines.length; i++) {
    var line = String(lines[i] || "").replace(/\s+/g, " ").trim();
    if (!line) continue;
    if (/^(pos\.?|artikel|kommission|menge|lieferschein)$/i.test(line)) continue;
    var leadPos = line.match(/^(\d{1,2})\s+(.+)$/);
    if (leadPos && parseInt(leadPos[1], 10) === expectedPos && !/^gtin\b/i.test(leadPos[2])) {
      if (!cur || cur.descLines.length) {
        flushItem();
        cur = { descLines: [], artnr: "", menge: "", hasKomm: false };
        expectedPos++;
        processContentLine(cur, leadPos[2].trim());
        continue;
      }
    }
    if (/^\d{1,3}$/.test(line)) {
      var num = parseInt(line, 10);
      if (!cur && num === expectedPos) {
        cur = { descLines: [], artnr: "", menge: "", hasKomm: false };
        expectedPos++;
        continue;
      }
      if (cur && cur.descLines.length && !cur.menge && (cur.hasKomm || cur.artnr)) {
        cur.menge = line;
        continue;
      }
      if (cur && cur.menge && num === expectedPos) {
        flushItem();
        cur = { descLines: [], artnr: "", menge: "", hasKomm: false };
        expectedPos++;
        continue;
      }
      continue;
    }
    if (!cur) continue;
    processContentLine(cur, line);
  }
  flushItem();
  return pzDedupeParts_(items);
}

function pzParseAagConfirmParts_(raw) {
  var lines = String(raw || "").replace(/\r/g, "\n").split(/\n/);
  var headRe = /^(.+?)\s+\/\s+(.+?)\s+(\d{1,3}),(\d{2})\s*$/;
  var stopRe = /^(ust\.?-?pflichtiger|es\s+gelten|übertrag|uebertrag|auftragsbest|kunden-?nr|seite\b|gesamt\b|geplantes|artikel\s*nr|lieferdatum|menge\b|wir\s+bedanken|aag\s+distribution|sitz\s+und|banken|iban|st\.?nr|debug\s+info|knoll-online)/i;
  var out = [];
  var cur = null;
  function flush() {
    if (!cur) return;
    var name = cur.name.join(" ").replace(/\s+/g, " ").trim();
    if (name && /[a-zäöüß]/i.test(name) && !/^uwb$/i.test(cur.hersteller)) {
      out.push({
        name: name,
        tag: "AAG",
        supplier: "AAG",
        hersteller: cur.hersteller,
        herstellerArtnr: cur.artnr,
        menge: cur.menge
      });
    }
    cur = null;
  }
  for (var i = 0; i < lines.length; i++) {
    var line = String(lines[i] || "").replace(/\s+/g, " ").trim();
    if (!line) continue;
    var m = line.match(headRe);
    if (m && /[A-Z]/.test(m[2]) && !/[€|]/.test(line)) {
      flush();
      var qty = parseInt(m[3], 10);
      cur = {
        artnr: m[1].trim(),
        hersteller: m[2].trim(),
        menge: m[4] === "00" ? String(qty) : m[3] + "," + m[4],
        name: [],
        done: false
      };
      continue;
    }
    if (!cur) continue;
    if (stopRe.test(line)) {
      flush();
      continue;
    }
    if (cur.done) continue;
    if (/^[\d\s.,:€%-]+$/.test(line)) continue;
    if (cur.name.length && /^[A-ZÄÖÜ]{3,}$/.test(line)) {
      cur.done = true;
      continue;
    }
    if (!cur.name.length && /^[A-ZÄÖÜ]{3,}$/.test(line)) continue;
    cur.name.push(line);
  }
  flush();
  return pzDedupeParts_(out);
}

function pzHasArtikelTable_(row) {
  var raw = String((row && row[13]) || "");
  return /herstellername/i.test(raw) && /artikelname/i.test(raw);
}

function pzIsAlfahRow_(row) {
  var source = String((row && row[1]) || "").toLowerCase();
  var raw = String((row && row[13]) || "").toLowerCase();
  if (source.indexOf("alfah") !== -1) return true;
  if (raw.indexOf("alfah") === -1) return false;
  return raw.indexOf("auftragsposition") !== -1 || raw.indexOf("bestellposition") !== -1;
}

function pzNormalizePartName_(s) {
  return String(s || "").replace(/\s+/g, " ").trim();
}

function pzPartNameKey_(name, tag) {
  var n = String(name || "").toLowerCase().replace(/[^a-z0-9äöüß]+/g, "");
  return n + "|" + String(tag || "").toUpperCase();
}

function pzLooksLikeQty_(s) {
  return /^[1-9]\d?$/.test(String(s || "").trim());
}

function pzNormDash_(s) {
  return String(s || "").replace(/[\u2010-\u2015\u2212]/g, "-");
}

function pzLooksLikeSpecToken_(tok) {
  var t = String(tok || "").trim();
  if (!t) return false;
  if (/^\d+[.,]?\d*(v|ah|a|l|w|kw|ps|mm)$/i.test(t)) return true;
  if (/^\d+w-?\d+$/i.test(t)) return true;
  return false;
}

function pzLooksLikeArtNr_(s) {
  var t = pzNormDash_(s).trim();
  if (!t) return false;
  if (pzLooksLikeSpecToken_(t)) return false;
  if (/^[1-9]\d?$/.test(t)) return false;
  if (/^\d{1,5}(?:[.\-/]\d+){2,6}$/.test(t)) return true;
  if (/^\d+[.\d]*$/.test(t)) return true;
  if (/^\d{3,}$/.test(t)) return true;
  if (/^\d{1,5}[-./]\d{2,8}(?:[-./]\d+)?$/.test(t)) return true;
  if (/^\d+\/\d+$/.test(t)) return true;
  if (/^\d+,\d+$/.test(t)) return true;
  if (/^[A-Z]{1,8}\d+[A-Z0-9.-]*$/i.test(t) && /\d/.test(t)) return true;
  if (/^[A-Z]{1,8}\d{1,6}[-/][A-Z0-9]+$/i.test(t)) return true;
  if (/^[A-Z]{1,6}-\d+[A-Z0-9]*$/i.test(t)) return true;
  if (/^[A-Z]\d{1,4}$/i.test(t)) return true;
  if (/^\d{4,}[A-Z][A-Z0-9]*$/i.test(t) && t.length >= 8) return true;
  if (/^\d+[A-Z]\d+[A-Z0-9]*$/i.test(t) && t.length >= 8) return true;
  if (/^\d{1,4}[A-Z]{1,4}\d{2,}[A-Z0-9.-]*$/.test(t) && t.length >= 5) return true;
  return false;
}

function pzIsArtNrPrefix_(tok, next) {
  var t = String(tok || "").replace(/[.,:;!?]+$/g, "").trim();
  if (!/^[A-Z]{1,5}$/.test(t)) return false;
  if (/^(EXPERT|KITS|KIT|PREMIUM|ORIGINAL|IRIDIUM|PLUS|EVO|FA)$/i.test(t)) return false;
  var n = String(next || "").trim();
  return pzLooksLikeArtNr_(n) || /^[\d.]+$/.test(n) || /^\d+\/\d+$/.test(n);
}

function pzIsFooterLabelToken_(tok) {
  var t = String(tok || "").replace(/[.,:;!?]+$/g, "").trim();
  return /^(bemerkung|bemerkungen|datum|unterschrift|name)$/i.test(t);
}

function pzIsStopSection_(line) {
  var t = pzNormalizePartName_(line);
  if (/erledigt\s*\?/i.test(t)) return true;
  return /^(geplante\s+arbeiten|weitere\s+positionen|hinweise|bemerkungen?|lieferadresse|unterschrift|datum|name)\b/i.test(t);
}

function pzIsWorkSectionToken_(tok) {
  var t = String(tok || "").replace(/[.,:;!?]+$/g, "").trim();
  return /^(geplante|arbeiten|weitere|positionen|erledigt)$/i.test(t);
}

function pzIsHeaderToken_(tok) {
  var t = String(tok || "").replace(/[.,:;!?]+$/g, "").trim();
  if (!t) return true;
  return /^(herstellername|hersteller|artnr|großhändler|grosshaendler|grosshandler|artikelname|menge|geliefert|arbeitsnr|beschreibung|dauer|packzettel|artikel-?daten|kundenname|kennzeichen|bestellnummer|bestelldatum|referenznummer|seite)$/i.test(t);
}

function pzIsBrandToken_(tok) {
  var t = String(tok || "").replace(/[.,:;!?]+$/g, "").trim();
  if (!t) return false;
  if (/^(mann-?filter|herth\+?buss|hecht-?elbs|febi-?bilstein|jacoparts|jakoparts|elparts|victor-?reinz)$/i.test(t)) return true;
  var key = t.toUpperCase().replace(/[^A-Z0-9+]/g, "");
  var brands = {
    BOSCH: 1, VAICO: 1, ELRING: 1, FEBI: 1, BILSTEIN: 1, MEYLE: 1,
    FERODO: 1, MANN: 1, HERTH: 1, BUSS: 1, ELPARTS: 1, HECHT: 1,
    ELBS: 1, JACOPARTS: 1, JAKOPARTS: 1, KNOLL: 1, STAHLGRUBER: 1,
    WESSELS: 1, MULLER: 1, MUELLER: 1, EXIDE: 1, NGK: 1, BERU: 1,
    MAHLE: 1, PURFLUX: 1, VALEO: 1, HELLA: 1, SWAG: 1, TRW: 1, ATE: 1,
    TEXTAR: 1, SACHS: 1, GATES: 1, DAYCO: 1, SKF: 1, INA: 1, LUK: 1,
    HENGST: 1, KNECHT: 1, PIERBURG: 1, CONTINENTAL: 1, CORTECO: 1,
    BOSAL: 1, FA1: 1, VICTOR: 1, REINZ: 1, WALKER: 1, HJS: 1, ERNST: 1,
    METZGER: 1, CTAM: 1, AUTOTEILE: 1, LKQ: 1,
    MASTEROIL: 1, NAPA: 1, OPTIMAL: 1, GERMANY: 1, REPSTAR: 1
  };
  return !!brands[key];
}

function pzIsNameContinueWord_(tok) {
  var t = String(tok || "").replace(/[.,:;!?]+$/g, "").trim();
  return /^(plus|premium|premier|expert|kits|kit|evo|platinum|original|iridium|satz)$/i.test(t);
}

function pzLooksLikeNameWord_(tok) {
  var t = String(tok || "").replace(/[.,:;!?]+$/g, "").trim();
  if (!t) return false;
  if (t === ",") return true;
  if (pzIsFooterLabelToken_(t) || pzIsHeaderToken_(t) || pzIsBrandToken_(t)) return false;
  if (pzLooksLikeArtNr_(t) || pzLooksLikeQty_(t) || /^[\d.]+$/.test(t)) return false;
  if (pzIsNameContinueWord_(t)) return true;
  return /[a-zäöüß]/.test(t);
}

function pzBrandRunLength_(tokens, i) {
  if (!pzIsBrandToken_(tokens[i])) return 0;
  var n = 1;
  while (i + n < tokens.length && pzIsBrandToken_(tokens[i + n])) n++;
  return n;
}

function pzIsNoiseToken_(tok) {
  var raw = String(tok || "").trim();
  if (!raw || raw === ",") return false;
  if (raw === "+" || raw === ":" || raw === "/") return false;
  var t = raw.replace(/[.,:;!?]+$/g, "").trim();
  if (!t) return true;
  if (pzIsHeaderToken_(t)) return true;
  if (pzIsFooterLabelToken_(t)) return true;
  if (pzIsBrandToken_(t)) return true;
  if (/^n4p/i.test(t) || /^knoll_/i.test(t)) return true;
  if (/^lkq[_-]?stahlgruber$/i.test(t)) return true;
  if (pzLooksLikeArtNr_(t)) return true;
  if (/^[\d.]+$/.test(t)) return true;
  if (/^[A-Z]$/i.test(t)) return true;
  if (pzLooksLikeQty_(t)) return true;
  return false;
}

function pzLocateSupplierHeader_(line) {
  var t = String(line || "");
  if (!t) return null;
  var best = null;
  function take(re, tag, supplier) {
    var m = re.exec(t);
    if (!m) return;
    if (best && m.index >= best.index) return;
    best = { index: m.index, length: m[0].length, tag: tag, supplier: supplier };
  }
  take(/\blkq[_\s-]*stahlgruber\b/i, "STA", "Stahlgruber");
  take(/\bwessels\s*m(?:ü|ue?|u)ller\b/i, "WM", "Wessels Müller");
  take(/\bknoll(?=_|\b)/i, "KNOLL", "KNOLL");
  take(/\bgettygo(?:\s+gmbh)?\b/i, "GETTYGO", "GettyGo");
  if (!best || best.tag !== "STA") take(/\bstahlgruber\b/i, "STA", "Stahlgruber");
  return best;
}

function pzStripSupplierHeaderTail_(s) {
  var t = pzNormalizePartName_(s);
  var prev = "";
  while (t && t !== prev) {
    prev = t;
    t = t.replace(/^[-–_:]+/, "").trim();
    t = t.replace(/^\([^)]*\)/, "").trim();
    t = t.replace(/^(knoll_)?n4p[a-z0-9]+/i, "").trim();
    t = t.replace(/^knoll\b/i, "").trim();
    t = t.replace(/^\d{5,}/, "").trim();
  }
  return t;
}

function pzJoinOcrLines_(lines) {
  var out = [];
  for (var i = 0; i < (lines || []).length; i++) {
    var line = pzNormalizePartName_(lines[i]);
    if (!line) continue;
    if (out.length && /-$/.test(out[out.length - 1])) {
      out[out.length - 1] = out[out.length - 1] + line;
    } else {
      out.push(line);
    }
  }
  return out.join(" ");
}

function pzSplitArtikelTokens_(text) {
  var raw = pzNormDash_(text).replace(/(\D),(\S)/g, "$1 , $2").replace(/(\D),\s+/g, "$1 , ");
  var parts = raw.split(/\s+/);
  var out = [];
  for (var i = 0; i < parts.length; i++) {
    var t = String(parts[i] || "").trim();
    if (t) out.push(t);
  }
  return out;
}

function pzIsValidArtikelName_(name) {
  var n = pzNormalizePartName_(name);
  if (!n) return false;
  if (/^(plus|premium|premier|febi|expert|original|napa|germany|optimal|masteroil|repstar)$/i.test(n)) return false;
  if (/^napa(\s+germany)?$/i.test(n)) return false;
  if (/erledigt|weitere\s+positionen|geplante\s+arbeiten/i.test(n)) return false;
  return true;
}

function pzRowHasArtikelHint_(row) {
  var i;
  for (i = 0; i < (row || []).length; i++) {
    if (pzLooksLikeNameWord_(row[i]) && row[i] !== ",") return true;
  }
  return false;
}

function pzExtractNamesFromTokens_(tokens) {
  var names = [];
  var row = [];
  var seenArt = false;
  var seenName = false;
  var i = 0;
  function emit() {
    var name = pzArtikelNameFromRow_(row);
    row = [];
    seenArt = false;
    seenName = false;
    if (name && pzIsValidArtikelName_(name)) names.push(name);
  }
  while (i < (tokens || []).length) {
    var tok = tokens[i];
    var next = tokens[i + 1];
    if (pzIsFooterLabelToken_(tok) || pzIsWorkSectionToken_(tok)) {
      emit();
      break;
    }
    if (pzLooksLikeQty_(tok) && (seenName || pzRowHasArtikelHint_(row))) {
      if (!seenArt && next && (pzLooksLikeArtNr_(next) || pzIsArtNrPrefix_(next, tokens[i + 2]))) {
        i++;
        continue;
      }
      var j = i + 1;
      while (j < tokens.length && (pzIsNameContinueWord_(tokens[j]) || /^febi$/i.test(tokens[j]))) {
        row.push(tokens[j]);
        j++;
      }
      i = j;
      emit();
      continue;
    }
    var run = pzBrandRunLength_(tokens, i);
    var artHere = pzLooksLikeArtNr_(tok) || pzIsArtNrPrefix_(tok, next);
    if (seenName && run) {
      var afterBrand = i + run;
      if (!(afterBrand < tokens.length && (pzIsNameContinueWord_(tokens[afterBrand]) || /^febi$/i.test(tokens[afterBrand]) || pzLooksLikeQty_(tokens[afterBrand])))) {
        emit();
        continue;
      }
    }
    if (seenName && artHere) {
      emit();
      continue;
    }
    if (!seenName && !row.length && names.length && (pzIsNameContinueWord_(tok) || /^febi$/i.test(tok))) {
      var extra = tok;
      i++;
      while (i < tokens.length && pzIsNameContinueWord_(tokens[i])) {
        extra += " " + tokens[i];
        i++;
      }
      names[names.length - 1] = pzSanitizeArtikelName_(names[names.length - 1] + " " + extra);
      continue;
    }
    row.push(tok);
    if (artHere) seenArt = true;
    if (pzLooksLikeNameWord_(tok) && seenArt) seenName = true;
    i++;
  }
  emit();
  return names;
}

function pzSanitizeArtikelName_(s) {
  var tokens = pzSplitArtikelTokens_(s);
  var keep = [];
  var i;
  for (i = 0; i < tokens.length; i++) {
    var tok = tokens[i];
    var next = tokens[i + 1] || "";
    if (tok === ",") {
      if (keep.length) keep.push(",");
      continue;
    }
    if (pzIsArtNrPrefix_(tok, next)) {
      i++;
      continue;
    }
    if (pzIsBrandToken_(tok)) {
      var prev = keep.length ? keep[keep.length - 1] : "";
      if (keep.length && (pzLooksLikeNameWord_(prev) || prev === ",") && pzIsNameContinueWord_(next)) {
        keep.push(tok);
      }
      continue;
    }
    if (pzIsNoiseToken_(tok)) continue;
    keep.push(tok);
  }
  var name = pzNormalizePartName_(keep.join(" ").replace(/\s+,/g, ",").replace(/,\s*/g, ", "));
  name = name.replace(/\s+\+/g, " +").replace(/:\s*/g, ": ").replace(/\s+/g, " ").trim();
  name = name.replace(/\s*(bemerkung|datum|unterschrift|name)\s*:?\s*$/ig, "").trim();
  name = name.replace(/\s*(bemerkung|datum|unterschrift|name)\s*:?\s*/ig, " ").replace(/\s+/g, " ").trim();
  if (name.length < 3 || name.length > 180) return "";
  if (!/[a-zäöüß]/.test(name)) return "";
  if (/hersteller|artnr|artikelname|großhändler|grosshaendler|\bmenge\b|geliefert/i.test(name)) return "";
  return name;
}

function pzArtikelNameFromRow_(tokens) {
  tokens = tokens || [];
  var i = 0;
  var sawArt = false;
  while (i < tokens.length) {
    var tok = tokens[i];
    var next = tokens[i + 1];
    if (pzLooksLikeArtNr_(tok)) {
      sawArt = true;
      i++;
      continue;
    }
    if (pzIsArtNrPrefix_(tok, next)) {
      sawArt = true;
      i += 2;
      continue;
    }
    if (pzIsBrandToken_(tok) || pzLooksLikeQty_(tok) || pzIsNoiseToken_(tok)) {
      i++;
      continue;
    }
    if (!sawArt) {
      i++;
      continue;
    }
    break;
  }
  if (!sawArt) return pzSanitizeArtikelName_(tokens.join(" "));
  return pzSanitizeArtikelName_(tokens.slice(i).join(" "));
}

function pzLooksLikeHerstellerToken_(tok) {
  var t = String(tok || "").replace(/[,.:;]+$/g, "").trim();
  if (!t) return false;
  if (/^[A-ZÄÖÜ]{2,}[a-zäöü][A-Za-zÄÖÜäöü0-9]{1,20}$/.test(t)) return true;
  if (!/^[A-ZÄÖÜ][A-ZÄÖÜ0-9+.-]{1,24}$/.test(t)) return false;
  if (/^(SINGLE|PRIME|LINE|PLUS|KIT|KITS|PREMIUM|ORIGINAL|EXPERT|EVO|SATZ|BG|NEW)$/.test(t)) return false;
  return true;
}

function pzSupplierFromBanner_(label) {
  var u = String(label || "").toUpperCase();
  if (/STAHLGRUBER/.test(u)) return { tag: "STA", supplier: "Stahlgruber" };
  if (/KNOLL/.test(u)) return { tag: "KNOLL", supplier: "KNOLL" };
  if (/WESSELS|MULLER|MUELLER/.test(u)) return { tag: "WM", supplier: "Wessels Müller" };
  if (/GETTYGO/.test(u)) return { tag: "GETTYGO", supplier: "GettyGo" };
  var bits = u.split(/[^A-Z0-9]+/).filter(function(b) { return !!b; });
  var tag = bits.length > 1 ? bits[bits.length - 1] : u.replace(/[^A-Z0-9]/g, "");
  if (tag.length > 8) tag = tag.slice(0, 8);
  return { tag: tag || "N4P", supplier: String(label || tag) };
}

function pzIsGrosshaendlerArtnr_(tok, next) {
  var t = String(tok || "").replace(/[,.:;]+$/g, "");
  if (!/^\d{7,}$/.test(t)) return false;
  var n = String(next || "").replace(/[,.:;]+$/g, "");
  if (/^\d{7,}$/.test(n)) return false;
  return true;
}

function pzCleanTok_(tok) {
  return String(tok || "").replace(/[,.:;!]+$/g, "");
}

function pzLooksLikeMixedBrand_(tok) {
  var t = pzCleanTok_(tok);
  if (t.length < 4 || t.length > 24) return false;
  return /^[A-ZÄÖÜ][a-zäöüß]+(?:[A-ZÄÖÜ][a-zäöüß]+)*$/.test(t);
}

function pzLooksLikeBrandWord_(tok) {
  var t = pzCleanTok_(tok);
  if (!t || /\d/.test(t)) return false;
  if (pzLooksLikeHerstellerToken_(t) || pzLooksLikeMixedBrand_(t)) return true;
  return /^[A-ZÄÖÜ][A-ZÄÖÜ.+-]{1,14}$/.test(t);
}

function pzLooksLikeSpacedArt_(tokens, i) {
  if (!tokens || i < 0 || i >= tokens.length) return false;
  var j = i;
  var t = pzCleanTok_(tokens[j]);
  if (/^[A-ZÄÖÜ]{1,3}$/.test(t)) {
    j++;
    if (j >= tokens.length) return false;
  }
  var groups = 0;
  var longGroup = false;
  while (j < tokens.length && groups < 6) {
    var g = pzCleanTok_(tokens[j]);
    if (!/^\d{1,6}$/.test(g)) break;
    if (g.length >= 3) longGroup = true;
    groups++;
    j++;
  }
  if (groups >= 3) return true;
  return groups >= 2 && longGroup;
}

function pzLooksLikeRowStart_(tokens, i) {
  if (!tokens || i < 0 || i >= tokens.length) return false;
  if (!pzLooksLikeBrandWord_(tokens[i])) return false;
  var j = i + 1;
  var steps = 0;
  while (j < tokens.length && steps < 6) {
    var n = pzCleanTok_(tokens[j]);
    if (pzLooksLikeArtNr_(n) || pzLooksLikeSpacedArt_(tokens, j)) return true;
    if (!pzLooksLikeBrandWord_(n) && !pzIsBrandToken_(n)) return false;
    j++;
    steps++;
  }
  return false;
}

function pzIsTableArtToken_(tokens, idx, startIdx) {
  if (!tokens || idx < 0 || idx >= tokens.length) return false;
  var tok = pzCleanTok_(tokens[idx]);
  if (!tok) return false;
  if (pzLooksLikeArtNr_(tok)) return true;
  if (/^\d{1,6}$/.test(tok)) return true;
  if (/^[A-ZÄÖÜ]{1,3}$/.test(tok) && idx + 1 < tokens.length) {
    var nxt = pzCleanTok_(tokens[idx + 1]);
    if (pzLooksLikeArtNr_(nxt) || /^\d{1,6}$/.test(nxt)) return true;
  }
  if (idx > startIdx && /^[a-z]$/i.test(tok) && /\d/.test(String(tokens[idx - 1] || ""))) return true;
  return false;
}

function pzStripDuplicateGrosshaendlerArt_(artTokens) {
  if (!artTokens || artTokens.length <= 1) return artTokens || [];
  var n = artTokens.length;
  if (n % 2 === 0) {
    var half = n / 2;
    var sameHalf = true;
    for (var h = 0; h < half; h++) {
      var a = pzNormDash_(artTokens[h]).toUpperCase();
      var b = pzNormDash_(artTokens[h + half]).toUpperCase();
      if (a !== b) { sameHalf = false; break; }
    }
    if (sameHalf) return artTokens.slice(0, half);
  }
  var headCompact = artTokens.slice(0, -1).join("").replace(/[\s-]+/g, "").toUpperCase();
  var tailCompact = String(artTokens[n - 1] || "").replace(/[\s-]+/g, "").toUpperCase();
  if (headCompact && headCompact === tailCompact) return artTokens.slice(0, -1);
  if (pzLooksLikeArtNr_(artTokens[n - 1])) return artTokens.slice(0, -1);
  return artTokens;
}

function pzParseN4pTableParts_(raw, tag, supplier) {
  var text = String(raw || "").replace(/\r/g, "\n");
  var headerAt = text.search(/herstellername/i);
  if (headerAt < 0) return null;
  var slice = text.slice(headerAt);
  var end = slice.search(/\b(bemerkung|unterschrift|geplante\s+arbeiten|weitere\s+positionen)\b/i);
  if (end > 0) slice = slice.slice(0, end);
  slice = slice.replace(/\b[A-Z][A-Z0-9]*(?:_[A-Z0-9]+)+\s*[-–—]\s*[A-Z0-9]+\s*[-–—]\s*\d{6,}/g, " ");
  slice = slice.replace(/\bgettygo(?:\s+gmbh)?\s*[-–—]\s*[A-Z0-9]+\s*[-–—]\s*\d{6,}/ig, " ");
  slice = slice.replace(/herstellername[\s\S]*?\bgeliefert\??/ig, " ");
  var tokens = String(slice).split(/\s+/).filter(function(t) { return !!t && t !== "|" && t !== "☐"; });
  var out = [];
  var i = 0;
  while (i < tokens.length) {
    if (!pzLooksLikeRowStart_(tokens, i)) {
      i++;
      continue;
    }
    var hersteller = String(tokens[i]).replace(/[,.:;]+$/g, "");
    i++;
    while (i < tokens.length) {
      var brandTok = String(tokens[i]).replace(/[,.:;]+$/g, "");
      if (!brandTok || /\d/.test(brandTok) || pzLooksLikeArtNr_(brandTok)) break;
      var allCapsBrand = /^[A-ZÄÖÜ][A-ZÄÖÜ.+-]{1,14}$/.test(brandTok);
      var knownBrand = pzIsBrandToken_(brandTok);
      var mixedThenArt = pzLooksLikeMixedBrand_(brandTok) && (pzLooksLikeArtNr_(pzCleanTok_(tokens[i + 1] || "")) || pzLooksLikeSpacedArt_(tokens, i + 1));
      if (!allCapsBrand && !knownBrand && !mixedThenArt) break;
      hersteller += " " + brandTok;
      i++;
    }
    var ghAt = -1;
    for (var probe = i; probe < tokens.length && probe - i < 12; probe++) {
      if (pzIsGrosshaendlerArtnr_(tokens[probe], tokens[probe + 1])) {
        ghAt = probe;
        break;
      }
      if (probe > i && !pzIsTableArtToken_(tokens, probe, i)) break;
    }
    var art = [];
    if (ghAt > i) {
      while (i < ghAt) {
        art.push(String(tokens[i]).replace(/[,.:;]+$/g, ""));
        i++;
      }
      i++;
      while (i < tokens.length && /^\d+$/.test(tokens[i])) {
        i++;
      }
    } else {
      var artStart = i;
      var artTokens = [];
      var guard = 0;
      while (i < tokens.length && pzIsTableArtToken_(tokens, i, artStart) && guard < 14) {
        artTokens.push(String(tokens[i]).replace(/[,.:;]+$/g, ""));
        i++;
        guard++;
      }
      art = pzStripDuplicateGrosshaendlerArt_(artTokens);
    }
    if (!art.length) continue;
    var nameBits = [];
    var menge = "";
    while (i < tokens.length) {
      var tok = tokens[i];
      var next = tokens[i + 1];
      if (/^[1-9]\d?$/.test(tok) && (next == null || pzLooksLikeRowStart_(tokens, i + 1))) {
        menge = tok;
        i++;
        break;
      }
      nameBits.push(tok);
      i++;
    }
    var name = nameBits.join(" ").replace(/\s+,/g, ",").replace(/,\s*/g, ", ").replace(/[,.\s]+$/g, "").replace(/\s+/g, " ").trim();
    if (!name || !/[a-zäöüß]/i.test(name)) continue;
    out.push({
      name: name,
      tag: tag || "",
      supplier: supplier || "",
      hersteller: hersteller,
      herstellerArtnr: art.join(" "),
      menge: menge
    });
  }
  return out.length ? out : null;
}

function pzFindAllSupplierHeaders_(text) {
  var patterns = [
    { re: /\blkq[_\s-]*stahlgruber\b/ig, tag: "STA", supplier: "Stahlgruber" },
    { re: /\bwessels\s*m(?:ü|ue?|u)ller\b/ig, tag: "WM", supplier: "Wessels Müller" },
    { re: /\bknoll(?=_|\b)/ig, tag: "KNOLL", supplier: "KNOLL" },
    { re: /\bstahlgruber\b/ig, tag: "STA", supplier: "Stahlgruber" },
    { re: /\bgettygo(?:\s+gmbh)?\b/ig, tag: "GETTYGO", supplier: "GettyGo" },
    { re: /\b[A-Z][A-Z0-9]*(?:_[A-Z0-9]+)+\s*[-–—]\s*[A-Z0-9]+\s*[-–—]\s*\d{6,}/g, banner: true }
  ];
  var hits = [];
  var knownRank = { STA: 0, KNOLL: 0, WM: 0, ALFAH: 0, GETTYGO: 0 };
  for (var p = 0; p < patterns.length; p++) {
    var re = patterns[p].re;
    re.lastIndex = 0;
    var m;
    while ((m = re.exec(text))) {
      var info = patterns[p].banner ? pzSupplierFromBanner_(m[0].split(/\s*[-–—]\s*/)[0]) : { tag: patterns[p].tag, supplier: patterns[p].supplier };
      hits.push({ index: m.index, tag: info.tag, supplier: info.supplier });
    }
  }
  hits.sort(function(a, b) {
    if (a.index !== b.index) return a.index - b.index;
    var ar = knownRank[a.tag] == null ? 1 : 0;
    var br = knownRank[b.tag] == null ? 1 : 0;
    return ar - br;
  });
  var out = [];
  for (var i = 0; i < hits.length; i++) {
    if (out.length && Math.abs(hits[i].index - out[out.length - 1].index) < 40) {
      if (knownRank[hits[i].tag] != null && knownRank[out[out.length - 1].tag] == null) out[out.length - 1] = hits[i];
      continue;
    }
    out.push(hits[i]);
  }
  return out;
}

function pzParseN4pPartsFromText_(raw) {
  var text = String(raw || "").replace(/\r/g, "\n");
  if (!text.trim()) return [];
  var headers = pzFindAllSupplierHeaders_(text);
  if (headers.length) {
    var all = [];
    for (var h = 0; h < headers.length; h++) {
      var from = headers[h].index;
      var to = h + 1 < headers.length ? headers[h + 1].index : text.length;
      var segment = text.slice(from, to);
      var segParts = pzParseN4pTableParts_(segment, headers[h].tag, headers[h].supplier);
      if (segParts && segParts.length) {
        for (var s = 0; s < segParts.length; s++) all.push(segParts[s]);
      }
    }
    if (all.length) return pzDedupeParts_(all);
  }
  var supplierLoc = pzLocateSupplierHeader_(text);
  var tableParts = pzParseN4pTableParts_(text, supplierLoc ? supplierLoc.tag : "", supplierLoc ? supplierLoc.supplier : "");
  if (tableParts && tableParts.length) return pzDedupeParts_(tableParts);
  var lines = text.split(/\n+/);
  var current = null;
  var block = [];
  var out = [];
  function flushBlock() {
    if (!current || !block.length) {
      block = [];
      return;
    }
    var joined = pzJoinOcrLines_(block);
    var tokens = pzSplitArtikelTokens_(joined);
    var names = pzExtractNamesFromTokens_(tokens);
    var r;
    for (r = 0; r < names.length; r++) {
      out.push({ name: names[r], tag: current.tag, supplier: current.supplier });
    }
    block = [];
  }
  for (var i = 0; i < lines.length; i++) {
    var rest = pzNormalizePartName_(lines[i]);
    if (!rest) continue;
    if (pzIsStopSection_(rest)) {
      flushBlock();
      current = null;
      continue;
    }
    while (rest) {
      var loc = pzLocateSupplierHeader_(rest);
      if (!loc) {
        if (current) block.push(rest);
        break;
      }
      var before = pzNormalizePartName_(rest.slice(0, loc.index));
      var after = pzStripSupplierHeaderTail_(rest.slice(loc.index + loc.length));
      if (current && before) block.push(before);
      flushBlock();
      current = { tag: loc.tag, supplier: loc.supplier };
      rest = after;
    }
  }
  flushBlock();
  return pzDedupeParts_(out);
}

function pzCompactPartName_(name) {
  return String(name || "")
    .toLowerCase()
    .replace(/ä/g, "a")
    .replace(/ö/g, "o")
    .replace(/ü/g, "u")
    .replace(/ß/g, "ss")
    .replace(/[^a-z0-9]+/g, "");
}

function pzPartRichness_(p) {
  var score = 0;
  if (p.hersteller) score += 2;
  if (p.herstellerArtnr) score += 3;
  if (p.menge) score += 1;
  score += Math.min(String(p.name || "").length, 80) / 100;
  return score;
}

function pzDedupeParts_(parts) {
  var tmp = [];
  var i;
  for (i = 0; i < (parts || []).length; i++) {
    var p = parts[i];
    if (!p || !p.name) continue;
    tmp.push({
      name: p.name,
      tag: String(p.tag || "").toUpperCase(),
      supplier: String(p.supplier || ""),
      hersteller: String(p.hersteller || ""),
      herstellerArtnr: String(p.herstellerArtnr || ""),
      menge: String(p.menge || "")
    });
  }
  var drop = {};
  var j;
  for (i = 0; i < tmp.length; i++) {
    if (drop[i]) continue;
    var a = pzCompactPartName_(tmp[i].name);
    var artA = String(tmp[i].herstellerArtnr || "").toUpperCase().replace(/[^A-Z0-9]+/g, "");
    for (j = i + 1; j < tmp.length; j++) {
      if (drop[j] || tmp[i].tag !== tmp[j].tag) continue;
      var b = pzCompactPartName_(tmp[j].name);
      var artB = String(tmp[j].herstellerArtnr || "").toUpperCase().replace(/[^A-Z0-9]+/g, "");
      if (artA && artB && artA === artB) {
        if (pzPartRichness_(tmp[j]) > pzPartRichness_(tmp[i])) {
          drop[i] = true;
          break;
        }
        drop[j] = true;
        continue;
      }
      if (a && a === b && (!artA || !artB || artA === artB)) {
        if (pzPartRichness_(tmp[j]) > pzPartRichness_(tmp[i])) {
          drop[i] = true;
          break;
        }
        drop[j] = true;
      }
    }
  }
  for (i = 0; i < tmp.length; i++) {
    if (drop[i]) continue;
    var a2 = pzCompactPartName_(tmp[i].name);
    if (a2.length < 6) continue;
    for (j = 0; j < tmp.length; j++) {
      if (i === j || drop[j] || tmp[i].tag !== tmp[j].tag) continue;
      if (tmp[i].herstellerArtnr && tmp[j].herstellerArtnr && tmp[i].herstellerArtnr !== tmp[j].herstellerArtnr) continue;
      var b2 = pzCompactPartName_(tmp[j].name);
      if (b2.length > a2.length && b2.indexOf(a2) === 0) drop[i] = true;
    }
  }
  var out = [];
  for (i = 0; i < tmp.length; i++) {
    if (!drop[i]) out.push(tmp[i]);
  }
  return out;
}

function pzAlfahBrandToken_(tok) {
  var t = String(tok || "").replace(/[,.:;]+$/g, "");
  if (!t || /\d/.test(t)) return false;
  if (/-/.test(t) && /[A-Za-zÄÖÜäöüß]/.test(t)) return true;
  return /^(vw|audi|skoda|seat|porsche|cupra|bmw|mini|mercedes|opel|ford|volkswagen)$/i.test(t);
}

function pzAlfahSplitDesc_(artnr, rest) {
  var desc = String(rest || "").replace(/\s+/g, " ").trim();
  var extra = desc.match(/^((?:[A-Z0-9]{2,6}\s+)+)(.+)$/);
  if (extra && /[a-zäöüß]/.test(extra[2])) {
    artnr = (String(artnr || "").trim() + " " + extra[1].trim()).replace(/\s+/g, " ").trim();
    desc = extra[2].trim();
  }
  var brand = "";
  var partName = desc;
  var split = desc.match(/^([^:]{2,40}):\s*(.+)$/);
  if (split) {
    brand = split[1].trim();
    partName = split[2].trim();
  } else {
    var tokens = desc.split(/\s+/).filter(function(t) { return !!t; });
    var bi = 0;
    while (bi < tokens.length - 1 && pzAlfahBrandToken_(tokens[bi])) bi++;
    if (bi > 0) {
      brand = tokens.slice(0, bi).join(" ");
      partName = tokens.slice(bi).join(" ");
    }
  }
  var code = partName.match(/^[A-Z0-9]{1,4}:\s*(.+)$/);
  if (code && /[a-zäöüß]/i.test(code[1])) partName = code[1].trim();
  partName = partName.replace(/[.\s]+$/g, "").trim();
  return { artnr: String(artnr || "").replace(/\s+/g, " ").trim(), brand: brand, partName: partName };
}

function pzAlfahQtyNear_(slice, at, chunk) {
  var inner = String(chunk || "").match(/(\d+)\s*Stk\b/i);
  if (inner) return inner[1];
  var before = String(slice || "").slice(Math.max(0, at - 180), at);
  var hits = before.match(/(\d+)\s*Stk\b/gi);
  if (!hits || !hits.length) return "";
  var last = String(hits[hits.length - 1]).match(/(\d+)/);
  return last ? last[1] : "";
}

function pzParseAlfahPartsFromText_(raw) {
  var text = String(raw || "").replace(/\r/g, "\n");
  if (!text.trim()) return [];
  var start = text.search(/auftragspositionen/i);
  if (start < 0) start = text.search(/bestellposition/i);
  if (start < 0) return [];
  var slice = text.slice(start);
  var end = slice.search(/\b(zwischensumme|achtung\s*:|bedingungen\s+f[uü]r\s+die\s+abwicklung|seite\s+2\s+von)\b/i);
  if (end > 0) slice = slice.slice(0, end);
  slice = slice.replace(/bestellposition\s+menge\s+uvp[\s\S]*?\bbrutto\b/i, "\n");
  slice = slice.replace(/[.\u00b7\u2022\u2024\u2026]{4,}/g, " ");
  slice = slice.replace(/\bversand\s*:\s*[^\n]+/ig, " ");
  slice = slice.replace(/voraussichtl\.?\s*liefertermin\s*:?\s*\d{4}-\d{2}-\d{2}/ig, " ");
  var out = [];
  var re = /\[([^\]]+)\]/g;
  var found = [];
  var hit;
  while ((hit = re.exec(slice))) found.push({ art: hit[1], index: hit.index, end: hit.index + hit[0].length });
  var f;
  for (f = 0; f < found.length; f++) {
    var chunk = slice.slice(found[f].end, f + 1 < found.length ? found[f + 1].index : slice.length);
    var desc = chunk.split(/\bVIN\s*:/i)[0].split(/\d+\s*Stk\b/i)[0];
    desc = desc.replace(/\d+[.,]\d+\s*€/g, " ").replace(/\s*\([^)]*\)\s*/g, " ");
    desc = pzNormalizePartName_(desc);
    var parsed = pzAlfahSplitDesc_(found[f].art, desc);
    if (!parsed.partName || !/[a-zäöüß]/i.test(parsed.partName)) continue;
    if (/^(versand|nachtversand|zwischensumme)$/i.test(parsed.partName)) continue;
    out.push({
      name: parsed.partName,
      tag: "ALFAH",
      supplier: "ALFAH",
      hersteller: parsed.brand,
      herstellerArtnr: parsed.artnr,
      menge: pzAlfahQtyNear_(slice, found[f].index, chunk)
    });
  }
  if (out.length) return pzDedupeParts_(out);
  var legacy = /(\d+)\s*Stk\b([\s\S]*?)(?=\d+\s*Stk\b|$)/gi;
  var m;
  while ((m = legacy.exec(slice))) {
    var body = String(m[2] || "");
    body = body.replace(/\d+[.,]\d+\s*€/g, " ");
    body = body.replace(/\b(?:uvp|netto|gesamt|brutto|mwst|19\s*%)\b/gi, " ");
    body = pzNormalizePartName_(body).replace(/^[€\s]+/, "").trim();
    if (body.length < 3 || !/[a-zäöüß]/i.test(body)) continue;
    var name = m[1] + " Stk " + body;
    if (name.length > 220) name = name.slice(0, 220).trim();
    out.push({ name: name, tag: "ALFAH", supplier: "ALFAH", menge: String(m[1] || "") });
  }
  return pzDedupeParts_(out);
}

function pzReferenzMatchesStock_(row, want) {
  var ref = pzN4pReferenzStock_(row);
  return !!ref && ref === want;
}

function pzRowBelongsToStock_(row, stockId, n4pMap) {
  var want = normalizeStockId(stockId);
  if (!want) return false;
  if (pzIsN4pRow_(row)) return pzReferenzMatchesStock_(row, want);
  if (pzIsGettygoRow_(row)) return pzResolveGettygoStock_(row, n4pMap) === want;
  var stock = normalizeStockId(row && row[5]);
  var ref = normalizeStockId(row && row[4]);
  if (stock === want || ref === want) return true;
  if (stock && stock !== want) return false;
  var raw = String((row && row[13]) || "").toUpperCase();
  return raw.indexOf(want) !== -1 && new RegExp("(^|[^A-Z0-9])" + want + "([^A-Z0-9]|$)").test(raw);
}

function getPackzettelPartsForStock(stockId) {
  try {
    var want = normalizeStockId(stockId);
    if (!want && stockId && stockId.length) {
      for (var k = 0; k < stockId.length; k++) {
        var cand = normalizeStockId(stockId[k]);
        if (/^[A-Z]{2}\d{4,8}$/.test(cand)) {
          want = cand;
          break;
        }
      }
    }
    if (!want) return { success: true, parts: [] };

    var data = readPackzettelSheet_();
    var values = data.values || [];
    var n4pMap = pzBuildN4pOrderToStockMap_(values);
    var parts = [];
    var usedOrders = {};
    for (var i = 0; i < values.length; i++) {
      var row = values[i];
      if (!pzIsPartsSourceRow_(row)) continue;
      if (!pzRowBelongsToStock_(row, want, n4pMap)) continue;
      var on = String(row[3] || "").toUpperCase().replace(/\s+/g, "");
      if (on && usedOrders[on]) continue;
      if (on) usedOrders[on] = true;
      var parsed = pzParseRowParts_(row);
      for (var p = 0; p < parsed.length; p++) parts.push(parsed[p]);
    }
    return { success: true, parts: pzDedupeParts_(parts) };
  } catch (err) {
    return { success: false, message: err.message, parts: [] };
  }
}

function pzRowStockForSearch_(row, n4pMap) {
  var sid = pzIsN4pRow_(row)
    ? pzN4pReferenzStock_(row)
    : (pzIsGettygoRow_(row) ? pzResolveGettygoStock_(row, n4pMap) : (pzIsWorkshopStockId_(row[5]) || pzIsWorkshopStockId_(row[4])));
  if (!sid) {
    var hay = [row[3], row[4], row[5], row[6], row[8], row[1], row[7], row[13]].join(" ");
    sid = pzIsWorkshopStockId_(extractStockIdFromEmailText_(hay));
  }
  return sid || "";
}

function pzBuildSearchIndex_(values, n4pMap) {
  var map = {};
  var bad = {};
  function add(key, sid) {
    var k = String(key || "").replace(/\s+/g, "").toUpperCase();
    if (k.length < 6 || bad[k]) return;
    if (map[k] && map[k] !== sid) {
      delete map[k];
      bad[k] = true;
      return;
    }
    map[k] = sid;
  }
  for (var i = 0; i < (values || []).length; i++) {
    var row = values[i];
    var sid = pzRowStockForSearch_(row, n4pMap);
    if (!sid) continue;
    var text = [row[3], row[4], row[8], row[13]].join(" ");
    var seen = {};
    var re = /\b(N4P\s?\d{5,}|[A-Z]{2}\d{8,}(?:-\d+)?|\d{6,})\b/gi;
    var m;
    while ((m = re.exec(text))) {
      var k = String(m[1]).replace(/\s+/g, "").toUpperCase();
      if (seen[k]) continue;
      seen[k] = true;
      add(k, sid);
      var k0 = k.replace(/^N4P/, "").replace(/^0+/, "");
      if (k0 !== k) add(k0, sid);
    }
  }
  return map;
}

function getPackzettelPartsCache() {
  try {
    var data = readPackzettelSheet_();
    var values = data.values || [];
    var n4pMap = pzBuildN4pOrderToStockMap_(values);
    var byStock = {};
    var usedOrdersByStock = {};
    var searchIndex = pzBuildSearchIndex_(values, n4pMap);
    for (var i = 0; i < values.length; i++) {
      var row = values[i];
      var alfahRow = pzIsAlfahRow_(row);
      var n4Row = pzIsN4pRow_(row);
      var ggRow = !n4Row && pzIsGettygoRow_(row);
      if (!pzIsPartsSourceRow_(row)) continue;
      var want = n4Row
        ? pzN4pReferenzStock_(row)
        : (ggRow ? pzResolveGettygoStock_(row, n4pMap) : (pzIsWorkshopStockId_(row[5]) || pzIsWorkshopStockId_(row[4])));
      if (!want && alfahRow) {
        var plainA = pzRowPlainText_(row).toUpperCase();
        var mA = plainA.match(/\b([A-Z]{2}\d{4,8})\b/);
        if (mA) want = normalizeStockId(mA[1]);
      }
      if (!want) continue;
      var on = String(row[3] || "").toUpperCase().replace(/\s+/g, "");
      if (!usedOrdersByStock[want]) usedOrdersByStock[want] = {};
      if (on && usedOrdersByStock[want][on]) continue;
      if (on) usedOrdersByStock[want][on] = true;
      var parsed = pzParseRowParts_(row);
      if (!parsed || !parsed.length) continue;
      if (!byStock[want]) byStock[want] = [];
      for (var p = 0; p < parsed.length; p++) byStock[want].push(parsed[p]);
    }
    var out = {};
    for (var sid in byStock) {
      if (byStock.hasOwnProperty(sid)) out[sid] = pzDedupeParts_(byStock[sid]);
    }
    return { success: true, byStock: out, searchIndex: searchIndex, version: Date.now() };
  } catch (err) {
    return { success: false, message: err.message, byStock: {} };
  }
}

function aagLieferscheinCandidates_() {
  var ss = SpreadsheetApp.openById(AAG_LIEFERSCHEINE_SHEET_ID);
  var out = [];
  var seen = {};
  function add(sheet) {
    if (!sheet) return;
    var id = String(sheet.getSheetId());
    if (seen[id]) return;
    seen[id] = true;
    out.push(sheet);
  }
  add(ss.getSheetById(AAG_LIEFERSCHEINE_TAB_ID));
  add(ss.getSheetByName(AAG_LIEFERSCHEINE_TAB));
  add(ss.getSheetByName("Hisory 2026"));
  var all = ss.getSheets();
  for (var i = 0; i < all.length; i++) {
    if (String(all[i].getRange(1, 2).getDisplayValue() || "").toLowerCase().indexOf("lieferschein") !== -1) add(all[i]);
  }
  return out;
}

function aagLieferscheinSheet_() {
  var sheets = aagLieferscheinCandidates_();
  return sheets.length ? sheets[0] : null;
}

function aagLieferscheinNorm_(value) {
  return String(value || "").replace(/\s+/g, "").toUpperCase();
}

function aagLieferscheinDate_(value) {
  if (value instanceof Date || Object.prototype.toString.call(value) === "[object Date]") {
    return Utilities.formatDate(new Date(value), "Europe/Berlin", "dd.MM.yyyy");
  }
  return String(value || "").trim();
}

function aagLieferscheinHeaderFromRow_(row) {
  return {
    receiptNumber: aagLieferscheinNorm_(row[1]),
    receiptDate: aagLieferscheinDate_(row[2]),
    customerRef: aagLieferscheinNorm_(row[3]),
    orderNumber: aagLieferscheinNorm_(row[4]),
    priceGross: row[5] === "" || row[5] == null ? "" : Number(row[5]),
    status: String(row[6] || "").trim()
  };
}

function aagLieferscheinPartFromRow_(row) {
  var name = String(row[10] || "").trim();
  if (!name) return null;
  return {
    name: name,
    tag: "AAG",
    supplier: "AAG",
    hersteller: String(row[8] || "").trim(),
    herstellerArtnr: String(row[9] || "").trim(),
    menge: row[11] === "" || row[11] == null ? "" : String(row[11]),
    itemId: String(row[12] || "").trim(),
    positionNumber: String(row[7] || "").trim()
  };
}

function getAagLieferscheinCache() {
  try {
    var sheet = aagLieferscheinSheet_();
    if (!sheet || sheet.getLastRow() < 2) return { success: true, byLs: {}, version: Date.now() };
    var values = sheet.getRange(2, 1, sheet.getLastRow() - 1, 14).getValues();
    var byLs = {};
    for (var i = 0; i < values.length; i++) {
      var header = aagLieferscheinHeaderFromRow_(values[i]);
      if (!/^LS[A-Z0-9-]{5,}$/.test(header.receiptNumber)) continue;
      if (!byLs[header.receiptNumber]) byLs[header.receiptNumber] = header;
    }
    return { success: true, byLs: byLs, version: Date.now() };
  } catch (err) {
    return { success: false, message: String(err.message || err), byLs: {} };
  }
}

function getAlfahOffenCache() {
  try {
    var ss = SpreadsheetApp.openById(ALFAH_OFFEN_SHEET_ID);
    var sheet = ss.getSheetByName(ALFAH_OFFEN_TAB);
    if (!sheet) sheet = ss.getSheets()[0];
    if (!sheet) return { success: false, message: "Tab '" + ALFAH_OFFEN_TAB + "' nicht gefunden", byStock: {}, count: 0 };

    var lastRow = sheet.getLastRow();
    var lastCol = Math.max(5, Math.min(12, sheet.getLastColumn() || 5));
    if (lastRow < 2) return { success: true, byStock: {}, count: 0, version: Date.now() };

    var values = sheet.getRange(1, 1, lastRow, lastCol).getDisplayValues();
    var headerIdx = 1;
    for (var h = 0; h < Math.min(5, values.length); h++) {
      var c0 = String(values[h][0] || "").toLowerCase().replace(/[^a-z0-9äöüß]/g, "");
      if (c0.indexOf("stock") !== -1) {
        headerIdx = h;
        break;
      }
    }

    var hdrRow = values[headerIdx] || [];
    var stockCol = 0;
    var offenSeitCol = 1;
    var bestelltAmCol = 2;
    var durchCol = 3;
    var hinweisCol = 4;

    for (var c = 0; c < hdrRow.length; c++) {
      var normH = String(hdrRow[c] || "").toLowerCase().replace(/[^a-z0-9äöüß]/g, "");
      if (!normH) continue;
      if (normH.indexOf("stock") !== -1) stockCol = c;
      else if (normH.indexOf("offensei") !== -1 || normH === "offen") offenSeitCol = c;
      else if (normH.indexOf("bestell") !== -1) bestelltAmCol = c;
      else if (normH === "durch" || normH.indexOf("bearbeit") !== -1) durchCol = c;
      else if (normH.indexOf("hinweis") !== -1 || normH.indexOf("kommentar") !== -1 || normH.indexOf("bemerkung") !== -1 || normH.indexOf("info") !== -1) hinweisCol = c;
    }

    var byStock = {};
    var count = 0;
    for (var r = headerIdx + 1; r < values.length; r++) {
      var row = values[r];
      var sid = normalizeStockId(row[stockCol]);
      if (!sid || !/^[A-Z0-9]{4,}$/.test(sid)) continue;

      var offenSeit = String(row[offenSeitCol] || "").trim();
      var bestelltAm = String(row[bestelltAmCol] || "").trim();
      var durch = String(row[durchCol] || "").trim();
      var hinweis = String(row[hinweisCol] || "").trim();
      var extra = [];

      for (var ec = 0; ec < row.length; ec++) {
        if (ec === stockCol || ec === offenSeitCol || ec === bestelltAmCol || ec === durchCol || ec === hinweisCol) continue;
        var ev = String(row[ec] || "").trim();
        if (!ev) continue;
        var elabel = String((hdrRow[ec] || "")).trim() || ("Spalte " + String.fromCharCode(65 + ec));
        extra.push({ label: elabel, value: ev });
      }

      var ordered = !!(bestelltAm || durch);
      if (!byStock[sid]) byStock[sid] = [];
      byStock[sid].push({
        row: r + 1,
        stockId: sid,
        offenSeit: offenSeit,
        bestelltAm: bestelltAm,
        durch: durch,
        hinweis: hinweis,
        extra: extra,
        ordered: ordered
      });
      count++;
    }

    return {
      success: true,
      byStock: byStock,
      count: count,
      version: Date.now()
    };
  } catch (err) {
    return { success: false, message: String(err.message || err), byStock: {}, count: 0 };
  }
}

function getAagLieferscheinByLs(receiptNumber) {
  try {
    var want = aagLieferscheinNorm_(receiptNumber);
    if (!/^LS130\d{8,}$/.test(want)) return { success: false, message: "Ungültige Lieferscheinnummer", receipt: null };
    var sheets = aagLieferscheinCandidates_();
    var checked = [];
    for (var s = 0; s < sheets.length; s++) {
      var sheet = sheets[s];
      var last = sheet.getLastRow();
      checked.push(sheet.getName() + " (" + Math.max(0, last - 1) + ")");
      if (last < 2) continue;
      var values = sheet.getRange(2, 1, last - 1, 14).getValues();
      var receipt = null;
      var parts = [];
      for (var i = 0; i < values.length; i++) {
        if (aagLieferscheinNorm_(values[i][1]) !== want) continue;
        if (!receipt) receipt = aagLieferscheinHeaderFromRow_(values[i]);
        var part = aagLieferscheinPartFromRow_(values[i]);
        if (part) parts.push(part);
      }
      if (receipt) {
        receipt.parts = parts;
        return { success: true, found: true, receipt: receipt };
      }
    }
    return {
      success: true,
      found: false,
      receipt: null,
      message: want + " nicht gefunden. Geprüft: " + (checked.join(", ") || "kein AAG-Blatt")
    };
  } catch (err) {
    return { success: false, message: String(err.message || err), receipt: null };
  }
}

  function lagerKistenIsRegalHeader_(v) {
    return /^\s*regal\s+\d+\.\d+\s*$/i.test(String(v == null ? "" : v));
  }

  function lagerKistenCategoryLabel_(v) {
    var s = String(v == null ? "" : v).trim();
    if (!s) return "";
    var up = s.toUpperCase();
    var cats = ["B2A1", "COMPLETE", "TAGESLISTE", "KONTROLLIEREN", "NACHBESTELLT"];
    if (cats.indexOf(up) !== -1) return s;
    if (up.indexOf("RÜCKFRAGE") !== -1 || up.indexOf("RUCKFRAGE") !== -1) return s;
    if (up.indexOf("ÜBERSICHT") !== -1 || up.indexOf("UBERSICHT") !== -1) return s;
    return "";
  }

  function lagerKistenNormalizeRegal_(v) {
    var s = String(v == null ? "" : v).trim();
    var m = s.match(/(\d+)\.(\d+)/);
    if (m) return "Regal " + m[1] + "." + m[2];
    return s;
  }

  function lagerKistenLooksLikeStockId_(v) {
    var s = String(v == null ? "" : v).replace(/\s+/g, "").toUpperCase();
    return /^[A-Z]{2}\d{4,8}$/.test(s);
  }

  function getLagerKistenCachePayload() {
    try {
      var ss = SpreadsheetApp.openById(TAGESLISTE_SHEET_ID);
      var sheet = ss.getSheetByName("LAGER");
      if (!sheet) return { success: false, message: "Tab 'LAGER' nicht gefunden!", items: [], notes: [] };

      var range = sheet.getDataRange();
      var values = range.getValues();
      var cellNotes = range.getNotes();
      var backgrounds = range.getBackgrounds();
      var numRows = values.length;
      var numCols = numRows ? values[0].length : 0;

      var colorLabelMap = {};
      for (var lr = 0; lr < numRows; lr++) {
        for (var lc = 0; lc < numCols; lc++) {
          var label = lagerKistenCategoryLabel_(values[lr][lc]);
          if (!label) continue;
          var hex = String(backgrounds[lr][lc] || "").toLowerCase();
          if (hex && hex !== "#ffffff" && hex !== "#fff" && !colorLabelMap[hex]) {
            colorLabelMap[hex] = label;
          }
        }
      }

      var items = [];
      var looseNotes = [];
      for (var c = 0; c < numCols; c++) {
        var currentRegal = "";
        for (var r = 0; r < numRows; r++) {
          var raw = values[r][c];
          var note = (cellNotes[r] && cellNotes[r][c]) ? String(cellNotes[r][c]).trim() : "";
          if (lagerKistenIsRegalHeader_(raw)) {
            currentRegal = lagerKistenNormalizeRegal_(raw);
            continue;
          }
          if (lagerKistenCategoryLabel_(raw)) continue;
          var txt = String(raw == null ? "" : raw).trim();
          if (!txt) continue;
          if (lagerKistenLooksLikeStockId_(txt)) {
            var bg = String(backgrounds[r][c] || "").toLowerCase();
            items.push({
              stockId: txt.replace(/\s+/g, "").toUpperCase(),
              regal: currentRegal,
              kategorie: colorLabelMap[bg] || "",
              note: note
            });
          } else if (txt.length >= 4 || note) {
            looseNotes.push({
              regal: currentRegal,
              text: txt + (note ? " [Notiz: " + note + "]" : "")
            });
          }
        }
      }

      return { success: true, version: Date.now(), items: items, notes: looseNotes };
    } catch (err) {
      return { success: false, message: err.message, items: [], notes: [] };
    }
  }

  function saveKommentar(stockId, text, action, expectedKommentar, expectedRegal, source) {
    stockId = normalizeStockId(stockId);
    action = String(action || "speichern");
    text = formatAnlieferungPartLines_(text);
    source = String(source || "").toLowerCase();
    if (source === "nachbestellung") {
      var nbForced = saveNachbestellungKommentarUndRegal_(stockId, text, "", expectedKommentar, expectedRegal, true);
      if (nbForced) return nbForced;
      return { success: false, message: "Stock-ID nicht in Nachbestellung gefunden!" };
    }
    var locked = withRefurbStockLock_(stockId, function() {
      var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Refurbisment List");
      if (!sheet) return { found: true, success: false, message: "Reiter 'Refurbisment List' fehlt!" };
      var lastRow = Math.max(2, sheet.getLastRow());
      var data = sheet.getRange(1, 2, lastRow, 1).getValues();

      for (var i = 1; i < data.length; i++) {
        if (cellMatchesStockId(data[i][0], stockId)) {
          var row = i + 1;
          var priorSnapshot = readRefurbRowState_(sheet, row);
          var oldText = priorSnapshot.kommentar;
          var sheetRegal = priorSnapshot.regal;
          if (!baselinesMatch_(oldText, sheetRegal, expectedKommentar, expectedRegal)) {
            if (formatAnlieferungPartLines_(oldText) === text) {
              return {
                found: true,
                success: true,
                alreadySaved: true,
                oldText: oldText,
                sheetRegal: sheetRegal,
                priorSnapshot: priorSnapshot
              };
            }
            var conflictRes = buildConcurrencyConflict_(oldText, sheetRegal);
            conflictRes.found = true;
            return conflictRes;
          }
          sheet.getRange(row, 25).setValue(text);
          SpreadsheetApp.flush();
          var check = formatAnlieferungPartLines_(sheet.getRange(row, 25).getValue());
          if (check != text) return { found: true, success: false, message: "Fehler beim Verifizieren!" };
          return {
            found: true,
            success: true,
            oldText: oldText,
            sheetRegal: sheetRegal,
            priorSnapshot: priorSnapshot
          };
        }
      }
      return { found: false, success: true };
    });

    if (!locked) return { success: false, message: "Speichern fehlgeschlagen" };
    if (locked.conflict) {
      delete locked.found;
      return locked;
    }
    if (!locked.success) {
      delete locked.found;
      return locked;
    }
    if (!locked.found) {
      var nbSave = saveNachbestellungKommentarUndRegal_(stockId, text, "", expectedKommentar, expectedRegal);
      if (nbSave) return nbSave;
      return { success: false, message: "Stock-ID nicht gefunden!" };
    }

    var verlaufEntry = locked.alreadySaved ? null : logKommentarVerlauf_(stockId, locked.oldText, text, action, locked.sheetRegal);
    var dateResult = applyTrackingDateIfEmpty(stockId);
    var msg = locked.alreadySaved ? "Kommentar bereits gespeichert!" : "Kommentar gespeichert!";
    if (dateResult.updated) msg += " Datum gesetzt!";
    if (!dateResult.success) msg += " " + dateResult.message;
    return {
      success: true,
      alreadySaved: !!locked.alreadySaved,
      message: msg,
      verlaufEntry: verlaufEntry,
      savedKommentar: text,
      savedRegal: locked.sheetRegal,
      priorSnapshot: locked.priorSnapshot
    };
  }
  
  function einlagern(stockId, regal, expectedKommentar, expectedRegal) {
    stockId = normalizeStockId(stockId);
    regal = String(regal || "").trim();
    if (!stockId) return { success: false, message: "Keine Stock-ID" };
    if (!regal) return { success: false, message: "Bitte Regal auswählen!" };
    var locked = withRefurbStockLock_(stockId, function() {
      var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Refurbisment List");
      if (!sheet) return { found: true, success: false, message: "Reiter 'Refurbisment List' fehlt!" };
      var lastRow = Math.max(2, sheet.getLastRow());
      var data = sheet.getRange(1, 2, lastRow, 1).getValues();

      for (var i = 1; i < data.length; i++) {
        if (cellMatchesStockId(data[i][0], stockId)) {
          var row = i + 1;
          var priorSnapshot = readRefurbRowState_(sheet, row);
          var sheetKommentar = priorSnapshot.kommentar;
          var sheetRegal = priorSnapshot.regal;
          if (!baselinesMatch_(sheetKommentar, sheetRegal, expectedKommentar, expectedRegal)) {
            var expC = expectedKommentar === undefined ? formatAnlieferungPartLines_(sheetKommentar) : formatAnlieferungPartLines_(expectedKommentar);
            if (sheetRegal === regal && formatAnlieferungPartLines_(sheetKommentar) === expC) {
              return {
                found: true,
                success: true,
                alreadySaved: true,
                sheetKommentar: sheetKommentar,
                sheetRegal: sheetRegal,
                priorSnapshot: priorSnapshot
              };
            }
            var conflictRes = buildConcurrencyConflict_(sheetKommentar, sheetRegal);
            conflictRes.found = true;
            return conflictRes;
          }
          sheet.getRange(row, 28).setValue(regal);
          SpreadsheetApp.flush();
          var check = sheet.getRange(row, 28).getValue();
          if (check != regal) return { found: true, success: false, message: "Fehler beim Verifizieren!" };
          return {
            found: true,
            success: true,
            sheetKommentar: sheetKommentar,
            sheetRegal: sheetRegal,
            priorSnapshot: priorSnapshot
          };
        }
      }
      return { found: false, success: true };
    });

    if (!locked) return { success: false, message: "Speichern fehlgeschlagen" };
    if (locked.conflict) {
      delete locked.found;
      return locked;
    }
    if (!locked.success) {
      delete locked.found;
      return locked;
    }
    if (!locked.found) {
      var nbSave = saveNachbestellungKommentarUndRegal_(stockId, expectedKommentar, regal, expectedKommentar, expectedRegal);
      if (nbSave) return nbSave;
      return { success: false, message: "Stock-ID nicht gefunden!" };
    }

    var verlaufEntry = locked.alreadySaved ? null : logRegalVerlauf_(stockId, locked.sheetRegal, regal, "speichern+regal");
    return {
      success: true,
      alreadySaved: !!locked.alreadySaved,
      message: locked.alreadySaved ? ("Bereits in " + regal + " eingelagert!") : ("In " + regal + " eingelagert!"),
      savedKommentar: locked.sheetKommentar,
      savedRegal: regal,
      verlaufEntry: verlaufEntry,
      priorSnapshot: locked.priorSnapshot
    };
  }

  function assignRegalToRefurb_(stockId, regal) {
    var locked = withRefurbStockLock_(stockId, function() {
      var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Refurbisment List");
      if (!sheet) return { found: false, success: false, message: "Reiter 'Refurbisment List' fehlt!" };
      var lastRow = Math.max(2, sheet.getLastRow());
      var data = sheet.getRange(1, 2, lastRow, 1).getValues();
      for (var i = 1; i < data.length; i++) {
        if (cellMatchesStockId(data[i][0], stockId)) {
          var row = i + 1;
          var oldRegal = String(sheet.getRange(row, 28).getValue() || "").trim();
          if (isProtectedRefurbRegal_(oldRegal)) {
            return { found: true, success: true, skipped: true, already: true, oldRegal: oldRegal };
          }
          var oldNorm = normalizeRegalKeyForCount(oldRegal) || oldRegal;
          if (oldNorm === regal) {
            return { found: true, success: true, already: true, oldRegal: oldRegal || regal };
          }
          sheet.getRange(row, 28).setValue(regal);
          SpreadsheetApp.flush();
          var check = String(sheet.getRange(row, 28).getValue() || "").trim();
          if (check != regal) return { found: true, success: false, oldRegal: oldRegal, message: "Refurb: Verifizieren fehlgeschlagen" };
          return { found: true, success: true, already: false, oldRegal: oldRegal };
        }
      }
      return { found: false, success: true };
    });
    if (!locked || locked.found === undefined) {
      return { found: false, success: false, message: (locked && locked.message) || "Refurb Fehler" };
    }
    return locked;
  }

  function assignRegalToNachbestellungen_(stockId, regal) {
    try {
      var ss = SpreadsheetApp.openById(NACHBESTELL_SHEET_ID);
      var sheet = ss.getSheetByName(NACHBESTELL_TAB);
      if (!sheet) return { found: false, success: true, updated: 0, oldRegals: [] };

      var layout = findNachbestellungSheetLayout(sheet);
      var lagerortCol = layout.lagerortCol;
      var statusCol = layout.statusCol;
      var lastRow = Math.max(2, sheet.getLastRow());
      var lastCol = Math.max(1, Math.min(80, sheet.getLastColumn()));
      if (lagerortCol > lastCol) lagerortCol = Math.min(NACHBESTELL_REGAL_COL, lastCol);
      if (statusCol > lastCol) statusCol = Math.min(NACHBESTELL_STATUS_COL, lastCol);
      var stockCol = getNachbestellungStockIdCol(sheet, layout);
      var data = sheet.getRange(1, 1, lastRow, lastCol).getValues();
      var headerIdx = layout.headerRow - 1;
      var targets = [];
      var oldRegals = [];

      for (var i = headerIdx + 1; i < data.length; i++) {
        if (!cellMatchesStockId(data[i][stockCol - 1], stockId)) continue;
        var rawStatus = String(data[i][statusCol - 1] || "").trim();
        if (nachbestellungIsClosedStatus(rawStatus)) continue;
        targets.push(i + 1);
        oldRegals.push(nachbestellungRegalUiFromCell(data[i][lagerortCol - 1]));
      }

      if (!targets.length) return { found: false, success: true, updated: 0, oldRegals: [] };

      var allowedLv = getNachbestellungLagerortAllowedList(sheet, lagerortCol);
      var regalWrite = nachbestellungLagerortToSheetValue(regal, allowedLv);
      if (regalWrite === null) {
        return { found: true, success: false, updated: 0, oldRegals: oldRegals, message: "Regal nicht in der Nachbestellung-Liste" };
      }

      for (var t = 0; t < targets.length; t++) {
        var lr = sheet.getRange(targets[t], lagerortCol);
        lr.setNumberFormat("@");
        lr.setValue(regalWrite);
      }
      SpreadsheetApp.flush();

      var updated = 0;
      for (var v = 0; v < targets.length; v++) {
        var verifyCell = sheet.getRange(targets[v], lagerortCol).getValue();
        if (!nachbestellungLagerortVerifyMatch(regalWrite, verifyCell)) {
          return { found: true, success: false, updated: updated, oldRegals: oldRegals, message: "NB: Lagerort nicht verifiziert" };
        }
        updated++;
      }
      return { found: true, success: true, updated: updated, oldRegals: oldRegals };
    } catch (err) {
      return { found: false, success: false, updated: 0, oldRegals: [], message: err.message };
    }
  }

  function assignRegalByScan(stockId, regal, action) {
    stockId = normalizeStockId(stockId);
    var regalNorm = normalizeRegalKeyForCount(regal);
    if (!stockId) return { success: false, message: "Keine Stock-ID" };
    if (!regalNorm || !/^Regal\s+\d+\.\d+$/i.test(regalNorm)) {
      return { success: false, message: "Ungültiger Regalplatz" };
    }

    var nb = { found: false, success: true, updated: 0, oldRegals: [] };
    try {
      nb = assignRegalToNachbestellungen_(stockId, regalNorm);
    } catch (nbErr) {
      nb = { found: false, success: false, updated: 0, oldRegals: [], message: nbErr.message };
    }

    var refurb = { found: false, success: true, skipped: false, already: false, oldRegal: "" };
    if (!nb.found) {
      refurb = assignRegalToRefurb_(stockId, regalNorm);
      if (refurb && refurb.found === false && refurb.success === false) {
        return { success: false, message: refurb.message || "Speichern beschäftigt" };
      }
    }

    if (!refurb.found && !nb.found) {
      if (nb.success === false) return { success: false, message: nb.message || "Nachbestellung Fehler" };
      return { success: false, message: "Stock-ID nicht in Refurbishment und nicht in offenen Nachbestellungen gefunden." };
    }

    if (refurb.skipped && !nb.found) {
      return {
        success: false,
        message: stockId + " in Refurbishment auf " + (refurb.oldRegal || "Tagesliste") + " — Scan ändert das nicht.",
        stockId: stockId,
        regal: regalNorm,
        sources: [],
        previousRegal: refurb.oldRegal || "",
        already: true
      };
    }

    var sources = [];
    if (refurb.found && !refurb.skipped) sources.push("Refurbishment");
    if (nb.found) sources.push(nb.updated > 1 ? ("Nachbestellung ×" + nb.updated) : "Nachbestellung");

    var ok = (!refurb.found || refurb.success) && (!nb.found || nb.success);
    var prevRegal = "";
    if (nb.found && nb.oldRegals && nb.oldRegals.length) {
      prevRegal = normalizeRegalKeyForCount(nb.oldRegals[0]) || String(nb.oldRegals[0] || "").trim() || "";
    } else {
      prevRegal = normalizeRegalKeyForCount(refurb.oldRegal) || String(refurb.oldRegal || "").trim() || "";
    }
    var already = false;
    if (nb.found) {
      already = true;
      var na;
      for (na = 0; na < (nb.oldRegals || []).length; na++) {
        var oldNb = normalizeRegalKeyForCount(nb.oldRegals[na]) || String(nb.oldRegals[na] || "").trim();
        if (oldNb !== regalNorm) {
          already = false;
          break;
        }
      }
    } else {
      already = !!refurb.already;
    }
    var msg;
    if (ok) {
      msg = stockId + " → " + regalNorm + " (" + sources.join(" + ") + ")";
      if (already) msg = stockId + " bereits in " + regalNorm;
      else logRegalVerlauf_(stockId, prevRegal, regalNorm, action || "speichern+regal");
    } else {
      var parts = [];
      if (refurb.found && !refurb.skipped && !refurb.success) parts.push(refurb.message || "Refurb Fehler");
      if (nb.found && !nb.success) parts.push(nb.message || "NB Fehler");
      msg = parts.join(" | ") || "Speichern fehlgeschlagen";
    }

    return {
      success: ok,
      message: msg,
      stockId: stockId,
      regal: regalNorm,
      sources: sources,
      previousRegal: prevRegal,
      already: already
    };
  }

  function revertRegalByScan(stockId, previousRegal) {
    stockId = normalizeStockId(stockId);
    if (!stockId) return { success: false, message: "Keine Stock-ID" };
    var regalNorm = normalizeRegalKeyForCount(previousRegal);
    if (regalNorm) {
      var moved = assignRegalByScan(stockId, regalNorm, "regal-revert");
      if (moved) moved.reverted = true;
      return moved;
    }

    var nb = { found: false, success: true, updated: 0, oldRegals: [] };
    try {
      nb = assignRegalToNachbestellungen_(stockId, "");
    } catch (nbErr) {
      nb = { found: false, success: false, updated: 0, oldRegals: [], message: nbErr.message };
    }
    var refurb = { found: false, success: true, skipped: false, oldRegal: "" };
    if (!nb.found) {
      refurb = assignRegalToRefurb_(stockId, "");
      if (refurb && refurb.found === false && refurb.success === false) {
        return { success: false, message: refurb.message || "Speichern beschäftigt" };
      }
    }
    if (!refurb.found && !nb.found) {
      return { success: false, message: "Stock-ID nicht gefunden." };
    }
    if (refurb.skipped && !nb.found) {
      return { success: false, reverted: true, message: "Refurbishment bleibt " + (refurb.oldRegal || "Tagesliste"), stockId: stockId, regal: "", previousRegal: refurb.oldRegal || "" };
    }
    var ok = (!refurb.found || refurb.success) && (!nb.found || nb.success);
    var prev = "";
    if (nb.found && nb.oldRegals && nb.oldRegals.length) {
      prev = normalizeRegalKeyForCount(nb.oldRegals[0]) || String(nb.oldRegals[0] || "").trim() || "";
    } else {
      prev = normalizeRegalKeyForCount(refurb.oldRegal) || String(refurb.oldRegal || "").trim() || "";
    }
    if (ok) logRegalVerlauf_(stockId, prev, "", "regal-revert");
    return {
      success: ok,
      reverted: true,
      message: ok ? (stockId + " zurückgesetzt (kein Regal)") : "Zurücksetzen fehlgeschlagen",
      stockId: stockId,
      regal: "",
      previousRegal: prev
    };
  }

  function saveKommentarUndRegal(stockId, text, regal, expectedKommentar, expectedRegal, source) {
    stockId = normalizeStockId(stockId);
    regal = String(regal || "").trim();
    text = formatAnlieferungPartLines_(text);
    source = String(source || "").toLowerCase();
    if (!stockId) return { success: false, message: "Keine Stock-ID" };
    if (!text.trim()) return { success: false, message: "Bitte erst Kommentar eintragen!" };
    if (source === "nachbestellung") {
      var nbForced = saveNachbestellungKommentarUndRegal_(stockId, text, regal, expectedKommentar, expectedRegal, true);
      if (nbForced) return nbForced;
      return { success: false, message: "Stock-ID nicht in Nachbestellung gefunden!" };
    }

    var locked = withRefurbStockLock_(stockId, function() {
      var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Refurbisment List");
      if (!sheet) return { found: true, success: false, message: "Reiter 'Refurbisment List' fehlt!" };

      var lastRow = Math.max(2, sheet.getLastRow());
      var data = sheet.getRange(1, 2, lastRow, 1).getValues();

      for (var i = 1; i < data.length; i++) {
        if (cellMatchesStockId(data[i][0], stockId)) {
          var row = i + 1;
          var priorSnapshot = readRefurbRowState_(sheet, row);
          var oldText = priorSnapshot.kommentar;
          var sheetRegal = priorSnapshot.regal;
          if (!baselinesMatch_(oldText, sheetRegal, expectedKommentar, expectedRegal)) {
            var sameComment = formatAnlieferungPartLines_(oldText) === text;
            var sameRegal = !regal || sheetRegal === regal;
            var sameStatus = String(priorSnapshot.status || "").trim() === "Teilweise angeliefert";
            if (sameComment && sameRegal && sameStatus) {
              return {
                found: true,
                success: true,
                alreadySaved: true,
                oldText: oldText,
                sheetRegal: sheetRegal,
                finalRegal: regal || sheetRegal,
                priorSnapshot: priorSnapshot
              };
            }
            var conflictRes = buildConcurrencyConflict_(oldText, sheetRegal);
            conflictRes.found = true;
            return conflictRes;
          }
          sheet.getRange(row, 25, 1, 2).setValues([[text, "Teilweise angeliefert"]]);
          sheet.getRange(row, 25).setBackground("#ff0000");
          if (regal) {
            sheet.getRange(row, 28).setValue(regal);
          }
          SpreadsheetApp.flush();

          var verify = sheet.getRange(row, 25, 1, 4).getValues()[0];
          var commentCheck = formatAnlieferungPartLines_(verify[0]);
          var statusCheck = String(verify[1] == null ? "" : verify[1]).trim();
          if (commentCheck != text || statusCheck !== "Teilweise angeliefert") {
            return { found: true, success: false, message: "Fehler beim Verifizieren!" };
          }
          var finalRegal = regal || sheetRegal;
          if (regal) {
            var regalCheck = String(verify[3] == null ? "" : verify[3]).trim();
            if (regalCheck !== regal) return { found: true, success: false, message: "Fehler beim Verifizieren!" };
            finalRegal = regalCheck;
          }
          return {
            found: true,
            success: true,
            oldText: oldText,
            sheetRegal: sheetRegal,
            finalRegal: finalRegal,
            priorSnapshot: priorSnapshot
          };
        }
      }
      return { found: false, success: true };
    });

    if (!locked) return { success: false, message: "Speichern fehlgeschlagen" };
    if (locked.conflict) {
      delete locked.found;
      return locked;
    }
    if (!locked.success) {
      delete locked.found;
      return locked;
    }
    if (!locked.found) {
      var nbSave = saveNachbestellungKommentarUndRegal_(stockId, text, regal, expectedKommentar, expectedRegal);
      if (nbSave) return nbSave;
      return { success: false, message: "Stock-ID nicht gefunden!" };
    }

    var verlaufAction = regal ? "speichern+regal" : "speichern+status";
    var verlaufBatch = locked.alreadySaved
      ? { verlaufEntry: null, verlaufRegalEntry: null }
      : logKommentarAndRegalVerlauf_(stockId, locked.oldText, text, verlaufAction, locked.sheetRegal, regal, "speichern+regal");
    var dateResult = applyTrackingDateIfEmpty(stockId);
    var msg = locked.alreadySaved
      ? (regal ? "Kommentar und Regal bereits gespeichert!" : "Kommentar bereits gespeichert!")
      : (regal
        ? "Kommentar und Regal gespeichert! Status auf Teilweise angeliefert gesetzt."
        : "Kommentar gespeichert! Status auf Teilweise angeliefert gesetzt.");
    if (dateResult.updated) msg += " Datum gesetzt!";
    if (!dateResult.success) msg += " " + dateResult.message;
    return {
      success: true,
      alreadySaved: !!locked.alreadySaved,
      message: msg,
      verlaufEntry: verlaufBatch.verlaufEntry,
      verlaufRegalEntry: verlaufBatch.verlaufRegalEntry,
      savedKommentar: text,
      savedRegal: locked.finalRegal,
      priorSnapshot: locked.priorSnapshot
    };
  }

  function getNachbestellungRegalOverviewEntries() {
    var entries = [];
    try {
      var ss = SpreadsheetApp.openById(NACHBESTELL_SHEET_ID);
      var sheet = ss.getSheetByName(NACHBESTELL_TAB);
      if (!sheet) return entries;

      var layout = findNachbestellungSheetLayout(sheet);
      var lagerortCol = layout.lagerortCol;
      var statusCol = layout.statusCol;
      var lastRow = Math.max(2, sheet.getLastRow());
      var lastCol = Math.max(1, Math.min(80, sheet.getLastColumn()));
      if (lagerortCol > lastCol) lagerortCol = Math.min(NACHBESTELL_REGAL_COL, lastCol);
      if (statusCol > lastCol) statusCol = Math.min(NACHBESTELL_STATUS_COL, lastCol);

      var data = sheet.getRange(1, 1, lastRow, lastCol).getValues();
      var headerIdx = layout.headerRow - 1;
      var header = data[headerIdx];

      var stockCol = getColIndex(header, ["stockid", "stock"]);
      if (stockCol === -1) stockCol = 2;
      var typCol = getColIndex(header, ["art", "nachbestellung", "typ"]);
      if (typCol === -1) typCol = 3;
      var teilCol = getColIndex(header, ["ersatzteil", "teil", "benennung"]);
      if (teilCol === -1) teilCol = 5;
      var artikelCol = getColIndex(header, ["artikelnr", "artikelnummer", "teilenr"]);
      if (artikelCol === -1) artikelCol = 7;

      for (var i = layout.dataStartRow - 1; i < data.length; i++) {
        var stockId = String(data[i][stockCol - 1] || "").trim();
        if (!stockId) continue;

        var regalNorm = normalizeRegalKeyForCount(data[i][lagerortCol - 1]);
        if (!regalNorm || !/^Regal\s+\d+\.\d+$/i.test(regalNorm)) continue;

        entries.push({
          stockId: stockId,
          regal: regalNorm,
          status: String(data[i][statusCol - 1] || "").trim(),
          schaeden: typCol > 0 ? String(data[i][typCol - 1] || "") : "",
          kommBestellung: artikelCol > 0 ? String(data[i][artikelCol - 1] || "") : "",
          kommAnlieferung: teilCol > 0 ? String(data[i][teilCol - 1] || "") : "",
          regalReifen: "",
          source: "nachbestellung"
        });
      }
    } catch (err) {}
    return entries;
  }

  function getStockRegalOverview() {
    try {
      var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Refurbisment List");
      if (!sheet) return { success: false, message: "Reiter 'Refurbisment List' fehlt!", entries: [] };

      var lastRow = Math.max(2, sheet.getLastRow());
      var data = sheet.getRange(1, 1, lastRow, 30).getValues();
      var entries = [];
      var existingKeys = {};

      for (var i = 1; i < data.length; i++) {
        var stockId = String(data[i][1] || "").trim();
        var regal = String(data[i][27] || "").trim();
        if (!stockId) continue;
        if (!/^Regal\s+\d+\.\d+$/i.test(regal)) continue;
        entries.push({
          stockId: stockId,
          regal: regal,
          schaeden: String(data[i][22] || ""),
          kommBestellung: String(data[i][23] || ""),
          kommAnlieferung: String(data[i][24] || ""),
          regalReifen: String(data[i][29] || ""),
          status: String(data[i][25] || ""),
          source: "refurbishment"
        });
        existingKeys[normalizeStockId(stockId) + "|" + regal] = true;
      }

      var nbEntries = getNachbestellungRegalOverviewEntries();
      for (var n = 0; n < nbEntries.length; n++) {
        var nbKey = normalizeStockId(nbEntries[n].stockId) + "|" + nbEntries[n].regal;
        if (!existingKeys[nbKey]) {
          entries.push(nbEntries[n]);
          existingKeys[nbKey] = true;
        }
      }

      entries.sort(function(a, b) {
        var regalMatchA = String(a.regal).match(/^Regal\s+(\d+)\.(\d+)$/i);
        var regalMatchB = String(b.regal).match(/^Regal\s+(\d+)\.(\d+)$/i);

        if (regalMatchA && regalMatchB) {
          var aMain = parseInt(regalMatchA[1], 10);
          var bMain = parseInt(regalMatchB[1], 10);
          if (aMain !== bMain) return aMain - bMain;
          var aSub = parseInt(regalMatchA[2], 10);
          var bSub = parseInt(regalMatchB[2], 10);
          if (aSub !== bSub) return aSub - bSub;
        } else if (regalMatchA) {
          return -1;
        } else if (regalMatchB) {
          return 1;
        } else {
          var regalCompare = String(a.regal).localeCompare(String(b.regal), "de");
          if (regalCompare !== 0) return regalCompare;
        }

        return normalizeStockId(a.stockId).localeCompare(normalizeStockId(b.stockId), "de");
      });

      return { success: true, entries: entries };
    } catch (err) {
      return { success: false, message: err.message, entries: [] };
    }
  }
  
  function triggerCarolMission(stockId) {
    try {
      stockId = normalizeStockId(stockId);
      if (!stockId) return { success: false, message: "Keine Stock-ID", oldRegal: "LEER", carolUrl: "" };

      var locked = withRefurbStockLock_(stockId, function() {
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sheetRefurb = ss.getSheetByName("Refurbisment List");
        if (!sheetRefurb) return { success: false, message: "Reiter Refurbisment List fehlt!", oldRegal: "LEER", carolUrl: "" };

        var lastRowRefurb = Math.max(2, sheetRefurb.getLastRow());
        var dataRefurb = sheetRefurb.getRange(1, 2, lastRowRefurb, 1).getValues();
        var foundRow = -1;
        for (var j = 0; j < dataRefurb.length; j++) {
          if (cellMatchesStockId(dataRefurb[j][0], stockId)) {
            foundRow = j + 1;
            break;
          }
        }
        if (foundRow === -1) {
          return { success: false, message: "Stock-ID " + stockId + " in Refurbisment List nicht gefunden!", oldRegal: "LEER", carolUrl: "" };
        }

        var priorSnapshot = readRefurbRowState_(sheetRefurb, foundRow);
        var oldRegal = priorSnapshot.regal || "LEER";
        var carolUrl = getSheetCarolUrl_(sheetRefurb, foundRow) || String(sheetRefurb.getRange(foundRow, 3).getValue() || "");

        sheetRefurb.getRange(foundRow, 25).setBackground("#00FF00");
        sheetRefurb.getRange(foundRow, 26).setValue("Herausgegeben");
        sheetRefurb.getRange(foundRow, 28).setValue("Tagesliste");
        SpreadsheetApp.flush();

        var verifyT = sheetRefurb.getRange(foundRow, 26, 1, 3).getValues()[0];
        if (String(verifyT[0] || "").trim() !== "Herausgegeben" || String(verifyT[2] || "").trim() !== "Tagesliste") {
          return { success: false, message: "Tagesliste konnte nicht verifiziert werden!", oldRegal: oldRegal, carolUrl: carolUrl };
        }

        return {
          success: true,
          foundRow: foundRow,
          oldRegal: oldRegal,
          carolUrl: carolUrl,
          priorSnapshot: priorSnapshot
        };
      });

      if (!locked || !locked.success) {
        return {
          success: false,
          message: (locked && locked.message) || "Tagesliste fehlgeschlagen",
          oldRegal: "LEER",
          carolUrl: ""
        };
      }

      var log = [];
      var dateResult = applyTrackingDateIfEmpty(stockId);
      if (dateResult.updated) log.push("Datum gesetzt");
      if (dateResult.success && !dateResult.updated) log.push("Datum bereits vorhanden");
      if (!dateResult.success) log.push(dateResult.message);
      log.push("Zeile " + locked.foundRow + " auf Tagesliste gesetzt");

      return {
        success: true,
        oldRegal: locked.oldRegal,
        carolUrl: locked.carolUrl,
        priorSnapshot: locked.priorSnapshot,
        message: log.join(" | ")
      };
    } catch (err) {
      return { success: false, message: "Fehler: " + err.message, oldRegal: "LEER", carolUrl: "" };
    }
  }

  function completeCarolOrder(stockId, text, expectedKommentar, expectedRegal, source) {
    try {
      stockId = normalizeStockId(stockId);
      text = formatAnlieferungPartLines_(text);
      source = String(source || "").toLowerCase();
      if (!stockId) return { success: false, message: "Keine Stock-ID", oldRegal: "LEER", carolUrl: "" };
      if (!text.trim()) return { success: false, message: "Bitte erst Kommentar eintragen!", oldRegal: "LEER", carolUrl: "" };

      var locked = withRefurbStockLock_(stockId, function() {
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sheet = ss.getSheetByName("Refurbisment List");
        if (!sheet) return { found: true, success: false, message: "Reiter 'Refurbisment List' fehlt!", oldRegal: "LEER", carolUrl: "" };

        var lastRow = Math.max(2, sheet.getLastRow());
        var data = sheet.getRange(1, 2, lastRow, 1).getValues();
        var foundRow = -1;
        for (var i = 1; i < data.length; i++) {
          if (cellMatchesStockId(data[i][0], stockId)) {
            foundRow = i + 1;
            break;
          }
        }
        if (foundRow === -1) {
          return { found: false, success: true };
        }

        var priorSnapshot = readRefurbRowState_(sheet, foundRow);
        var oldText = priorSnapshot.kommentar;
        var sheetRegal = priorSnapshot.regal;
        var oldRegal = sheetRegal || "LEER";
        var carolUrl = getSheetCarolUrl_(sheet, foundRow) || String(sheet.getRange(foundRow, 3).getValue() || "");

        var alreadyComment = formatAnlieferungPartLines_(oldText) === text;
        var alreadyTagesliste = String(priorSnapshot.status || "").trim() === "Herausgegeben"
          && String(sheetRegal || "").trim().toLowerCase() === "tagesliste";

        if (!baselinesMatch_(oldText, sheetRegal, expectedKommentar, expectedRegal)) {
          if (alreadyComment && alreadyTagesliste) {
            return {
              found: true,
              success: true,
              alreadySaved: true,
              foundRow: foundRow,
              oldText: oldText,
              sheetRegal: sheetRegal,
              oldRegal: oldRegal,
              carolUrl: carolUrl,
              priorSnapshot: priorSnapshot
            };
          }
          var expRegalNorm = expectedRegal === undefined ? sheetRegal : String(expectedRegal == null ? "" : expectedRegal).trim();
          var isOwnHalfDone = alreadyComment && sheetRegal === expRegalNorm;
          if (!isOwnHalfDone) {
            var conflictRes = buildConcurrencyConflict_(oldText, sheetRegal);
            conflictRes.found = true;
            return conflictRes;
          }
        }

        sheet.getRange(foundRow, 25, 1, 2).setValues([[text, "Herausgegeben"]]);
        sheet.getRange(foundRow, 25).setBackground("#00FF00");
        sheet.getRange(foundRow, 28).setValue("Tagesliste");
        SpreadsheetApp.flush();

        var verify = sheet.getRange(foundRow, 25, 1, 4).getValues()[0];
        var commentCheck = formatAnlieferungPartLines_(verify[0]);
        var statusCheck = String(verify[1] == null ? "" : verify[1]).trim();
        var regalCheck = String(verify[3] == null ? "" : verify[3]).trim();
        if (commentCheck != text || statusCheck !== "Herausgegeben" || regalCheck !== "Tagesliste") {
          return { found: true, success: false, message: "Fehler beim Verifizieren von Kommentar/Tagesliste!", oldRegal: oldRegal, carolUrl: carolUrl };
        }

        return {
          found: true,
          success: true,
          alreadySaved: false,
          foundRow: foundRow,
          oldText: oldText,
          sheetRegal: sheetRegal,
          oldRegal: oldRegal,
          carolUrl: carolUrl,
          priorSnapshot: priorSnapshot
        };
      });

      if (!locked) return { success: false, message: "Speichern fehlgeschlagen", oldRegal: "LEER", carolUrl: "" };
      if (locked.conflict) {
        delete locked.found;
        return locked;
      }
      if (!locked.success) {
        delete locked.found;
        return locked;
      }
      if (!locked.found) {
        return { success: false, message: "Stock-ID " + stockId + " in Refurbisment List nicht gefunden!", oldRegal: "LEER", carolUrl: "" };
      }

      var verlaufEntry = locked.alreadySaved ? null : logKommentarVerlauf_(stockId, locked.oldText, text, "carol", locked.sheetRegal);
      var dateResult = applyTrackingDateIfEmpty(stockId);
      var log = [];
      if (dateResult.updated) log.push("Datum gesetzt");
      else if (dateResult.success && !dateResult.updated) log.push("Datum bereits vorhanden");
      else if (!dateResult.success) log.push(dateResult.message);
      log.push(locked.alreadySaved ? ("Zeile " + locked.foundRow + " bereits auf Tagesliste") : ("Zeile " + locked.foundRow + " auf Tagesliste gesetzt"));

      return {
        success: true,
        alreadySaved: !!locked.alreadySaved,
        oldRegal: locked.oldRegal,
        carolUrl: locked.carolUrl,
        savedKommentar: text,
        savedRegal: "Tagesliste",
        verlaufEntry: verlaufEntry,
        priorSnapshot: locked.priorSnapshot,
        message: log.join(" | ")
      };
    } catch (err) {
      return { success: false, message: "Fehler: " + (err && err.message ? err.message : String(err)), oldRegal: "LEER", carolUrl: "" };
    }
  }

  function verifyNachbestellungMainSaveState_(stockId, target) {
    try {
      var want = normalizeStockId(stockId);
      if (!want) return { success: true, found: false, matches: false };
      var grid = loadNachbestellungGrid_();
      if (!grid) return { success: false, found: false, matches: false, message: "Nachbestellung-Tab nicht gefunden" };
      var cols = grid.cols;
      var openRows = [];
      var anyRows = [];
      for (var r = grid.headerIdx + 1; r < grid.data.length; r++) {
        if (!cellMatchesStockId(grid.data[r][cols.stock], want)) continue;
        var rec = { row: r + 1, data: grid.data[r] };
        anyRows.push(rec);
        if (!nachbestellungIsClosedStatus(cols.status >= 0 ? grid.data[r][cols.status] : "")) openRows.push(rec);
      }
      var use = openRows.length ? openRows : anyRows;
      if (!use.length) return { success: true, found: false, matches: false };
      var currentComments = [];
      var currentRegal = "";
      var currentStatus = "";
      for (var i = 0; i < use.length; i++) {
        var d0 = use[i].data;
        if (cols.kommentar >= 0 && String(d0[cols.kommentar] || "").trim()) currentComments.push(String(d0[cols.kommentar]).trim());
        else if (cols.teil >= 0 && String(d0[cols.teil] || "").trim()) currentComments.push(String(d0[cols.teil]).trim());
        if (!currentRegal && cols.lagerort >= 0) {
          currentRegal = normalizeRegalKeyForCount(d0[cols.lagerort]) || nachbestellungRegalUiFromCell(d0[cols.lagerort]);
        }
        if (!currentStatus && cols.status >= 0) {
          currentStatus = String(d0[cols.status] || "").trim();
        }
      }
      var joinedComment = currentComments.join("\n");
      var wantC = formatAnlieferungPartLines_(target && target.text != null ? target.text : "");
      var wantR = normalizeRegalKeyForCount(target && target.regal ? target.regal : "") || String(target && target.regal ? target.regal : "").trim();
      var curRKey = normalizeRegalKeyForCount(currentRegal) || String(currentRegal || "").trim();
      var kind = String((target && target.kind) || "");
      var matches = false;
      if (kind === "kommentarRegal") {
        matches = (cols.kommentar < 0 || formatAnlieferungPartLines_(joinedComment) === wantC)
          && (!wantR || curRKey === wantR);
      } else if (kind === "einlagern") {
        matches = !wantR || curRKey === wantR;
      } else if (kind === "kommentar") {
        matches = formatAnlieferungPartLines_(joinedComment) === wantC;
      }
      return {
        success: true,
        found: true,
        source: "nachbestellung",
        matches: matches,
        kommentar: joinedComment,
        status: currentStatus,
        regal: currentRegal
      };
    } catch (err) {
      return { success: false, found: false, matches: false, message: err && err.message ? err.message : String(err) };
    }
  }

  function verifyStockSaveState(stockId, target) {
    try {
      stockId = normalizeStockId(stockId);
      target = target || {};
      if (!stockId) return { success: false, found: false, matches: false };
      if (String(target.source || "").toLowerCase() === "nachbestellung") {
        return verifyNachbestellungMainSaveState_(stockId, target);
      }
      var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Refurbisment List");
      if (!sheet) return { success: false, found: false, matches: false };
      var lastRow = Math.max(2, sheet.getLastRow());
      var data = sheet.getRange(1, 2, lastRow, 1).getValues();
      for (var i = 1; i < data.length; i++) {
        if (!cellMatchesStockId(data[i][0], stockId)) continue;
        var row = i + 1;
        var state = readRefurbRowState_(sheet, row);
        var kind = String(target.kind || "");
        var matches = false;
        if (kind === "kommentarRegal") {
          var wantC = formatAnlieferungPartLines_(target.text || "");
          var wantR = String(target.regal || "").trim();
          matches = formatAnlieferungPartLines_(state.kommentar) === wantC
            && (!wantR || state.regal === wantR)
            && String(state.status || "").trim() === "Teilweise angeliefert";
        } else if (kind === "carol") {
          var wantCC = formatAnlieferungPartLines_(target.text || "");
          matches = formatAnlieferungPartLines_(state.kommentar) === wantCC
            && String(state.status || "").trim() === "Herausgegeben"
            && String(state.regal || "").trim().toLowerCase() === "tagesliste";
        } else if (kind === "tagesliste") {
          matches = String(state.status || "").trim() === "Herausgegeben"
            && String(state.regal || "").trim().toLowerCase() === "tagesliste";
        } else if (kind === "kommentar") {
          matches = formatAnlieferungPartLines_(state.kommentar) === formatAnlieferungPartLines_(target.text || "");
        } else if (kind === "einlagern") {
          matches = state.regal === String(target.regal || "").trim();
        }
        return {
          success: true,
          found: true,
          matches: matches,
          kommentar: state.kommentar,
          status: state.status,
          regal: state.regal
        };
      }
      var nbFallback = verifyNachbestellungMainSaveState_(stockId, target);
      if (nbFallback && nbFallback.found) return nbFallback;
      return { success: true, found: false, matches: false };
    } catch (err) {
      return { success: false, found: false, matches: false, message: err && err.message ? err.message : String(err) };
    }
  }

  function verifyNachbestellungSaveState(sheetRow, fieldName, expectedValue, expectedStockId, expectedEntryId) {
    try {
      var ss = SpreadsheetApp.openById(NACHBESTELL_SHEET_ID);
      var sheet = ss.getSheetByName(NACHBESTELL_TAB);
      if (!sheet) return { success: false, found: false, matches: false, message: "Tab '" + NACHBESTELL_TAB + "' nicht gefunden!" };
      var nbLayout = findNachbestellungSheetLayout(sheet);
      var resolved = resolveNachbestellungTargetRow(sheet, nbLayout, sheetRow, expectedStockId, expectedEntryId);
      if (!resolved.ok) return { success: true, found: false, matches: false, message: resolved.message };
      var targetRow = resolved.row;
      var lastCol = Math.max(1, Math.min(80, sheet.getLastColumn()));
      var statusCol = nbLayout.statusCol > lastCol ? Math.min(NACHBESTELL_STATUS_COL, lastCol) : nbLayout.statusCol;
      var lagerortCol = nbLayout.lagerortCol > lastCol ? Math.min(NACHBESTELL_REGAL_COL, lastCol) : nbLayout.lagerortCol;
      var kommCol = findNachbestellungKommentarCol(sheet, nbLayout);
      if (!(kommCol > 0)) kommCol = NACHBESTELL_KOMMENTAR_COL;
      var curStatus = statusCol > 0 ? String(sheet.getRange(targetRow, statusCol).getValue() || "").trim() : "";
      var rawRegal = lagerortCol > 0 ? sheet.getRange(targetRow, lagerortCol).getValue() : "";
      var curRegal = nachbestellungRegalUiFromCell(rawRegal) || String(rawRegal == null ? "" : rawRegal).trim();
      var curKomm = kommCol > 0 && kommCol <= lastCol ? String(sheet.getRange(targetRow, kommCol).getValue() || "") : "";
      var matches = false;
      if (fieldName === "status") {
        var allowedSt = getNachbestellungStatusAllowedList(sheet, statusCol);
        var rawSt = String(expectedValue || "").trim();
        var wantSt = rawSt === "" ? "" : (nachbestellungStatusToSheetValue(rawSt, allowedSt) || rawSt);
        matches = curStatus.toLowerCase() === String(wantSt || "").trim().toLowerCase();
      } else if (fieldName === "regal") {
        var allowedLv = getNachbestellungLagerortAllowedList(sheet, lagerortCol);
        var rawRg = String(expectedValue || "").trim();
        var wantRg = rawRg === "" ? "" : (nachbestellungLagerortToSheetValue(rawRg, allowedLv) || rawRg);
        matches = nachbestellungLagerortVerifyMatch(wantRg, rawRegal);
      } else if (fieldName === "kommentar" || fieldName === "comment") {
        matches = curKomm.replace(/\r\n/g, "\n") === String(expectedValue == null ? "" : expectedValue).replace(/\r\n/g, "\n");
      }
      return {
        success: true,
        found: true,
        row: targetRow,
        matches: matches,
        status: curStatus,
        regal: curRegal,
        kommentar: curKomm
      };
    } catch (err) {
      return { success: false, found: false, matches: false, message: err && err.message ? err.message : String(err) };
    }
  }

  var WMS_GOOGLE_SYNC_CACHE_KEY = "wms_google_sync_health_v1";

  function pingGoogleSync(forceFresh) {
    var cache = null;
    try { cache = CacheService.getScriptCache(); } catch (e) { cache = null; }
    if (!forceFresh && cache) {
      try {
        var raw = cache.get(WMS_GOOGLE_SYNC_CACHE_KEY);
        if (raw) {
          var parsed = JSON.parse(raw);
          if (parsed && typeof parsed.ok === "boolean") {
            parsed.cached = true;
            parsed.serverNow = Date.now();
            return parsed;
          }
        }
      } catch (e2) {}
    }
    var t0 = Date.now();
    try {
      var ss = SpreadsheetApp.getActiveSpreadsheet();
      var sheet = ss ? ss.getSheetByName("Refurbisment List") : null;
      if (!sheet) {
        var miss = { ok: false, sheetMs: Date.now() - t0, checkedAt: Date.now(), cached: false, message: "Refurbisment List fehlt" };
        if (cache) { try { cache.put(WMS_GOOGLE_SYNC_CACHE_KEY, JSON.stringify(miss), 10); } catch (e3) {} }
        return miss;
      }
      sheet.getRange(1, 1).getValue();
      var sheetMs = Date.now() - t0;
      var okRes = { ok: true, sheetMs: sheetMs, checkedAt: Date.now(), cached: false };
      if (cache) { try { cache.put(WMS_GOOGLE_SYNC_CACHE_KEY, JSON.stringify(okRes), 20); } catch (e4) {} }
      return okRes;
    } catch (err) {
      var errRes = { ok: false, sheetMs: Date.now() - t0, checkedAt: Date.now(), cached: false, message: err && err.message ? err.message : String(err) };
      if (cache) { try { cache.put(WMS_GOOGLE_SYNC_CACHE_KEY, JSON.stringify(errRes), 10); } catch (e5) {} }
      return errRes;
    }
  }

function getNachbestellungen(includeKomplett) {
    try {
      var ss = SpreadsheetApp.openById(NACHBESTELL_SHEET_ID);
      var sheet = ss.getSheetByName(NACHBESTELL_TAB);
      if (!sheet) return { success: false, message: "Tab '" + NACHBESTELL_TAB + "' nicht gefunden!", entries: [], lagerortOptions: [], statusOptions: [] };

      var layout = findNachbestellungSheetLayout(sheet);
      var lagerortCol = layout.lagerortCol;
      var statusCol = layout.statusCol;
      var lastColBound = Math.max(1, Math.min(80, sheet.getLastColumn()));
      if (lagerortCol > lastColBound) lagerortCol = Math.min(NACHBESTELL_REGAL_COL, lastColBound);
      if (statusCol > lastColBound) statusCol = Math.min(NACHBESTELL_STATUS_COL, lastColBound);
      var lagerortOptions = getNachbestellungLagerortAllowedList(sheet, lagerortCol);
      var statusOptions = getNachbestellungStatusAllowedList(sheet, statusCol);

      var lastRow = Math.max(2, sheet.getLastRow());
      var lastCol = Math.max(1, Math.min(80, sheet.getLastColumn()));
      var data = sheet.getRange(1, 1, lastRow, lastCol).getValues();

      var headerIdx = layout.headerRow - 1;
      var header = data[headerIdx];
      var cols = {};
      for (var c = 0; c < header.length; c++) {
        var txt = String(header[c] || "").toLowerCase().replace(/[^a-z0-9äöüß]/g, '');
        if (!cols.date && (txt === "datum" || txt === "date")) cols.date = c;
        if (!cols.stock && (txt.indexOf("stock") !== -1)) cols.stock = c;
        if (!cols.url && (txt.indexOf("carol") !== -1 || txt.indexOf("url") !== -1 || txt.indexOf("link") !== -1)) cols.url = c;
        if (!cols.typ && (txt.indexOf("typ") !== -1 || txt.indexOf("art") !== -1 || txt.indexOf("bestellung") !== -1 || txt.indexOf("beschreibung") !== -1)) cols.typ = c;
        if (!cols.person && (txt.indexOf("team") !== -1 || txt.indexOf("name") !== -1 || txt.indexOf("person") !== -1 || txt.indexOf("mechaniker") !== -1)) cols.person = c;
        if (!cols.teil && (txt.indexOf("teil") !== -1 || txt.indexOf("article") !== -1 || txt.indexOf("ersatzteil") !== -1 || txt.indexOf("benennung") !== -1)) cols.teil = c;
        if (!cols.preis && (txt.indexOf("preis") !== -1 || txt.indexOf("kosten") !== -1 || txt.indexOf("price") !== -1)) cols.preis = c;
        if (!cols.artikel && (txt.indexOf("artikelnr") !== -1 || txt.indexOf("artikelnummer") !== -1 || txt.indexOf("article") !== -1 || txt.indexOf("teilenr") !== -1)) cols.artikel = c;
        if (!cols.kommentar && (txt === "kommentar" || txt.indexOf("kommentar") !== -1 || txt.indexOf("notiz") !== -1 || txt.indexOf("bemerkung") !== -1 || txt.indexOf("anmerkung") !== -1)) cols.kommentar = c;
      }
      cols.status = statusCol - 1;

      if (cols.stock === undefined) {
        for (var bc = 0; bc < header.length; bc++) {
          var sample = String(data[headerIdx + 1] ? data[headerIdx + 1][bc] : "").trim();
          if (/^[A-Z]{2}\d{4,}/.test(sample)) { cols.stock = bc; break; }
        }
      }

      if (cols.stock === undefined) return { success: false, message: "Spalte 'Stock ID' nicht gefunden!", entries: [], lagerortOptions: lagerortOptions, statusOptions: statusOptions };

      var entryIdCol = getSheetEntryIdCol(sheet, NACHBESTELL_ENTRYID_COL);
      var kommCol1 = findNachbestellungKommentarCol(sheet, layout);
      if (cols.kommentar === undefined && kommCol1 > 0) cols.kommentar = kommCol1 - 1;

      var entries = [];
      
      for (var i = headerIdx + 1; i < data.length; i++) {
        var stockId = String(data[i][cols.stock] || "").trim();
        
        if (!stockId) continue;

        var rawStatus = cols.status !== undefined ? String(data[i][cols.status] || "").trim() : "";
        var isClosed = nachbestellungIsClosedStatus(rawStatus);
        var isKomplett = String(rawStatus || "").toLowerCase().indexOf("komplett angeliefert") !== -1;
        if (isClosed && !(includeKomplett && isKomplett)) continue;

        var dateVal = cols.date !== undefined ? data[i][cols.date] : "";
        var dateStr = "";
        if (dateVal instanceof Date) {
          dateStr = Utilities.formatDate(dateVal, "Europe/Berlin", "dd.MM.yyyy");
        } else if (Object.prototype.toString.call(dateVal) === '[object Date]') {
          dateStr = Utilities.formatDate(dateVal, "Europe/Berlin", "dd.MM.yyyy");
        } else {
          var rawDate = String(dateVal || "");
          var jsDateMatch = rawDate.match(/(\w+)\s(\w+)\s(\d{1,2})\s(\d{4})/);
          if (jsDateMatch) {
            var months = {Jan:1,Feb:2,Mar:3,Apr:4,May:5,Jun:6,Jul:7,Aug:8,Sep:9,Oct:10,Nov:11,Dec:12};
            var mm = months[jsDateMatch[2]] || 0;
            var dd = parseInt(jsDateMatch[3], 10);
            var yyyy = parseInt(jsDateMatch[4], 10);
            if (mm > 0) {
              dateStr = (dd < 10 ? "0" : "") + dd + "." + (mm < 10 ? "0" : "") + mm + "." + yyyy;
            } else {
              dateStr = rawDate;
            }
          } else {
            dateStr = rawDate;
          }
        }

        var typ = cols.typ !== undefined ? String(data[i][cols.typ] || "").trim() : "";

        var regalVal = "";
        if (lastCol >= lagerortCol) {
          var rawL = data[i][lagerortCol - 1];
          regalVal = nachbestellungRegalUiFromCell(rawL);
        }

        var entryIdVal = (entryIdCol > 0 && (lastCol >= entryIdCol)) ? String(data[i][entryIdCol - 1] || "").trim() : "";

        entries.push({
          row: i + 1,
          entryId: entryIdVal,
          date: dateStr,
          stockId: stockId,
          url: cols.url !== undefined ? String(data[i][cols.url] || "").trim() : "",
          typ: typ,
          person: cols.person !== undefined ? String(data[i][cols.person] || "").trim() : "",
          teil: cols.teil !== undefined ? String(data[i][cols.teil] || "").trim() : "",
          preis: cols.preis !== undefined ? String(data[i][cols.preis] || "").trim() : "",
          artikel: cols.artikel !== undefined ? String(data[i][cols.artikel] || "").trim() : "",
          status: cols.status !== undefined ? String(data[i][cols.status] || "").trim() : "",
          closed: isClosed,
          regal: regalVal,
          kommentar: cols.kommentar !== undefined ? String(data[i][cols.kommentar] || "").trim() : ""
        });
      }

      entries.sort(function(a, b) {
        var ma = String(a.date).match(/^(\d{2})\.(\d{2})\.(\d{4})$/);
        var mb = String(b.date).match(/^(\d{2})\.(\d{2})\.(\d{4})$/);
        if (ma && mb) {
          var da = new Date(parseInt(ma[3], 10), parseInt(ma[2], 10) - 1, parseInt(ma[1], 10)).getTime();
          var db = new Date(parseInt(mb[3], 10), parseInt(mb[2], 10) - 1, parseInt(mb[1], 10)).getTime();
          if (da !== db) return db - da;
        }
        return b.row - a.row;
      });

      return { success: true, entries: entries, lagerortOptions: lagerortOptions, statusOptions: statusOptions };
    } catch (err) {
      return { success: false, message: err.message, entries: [], lagerortOptions: [], statusOptions: [] };
    }
  }

function getNachbestellungenForStock(stockId) {
    try {
      var wantStock = normalizeStockId(stockId);
      if (!wantStock) return { success: true, entries: [], openCount: 0, closedCount: 0 };

      var ss = SpreadsheetApp.openById(NACHBESTELL_SHEET_ID);
      var sheet = ss.getSheetByName(NACHBESTELL_TAB);
      if (!sheet) return { success: false, message: "Tab '" + NACHBESTELL_TAB + "' nicht gefunden!", entries: [] };

      var layout = findNachbestellungSheetLayout(sheet);
      var statusCol = layout.statusCol;
      var lagerortCol = layout.lagerortCol;
      var lastRow = Math.max(2, sheet.getLastRow());
      var lastCol = Math.max(1, Math.min(80, sheet.getLastColumn()));
      if (lagerortCol > lastCol) lagerortCol = Math.min(NACHBESTELL_REGAL_COL, lastCol);
      if (statusCol > lastCol) statusCol = Math.min(NACHBESTELL_STATUS_COL, lastCol);
      var data = sheet.getRange(1, 1, lastRow, lastCol).getValues();

      var headerIdx = layout.headerRow - 1;
      var header = data[headerIdx];
      var cols = {};
      for (var c = 0; c < header.length; c++) {
        var txt = String(header[c] || "").toLowerCase().replace(/[^a-z0-9äöüß]/g, '');
        if (!cols.date && (txt === "datum" || txt === "date")) cols.date = c;
        if (!cols.stock && (txt.indexOf("stock") !== -1)) cols.stock = c;
        if (!cols.url && (txt.indexOf("carol") !== -1 || txt.indexOf("url") !== -1 || txt.indexOf("link") !== -1)) cols.url = c;
        if (!cols.typ && (txt.indexOf("typ") !== -1 || txt.indexOf("art") !== -1 || txt.indexOf("bestellung") !== -1 || txt.indexOf("beschreibung") !== -1)) cols.typ = c;
        if (!cols.teil && (txt.indexOf("teil") !== -1 || txt.indexOf("article") !== -1 || txt.indexOf("ersatzteil") !== -1 || txt.indexOf("benennung") !== -1)) cols.teil = c;
        if (!cols.artikel && (txt.indexOf("artikelnr") !== -1 || txt.indexOf("artikelnummer") !== -1 || txt.indexOf("article") !== -1 || txt.indexOf("teilenr") !== -1)) cols.artikel = c;
        if (!cols.kommentar && (txt === "kommentar" || txt.indexOf("kommentar") !== -1 || txt.indexOf("notiz") !== -1 || txt.indexOf("bemerkung") !== -1 || txt.indexOf("anmerkung") !== -1)) cols.kommentar = c;
      }
      cols.status = statusCol - 1;

      if (cols.stock === undefined) {
        for (var bc = 0; bc < header.length; bc++) {
          var sample = String(data[headerIdx + 1] ? data[headerIdx + 1][bc] : "").trim();
          if (/^[A-Z]{2}\d{4,}/.test(sample)) { cols.stock = bc; break; }
        }
      }
      if (cols.stock === undefined) return { success: false, message: "Spalte 'Stock ID' nicht gefunden!", entries: [] };

      var entryIdCol = getSheetEntryIdCol(sheet, NACHBESTELL_ENTRYID_COL);
      var kommColStock = findNachbestellungKommentarCol(sheet, layout);
      if (cols.kommentar === undefined && kommColStock > 0) cols.kommentar = kommColStock - 1;

      var entries = [];
      var openCount = 0;
      var closedCount = 0;
      for (var i = headerIdx + 1; i < data.length; i++) {
        if (!cellMatchesStockId(data[i][cols.stock], wantStock)) continue;

        var rawStatus = cols.status !== undefined ? String(data[i][cols.status] || "").trim() : "";
        var isClosed = nachbestellungIsClosedStatus(rawStatus);
        if (isClosed) closedCount++; else openCount++;

        var dateVal = cols.date !== undefined ? data[i][cols.date] : "";
        var dateStr = "";
        if (dateVal instanceof Date) {
          dateStr = Utilities.formatDate(dateVal, "Europe/Berlin", "dd.MM.yyyy");
        } else if (Object.prototype.toString.call(dateVal) === '[object Date]') {
          dateStr = Utilities.formatDate(dateVal, "Europe/Berlin", "dd.MM.yyyy");
        } else {
          dateStr = String(dateVal || "");
        }

        var regalVal = "";
        if (lastCol >= lagerortCol) regalVal = nachbestellungRegalUiFromCell(data[i][lagerortCol - 1]);

        entries.push({
          row: i + 1,
          entryId: (entryIdCol > 0 && lastCol >= entryIdCol) ? String(data[i][entryIdCol - 1] || "").trim() : "",
          date: dateStr,
          stockId: String(data[i][cols.stock] || "").trim(),
          typ: cols.typ !== undefined ? String(data[i][cols.typ] || "").trim() : "",
          teil: cols.teil !== undefined ? String(data[i][cols.teil] || "").trim() : "",
          artikel: cols.artikel !== undefined ? String(data[i][cols.artikel] || "").trim() : "",
          status: rawStatus,
          regal: regalVal,
          kommentar: cols.kommentar !== undefined ? String(data[i][cols.kommentar] || "").trim() : "",
          closed: isClosed
        });
      }

      var lagerortOptions = getNachbestellungLagerortAllowedList(sheet, lagerortCol);
      var statusOptions = getNachbestellungStatusAllowedList(sheet, statusCol);
      return { success: true, stockId: stockId, entries: entries, openCount: openCount, closedCount: closedCount, lagerortOptions: lagerortOptions, statusOptions: statusOptions };
    } catch (err) {
      return { success: false, message: err.message, entries: [] };
    }
  }

function resolveNachbestellungTargetRow(sheet, nbLayout, sheetRow, expectedStockId, expectedEntryId) {
  var lastRow = Math.max(1, sheet.getLastRow());
  var stockCol = getNachbestellungStockIdCol(sheet, nbLayout);
  var eidCol = getSheetEntryIdCol(sheet, NACHBESTELL_ENTRYID_COL);
  var expStock = normalizeStockId(expectedStockId);
  var expEntry = String(expectedEntryId || "").trim();
  var dataStartIdx = Math.max(0, nbLayout.dataStartRow - 1);

  if (!expStock && !expEntry) {
    return { row: sheetRow, ok: true };
  }

  if (sheetRow >= 1 && sheetRow <= lastRow) {
    var rowStock = stockCol > 0 ? normalizeStockId(sheet.getRange(sheetRow, stockCol).getValue()) : "";
    var rowEntry = eidCol > 0 ? String(sheet.getRange(sheetRow, eidCol).getValue() || "").trim() : "";
    var entryOk = expEntry ? (rowEntry === expEntry) : true;
    var stockOk = expStock ? (rowStock === expStock) : true;
    if (entryOk && stockOk) {
      return { row: sheetRow, ok: true };
    }
  }

  if (expEntry && eidCol > 0) {
    var eids = sheet.getRange(1, eidCol, lastRow, 1).getValues();
    var eidMatches = [];
    for (var i = dataStartIdx; i < eids.length; i++) {
      if (String(eids[i][0] || "").trim() === expEntry) eidMatches.push(i + 1);
    }
    if (eidMatches.length === 1) return { row: eidMatches[0], ok: true, relocated: true };
    if (eidMatches.length > 1 && expStock && stockCol > 0) {
      for (var m = 0; m < eidMatches.length; m++) {
        var rs = normalizeStockId(sheet.getRange(eidMatches[m], stockCol).getValue());
        if (rs === expStock) return { row: eidMatches[m], ok: true, relocated: true };
      }
    }
  }

  if (expStock && stockCol > 0) {
    var stocks = sheet.getRange(1, stockCol, lastRow, 1).getValues();
    var stockMatches = [];
    for (var j = dataStartIdx; j < stocks.length; j++) {
      if (normalizeStockId(stocks[j][0]) === expStock) stockMatches.push(j + 1);
    }
    if (stockMatches.length === 1) return { row: stockMatches[0], ok: true, relocated: true };
    if (stockMatches.length > 1) {
      return { row: -1, ok: false, message: "Mehrere Zeilen mit Stock-ID " + expStock + " gefunden – bitte Liste aktualisieren (🔄) und erneut speichern." };
    }
  }

  return { row: -1, ok: false, message: "Zeile für '" + (expStock || expEntry) + "' nicht mehr gefunden – Liste hat sich geändert. Bitte aktualisieren (🔄)." };
}

function updateNachbestellung(sheetRow, fieldName, value, expectedStockId, expectedEntryId) {
    try {
      var autoLagerortWrite = null;
      var ss = SpreadsheetApp.openById(NACHBESTELL_SHEET_ID);
      var sheet = ss.getSheetByName(NACHBESTELL_TAB);
      if (!sheet) return { success: false, message: "Tab nicht gefunden!" };

      var nbLayout = findNachbestellungSheetLayout(sheet);

      var resolved = resolveNachbestellungTargetRow(sheet, nbLayout, sheetRow, expectedStockId, expectedEntryId);
      if (!resolved.ok) return { success: false, message: resolved.message };
      sheetRow = resolved.row;

      if (fieldName === "regal") {
        var lagerortCol = nbLayout.lagerortCol;
        var lcW = Math.max(1, sheet.getLastColumn());
        if (lagerortCol > lcW) lagerortCol = Math.min(NACHBESTELL_REGAL_COL, lcW);
        var allowedLv = getNachbestellungLagerortAllowedList(sheet, lagerortCol);
        var rawIn = String(value || "").trim();
        var regalWrite = rawIn === "" ? "" : nachbestellungLagerortToSheetValue(rawIn, allowedLv);
        if (rawIn !== "" && regalWrite === null) {
          return { success: false, message: "Lagerort nicht in der Sheet-Liste. Bitte passenden Eintrag wählen." };
        }
        var lr = sheet.getRange(sheetRow, lagerortCol);
        var oldRegalVal = lr.getValue();
        lr.setNumberFormat("@");
        lr.setValue(regalWrite);
        SpreadsheetApp.flush();
        var verifyCell = lr.getValue();
        if (!nachbestellungLagerortVerifyMatch(regalWrite, verifyCell)) return { success: false, message: "Lagerort konnte nicht verifiziert werden!" };
        var nbStock = normalizeStockId(expectedStockId);
        if (nbStock) logRegalVerlauf_(nbStock, oldRegalVal, regalWrite, "speichern+regal");
        return { success: true, message: "Lagerort gespeichert!" };
      }

      if (fieldName === "kommentar" || fieldName === "comment") {
        var kommColW = findNachbestellungKommentarCol(sheet, nbLayout);
        if (!(kommColW > 0)) kommColW = NACHBESTELL_KOMMENTAR_COL;
        var kommText = String(value == null ? "" : value);
        sheet.getRange(sheetRow, kommColW).setValue(kommText);
        SpreadsheetApp.flush();
        var kommCheck = String(sheet.getRange(sheetRow, kommColW).getValue() || "");
        if (kommCheck.replace(/\r\n/g, "\n") !== kommText.replace(/\r\n/g, "\n")) {
          return { success: false, message: "Kommentar konnte nicht verifiziert werden!" };
        }
        return { success: true, message: "Kommentar gespeichert!" };
      }

      if (fieldName === "status") {
        var statusColW = nbLayout.statusCol;
        var scW = Math.max(1, sheet.getLastColumn());
        if (statusColW > scW) statusColW = Math.min(NACHBESTELL_STATUS_COL, scW);
        var allowedSt = getNachbestellungStatusAllowedList(sheet, statusColW);
        var rawSt = String(value || "").trim();
        var statusWrite = rawSt === "" ? "" : nachbestellungStatusToSheetValue(rawSt, allowedSt);
        if (rawSt !== "" && statusWrite === null) {
          return { success: false, message: "Status nicht in der Sheet-Liste. Bitte passenden Eintrag wählen." };
        }
        var stCell = sheet.getRange(sheetRow, statusColW);
        var oldStatusLc = String(stCell.getValue() || "").trim().toLowerCase();
        stCell.setValue(statusWrite);
        if (statusColW > 0) {
          var nbStamp = (statusWrite !== "" && statusWrite != null) ? new Date() : "";
          sheet.getRange(sheetRow, statusColW + 1).setValue(nbStamp);
        }
        SpreadsheetApp.flush();
        var verifySt = String(stCell.getValue() || "").trim();
        if (rawSt !== "" && verifySt.toLowerCase() !== String(statusWrite || "").trim().toLowerCase()) {
          return { success: false, message: "Status konnte nicht verifiziert werden!" };
        }
        value = statusWrite;
        var newStatusLc = String(statusWrite || "").trim().toLowerCase();
        if (oldStatusLc.indexOf("teilweise angeliefert") !== -1 && newStatusLc.indexOf("komplett angeliefert") !== -1) {
          var lagerortColAuto = nbLayout.lagerortCol;
          var lcAuto = Math.max(1, sheet.getLastColumn());
          if (lagerortColAuto > lcAuto) lagerortColAuto = Math.min(NACHBESTELL_REGAL_COL, lcAuto);
          var currentLagerort = sheet.getRange(sheetRow, lagerortColAuto).getValue();
          if (normalizeRegalKeyForCount(currentLagerort)) {
            var allowedLvAuto = getNachbestellungLagerortAllowedList(sheet, lagerortColAuto);
            autoLagerortWrite = nachbestellungTageslisteAutomatikSheetValue(allowedLvAuto);
            if (autoLagerortWrite !== null) {
              var lrAuto = sheet.getRange(sheetRow, lagerortColAuto);
              lrAuto.setNumberFormat("@");
              lrAuto.setValue(autoLagerortWrite);
              SpreadsheetApp.flush();
            }
          }
        }
      } else {
        var lastCol = Math.max(1, Math.min(80, sheet.getLastColumn()));
        var headerData = sheet.getRange(1, 1, Math.min(10, sheet.getLastRow()), lastCol).getValues();
        var headerIdx = nbLayout.headerRow - 1;
        var header = headerData[headerIdx];
        var colMap = {};
        for (var c = 0; c < header.length; c++) {
          var txt = String(header[c] || "").toLowerCase().replace(/[^a-z0-9äöüß]/g, '');
          if (txt.indexOf("teil") !== -1 || txt.indexOf("benennung") !== -1 || txt.indexOf("ersatzteil") !== -1) colMap["teil"] = c + 1;
          if (txt.indexOf("artikelnr") !== -1 || txt.indexOf("artikelnummer") !== -1 || txt.indexOf("teilenr") !== -1) colMap["artikel"] = c + 1;
        }
        var targetCol = colMap[fieldName];
        if (!targetCol) return { success: false, message: "Spalte '" + fieldName + "' nicht gefunden!" };
        sheet.getRange(sheetRow, targetCol).setValue(value);
        SpreadsheetApp.flush();
      }

      var lastCol = Math.max(1, Math.min(80, sheet.getLastColumn()));
      var extraMsgs = [];
      var exitSyncRes = null;
      if (fieldName === "status") {
        var rowTyp = getNachbestellungRowTyp(sheet, sheetRow, nbLayout, lastCol);
        var rowStockId = normalizeStockId(sheet.getRange(sheetRow, getNachbestellungStockIdCol(sheet, nbLayout)).getValue());
        var valLcStatus = String(value || "").toLowerCase();
        var isExitTyp = rowTyp.toLowerCase().indexOf("exit") !== -1;
        var isKomplettAngeliefert = valLcStatus.indexOf("komplett angeliefert") !== -1;
        var wasAlreadyKomplett = oldStatusLc.indexOf("komplett angeliefert") !== -1;

        if (isExitTyp) {
          exitSyncRes = syncNachbestellungStatusToInputExit(ss, sheet, sheetRow, value, nbLayout);
          if (exitSyncRes && exitSyncRes.message) extraMsgs.push(exitSyncRes.message);
        }

        if (isExitTyp && isKomplettAngeliefert && !wasAlreadyKomplett) {
          var exitBeschreibung = "";
          var exitHdr = sheet.getRange(nbLayout.headerRow, 1, 1, lastCol).getValues()[0];
          var exitTeilCol = getColIndex(exitHdr, ["ersatzteil", "teil", "benennung"]);
          if (exitTeilCol !== -1) exitBeschreibung = String(sheet.getRange(sheetRow, exitTeilCol).getValue() || "").trim();
          if (!rowStockId) {
            var exitRowData = sheet.getRange(sheetRow, 1, 1, lastCol).getValues()[0];
            for (var er = 0; er < exitRowData.length; er++) {
              var exitCell = String(exitRowData[er] || "").trim();
              if (!rowStockId && /^[A-Z]{2}\d{4,}/i.test(exitCell)) rowStockId = normalizeStockId(exitCell);
            }
          }
          extraMsgs.push(sendInfoLagerExitChat_(rowStockId, exitBeschreibung));
        }
      }

      var msg = "Gespeichert!";
      if (autoLagerortWrite) extraMsgs.push("Lagerort auf " + autoLagerortWrite + " gesetzt");
      for (var m = 0; m < extraMsgs.length; m++) {
        if (extraMsgs[m]) msg += " | " + extraMsgs[m];
      }
      var result = { success: true, message: msg };
      if (exitSyncRes) {
        result.exitSyncOk = !!exitSyncRes.ok;
        result.exitSyncMessage = exitSyncRes.message || "";
      }
      if (autoLagerortWrite) {
        result.newRegal = nachbestellungRegalUiFromCell(autoLagerortWrite) || autoLagerortWrite;
      }
      return result;
    } catch (err) {
      return { success: false, message: err.message };
    }
  }

function looksLikeUuid_(val) {
  return /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i.test(String(val || "").trim());
}

function getSheetEntryIdCol(sheet, fallbackCol) {
  if (!sheet) return fallbackCol || 0;
  var lastRow = Math.max(1, sheet.getLastRow());
  var lastCol = Math.max(1, Math.min(80, sheet.getLastColumn()));
  var scanHdrRows = Math.min(10, lastRow);
  var hdrBlock = sheet.getRange(1, 1, scanHdrRows, lastCol).getValues();
  for (var hr = 0; hr < hdrBlock.length; hr++) {
    for (var c = 0; c < hdrBlock[hr].length; c++) {
      var txt = String(hdrBlock[hr][c] || "").toLowerCase().replace(/[^a-z0-9äöüß]/g, "");
      if (txt === "entryid" || txt.indexOf("entryid") !== -1) return c + 1;
    }
  }
  if (lastRow >= 2) {
    var ranges = [];
    var topCount = Math.min(40, lastRow - 1);
    ranges.push(sheet.getRange(2, 1, topCount, lastCol).getValues());
    if (lastRow > 42) {
      var botStart = Math.max(2, lastRow - 39);
      ranges.push(sheet.getRange(botStart, 1, lastRow - botStart + 1, lastCol).getValues());
    }
    var bestCol = 0;
    var bestHits = 0;
    for (var col = 0; col < lastCol; col++) {
      var hits = 0;
      for (var ri = 0; ri < ranges.length; ri++) {
        var block = ranges[ri];
        for (var r = 0; r < block.length; r++) {
          if (looksLikeUuid_(block[r][col])) hits++;
        }
      }
      if (hits > bestHits) {
        bestHits = hits;
        bestCol = col + 1;
      }
    }
    if (bestCol > 0 && bestHits >= 1) return bestCol;
  }
  return fallbackCol || 0;
}

function getNachbestellungStockIdCol(sheet, nbLayout) {
  var hdr = sheet.getRange(nbLayout.headerRow, 1, 1, Math.min(80, sheet.getLastColumn())).getValues()[0];
  var col = getColIndex(hdr, ["stockid", "stock"]);
  return col !== -1 ? col : 2;
}

function normExitMatchText_(val) {
  return String(val == null ? "" : val).trim().toLowerCase().replace(/\s+/g, " ");
}

function exitDatesClose_(a, b) {
  if (!a || !b) return false;
  var ta = a instanceof Date ? a.getTime() : new Date(a).getTime();
  var tb = b instanceof Date ? b.getTime() : new Date(b).getTime();
  if (!isNaN(ta) && !isNaN(tb)) return Math.abs(ta - tb) <= 120000;
  return normExitMatchText_(a) === normExitMatchText_(b);
}

function findInputExitCol_(exitSheet, exactTerms, partialTerms, fallbackCol) {
  var lastCol = Math.max(1, Math.min(80, exitSheet.getLastColumn()));
  var scanRows = Math.min(5, Math.max(1, exitSheet.getLastRow()));
  var hdrs = exitSheet.getRange(1, 1, scanRows, lastCol).getValues();
  for (var r = 0; r < hdrs.length; r++) {
    if (exactTerms && exactTerms.length) {
      var exact = getColIndexExact(hdrs[r], exactTerms);
      if (exact !== -1) return exact;
    }
  }
  for (var r2 = 0; r2 < hdrs.length; r2++) {
    if (partialTerms && partialTerms.length) {
      var part = getColIndex(hdrs[r2], partialTerms);
      if (part !== -1) return part;
    }
  }
  return fallbackCol;
}

function findInputExitRowByKeys(exitSheet, stockId, entryId, nbGrund, nbDatum) {
  var lastRow = Math.max(1, exitSheet.getLastRow());
  if (lastRow < 2) return { row: -1, message: "Input Exit: leer" };
  var maxCols = Math.max(1, exitSheet.getMaxColumns());
  var eidCol = getSheetEntryIdCol(exitSheet, 27);
  var stockCol = findInputExitCol_(exitSheet, ["stockid", "stock id"], ["stockid", "stock"], 2);
  var grundCol = findInputExitCol_(exitSheet, ["grund"], ["grund", "ersatzteil"], 4);
  var datumCol = findInputExitCol_(exitSheet, ["datum"], ["datum", "date"], 1);
  var statusCol = findInputExitCol_(exitSheet, ["status"], ["status"], INPUT_EXIT_STATUS_COL);
  var targetE = String(entryId || "").trim().toLowerCase();
  var eids = null;

  if (eidCol > 0 && eidCol <= maxCols) {
    eids = exitSheet.getRange(2, eidCol, lastRow - 1, 1).getValues();
  }

  if (targetE && eids) {
    var eidMatches = [];
    for (var i = 0; i < eids.length; i++) {
      if (String(eids[i][0] || "").trim().toLowerCase() === targetE) eidMatches.push(i + 2);
    }
    if (eidMatches.length === 1) return { row: eidMatches[0] };
    if (eidMatches.length > 1) {
      if (stockId) {
        for (var k = 0; k < eidMatches.length; k++) {
          if (cellMatchesStockId(exitSheet.getRange(eidMatches[k], stockCol).getValue(), stockId)) {
            return { row: eidMatches[k] };
          }
        }
      }
      return { row: -1, message: "Input Exit: EntryID mehrfach vorhanden – bitte prüfen." };
    }
  }

  if (stockId && stockCol <= maxCols) {
    var stocks = exitSheet.getRange(2, stockCol, lastRow - 1, 1).getValues();
    var stockMatches = [];
    for (var j = 0; j < stocks.length; j++) {
      if (cellMatchesStockId(stocks[j][0], stockId)) stockMatches.push(j + 2);
    }
    if (stockMatches.length === 1) {
      var onlyRow = stockMatches[0];
      var onlyEid = eids ? String(eids[onlyRow - 2][0] || "").trim() : "";
      var onlyGrund = grundCol <= maxCols ? exitSheet.getRange(onlyRow, grundCol).getValue() : "";
      var onlyDatum = datumCol <= maxCols ? exitSheet.getRange(onlyRow, datumCol).getValue() : "";
      var grundOk = !!(nbGrund && normExitMatchText_(onlyGrund) === normExitMatchText_(nbGrund));
      var datumOk = exitDatesClose_(onlyDatum, nbDatum);
      if (!targetE || !onlyEid || grundOk || datumOk) {
        return { row: onlyRow };
      }
    }
    if (stockMatches.length > 1) {
      var nbGrundNorm = normExitMatchText_(nbGrund);
      var byGrund = [];
      var byDatum = [];
      var byBoth = [];
      for (var sm = 0; sm < stockMatches.length; sm++) {
        var rNum = stockMatches[sm];
        var gVal = grundCol <= maxCols ? normExitMatchText_(exitSheet.getRange(rNum, grundCol).getValue()) : "";
        var dVal = datumCol <= maxCols ? exitSheet.getRange(rNum, datumCol).getValue() : "";
        var gHit = !!(nbGrundNorm && gVal === nbGrundNorm);
        var dHit = exitDatesClose_(dVal, nbDatum);
        if (gHit && dHit) byBoth.push(rNum);
        if (gHit) byGrund.push(rNum);
        if (dHit) byDatum.push(rNum);
      }
      if (byBoth.length === 1) return { row: byBoth[0] };
      if (byDatum.length === 1) return { row: byDatum[0] };
      if (byGrund.length === 1) return { row: byGrund[0] };
      var openNoEid = [];
      for (var sm2 = 0; sm2 < stockMatches.length; sm2++) {
        var r2 = stockMatches[sm2];
        var rowE2 = eids ? String(eids[r2 - 2][0] || "").trim() : "";
        var rowSt2 = statusCol <= maxCols ? String(exitSheet.getRange(r2, statusCol).getValue() || "").trim() : "";
        if (!rowE2 && !nachbestellungIsClosedStatus(rowSt2)) openNoEid.push(r2);
      }
      if (openNoEid.length === 1) return { row: openNoEid[0] };
      return { row: -1, message: "Input Exit: mehrere Zeilen für " + stockId + " – EntryID nicht zugeordnet." };
    }
  }
  return { row: -1, message: "Input Exit: Zeile für " + (stockId || entryId) + " nicht gefunden" };
}

function exitChatThreadKey_(stockId) {
  return "exit-" + String(stockId || "").replace(/[^a-zA-Z0-9_-]/g, "").toUpperCase();
}

function infoLagerWebhookPostUrl_() {
  var base = String(INFO_LAGER_EXIT_WEBHOOK_URL || "");
  if (!base) return "";
  if (base.indexOf("messageReplyOption=") !== -1) return base;
  return base + (base.indexOf("?") >= 0 ? "&" : "?") + "messageReplyOption=REPLY_MESSAGE_FALLBACK_TO_NEW_THREAD";
}

function buildInfoLagerExitCardPayload_(stockId, beschreibung, hudUrl) {
  var besch = String(beschreibung || "").trim();
  var text = stockId + (besch ? ("\n-> " + besch) : "") + "\nEXIT";
  return {
    text: text,
    thread: { threadKey: exitChatThreadKey_(stockId) },
    cardsV2: [{
      cardId: "exit-" + String(stockId || "").replace(/[^a-zA-Z0-9_-]/g, ""),
      card: {
        header: {
          title: String(stockId || "")
        },
        sections: [{
          widgets: [{
            buttonList: {
              buttons: [{
                text: "Werkstattmappe Erstellen",
                onClick: {
                  openLink: { url: String(hudUrl || EXIT_HUD_WEB_APP_URL) }
                }
              }]
            }
          }]
        }]
      }
    }]
  };
}

function sendInfoLagerExitChat_(stockId, beschreibung) {
  try {
    stockId = String(stockId || "").trim();
    if (!stockId) return "Info Lager: keine Stock-ID";
    if (!INFO_LAGER_EXIT_WEBHOOK_URL) return "Info Lager: Webhook fehlt";
    beschreibung = String(beschreibung || "").trim();
    var text = stockId + (beschreibung ? ("\n-> " + beschreibung) : "") + "\nEXIT";
    if (!INFO_LAGER_EXIT_HUD_BUTTON) {
      var resPlain = UrlFetchApp.fetch(INFO_LAGER_EXIT_WEBHOOK_URL, {
        method: "post",
        contentType: "application/json",
        payload: JSON.stringify({ text: text }),
        muteHttpExceptions: true
      });
      if (resPlain.getResponseCode() >= 200 && resPlain.getResponseCode() < 300) return "EXIT an Info Lager gesendet";
      return "Info Lager Fehler (" + resPlain.getResponseCode() + ")";
    }
    var hudUrl = EXIT_HUD_WEB_APP_URL
      + "?stockId=" + encodeURIComponent(stockId)
      + "&grund=" + encodeURIComponent(beschreibung);
    var payload = buildInfoLagerExitCardPayload_(stockId, beschreibung, hudUrl);
    var res = UrlFetchApp.fetch(infoLagerWebhookPostUrl_(), {
      method: "post",
      contentType: "application/json",
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    });
    var code = res.getResponseCode();
    if (code >= 200 && code < 300) return "EXIT an Info Lager gesendet";

    var resText = UrlFetchApp.fetch(INFO_LAGER_EXIT_WEBHOOK_URL, {
      method: "post",
      contentType: "application/json",
      payload: JSON.stringify({ text: text }),
      muteHttpExceptions: true
    });
    if (resText.getResponseCode() >= 200 && resText.getResponseCode() < 300) {
      return "EXIT an Info Lager gesendet (Text-Fallback)";
    }
    return "Info Lager Fehler (" + code + ")";
  } catch (err) {
    return "Info Lager Fehler: " + err.message;
  }
}

function syncNachbestellungStatusToInputExit(ss, nbSheet, sheetRow, statusValue, nbLayout) {
  try {
    var exitSheet = ss.getSheetByName(INPUT_EXIT_TAB);
    if (!exitSheet) return { ok: false, message: "Input Exit: Tab nicht gefunden" };
    var nbLastCol = Math.max(1, Math.min(80, nbSheet.getLastColumn()));
    var nbHdr = nbSheet.getRange(nbLayout.headerRow, 1, 1, nbLastCol).getValues()[0];
    var stockCol = getNachbestellungStockIdCol(nbSheet, nbLayout);
    var eidCol = getSheetEntryIdCol(nbSheet, NACHBESTELL_ENTRYID_COL);
    var teilCol = getColIndex(nbHdr, ["ersatzteil", "teil", "benennung"]);
    var datumCol = getColIndexExact(nbHdr, ["datum", "date"]);
    if (datumCol === -1) datumCol = 1;
    var stockId = normalizeStockId(nbSheet.getRange(sheetRow, stockCol).getValue());
    var entryId = eidCol > 0 ? String(nbSheet.getRange(sheetRow, eidCol).getValue() || "").trim() : "";
    var nbGrund = teilCol > 0 ? String(nbSheet.getRange(sheetRow, teilCol).getValue() || "").trim() : "";
    var nbDatum = datumCol > 0 ? nbSheet.getRange(sheetRow, datumCol).getValue() : "";
    if (!stockId && !entryId) return { ok: false, message: "Input Exit: Keine Stock-ID/EntryID" };
    var exitMatch = findInputExitRowByKeys(exitSheet, stockId, entryId, nbGrund, nbDatum);
    var exitRow = exitMatch.row;
    if (exitRow === -1) return { ok: false, message: exitMatch.message || "Input Exit: Zeile nicht gefunden" };
    var exitStatusCol = findInputExitCol_(exitSheet, ["status"], ["status"], INPUT_EXIT_STATUS_COL);
    var exitDateCol = findInputExitCol_(exitSheet, ["statusänderung", "statusanderung"], ["statusänderung", "statusanderung"], INPUT_EXIT_STATUS_DATE_COL);
    var statusCell = exitSheet.getRange(exitRow, exitStatusCol);
    var allowedSt = getNachbestellungStatusAllowedList(exitSheet, exitStatusCol);
    var rawSt = String(statusValue || "").trim();
    var statusWrite = rawSt === "" ? "" : nachbestellungStatusToSheetValue(rawSt, allowedSt);
    if (rawSt !== "" && statusWrite === null) statusWrite = rawSt;
    var validation = statusCell.getDataValidation();
    statusCell.setValue(statusWrite);
    var stamp = (statusWrite !== "" && statusWrite != null) ? new Date() : "";
    exitSheet.getRange(exitRow, exitDateCol).setValue(stamp);
    if (nbLayout.statusCol > 0) {
      nbSheet.getRange(sheetRow, nbLayout.statusCol + 1).setValue(stamp);
    }
    SpreadsheetApp.flush();
    var verifySt = String(statusCell.getValue() || "").trim();
    if (rawSt !== "" && verifySt.toLowerCase() !== String(statusWrite || "").trim().toLowerCase()) {
      statusCell.clearDataValidations();
      statusCell.setValue(statusWrite);
      if (validation) statusCell.setDataValidation(validation);
      SpreadsheetApp.flush();
      verifySt = String(statusCell.getValue() || "").trim();
    }
    var verified = rawSt === "" || verifySt.toLowerCase() === String(statusWrite || "").trim().toLowerCase();
    return {
      ok: verified,
      message: verified ? ("Input Exit Z" + exitRow + " → " + verifySt) : ("Input Exit Z" + exitRow + " nicht verifiziert")
    };
  } catch (err) {
    return { ok: false, message: "Input Exit Fehler: " + err.message };
  }
}

function nachbestellungTypShouldPrintWerkstattauftrag(typ) {
  var t = String(typ || "").trim().toLowerCase();
  if (!t) return false;
  if (t.indexOf("exit") !== -1) return false;
  if (t.indexOf("erstbestellung") !== -1 && t.indexOf("falsch") !== -1) return true;
  if (t.indexOf("nachbestellung") !== -1 && t.indexOf("falsch") !== -1) return true;
  if (t.indexOf("mechanik") !== -1 && t.indexOf("nachbestellung") !== -1) return true;
  if (t.indexOf("q-check") !== -1 || t.indexOf("qcheck") !== -1) return true;
  if (t.indexOf("verschwunden") !== -1) return true;
  return false;
}

function getNachbestellungRowTyp(sheet, sheetRow, nbLayout, lastCol) {
  var hdrData = sheet.getRange(nbLayout.headerRow, 1, 1, lastCol).getValues()[0];
  var typCol = getColIndex(hdrData, ["artdernachbestellung", "art der nachbestellung"]);
  if (typCol === -1) typCol = getColIndex(hdrData, ["art", "bestellung"]);
  if (typCol === -1) typCol = getColIndex(hdrData, ["typ"]);
  if (typCol === -1) return "";
  return String(sheet.getRange(sheetRow, typCol).getValue() || "").trim();
}

function getWmsUserCapabilities() {
    return {
      werkstattAuftragPrint: true
    };
  }

function formatWerkstattauftragDate_() {
  return Utilities.formatDate(new Date(), "Europe/Berlin", "dd.MM.yyyy");
}

function fillWerkstattauftragSheet_(zielSheet, stockId, beschreibung) {
  var dateStr = formatWerkstattauftragDate_();
  var desc = String(beschreibung || "").trim();
  zielSheet.getRange("B10").setValue(dateStr);
  zielSheet.getRange("D10").setValue(stockId);
  zielSheet.getRange("D18").setValue(desc);
  var markeModell = lookupHemauMarkeModell(stockId);
  if (markeModell) {
    zielSheet.getRange("B13:D13").setValue(markeModell);
  } else {
    zielSheet.getRange("B13:D13").clearContent();
  }
  return { dateStr: dateStr, markeModell: markeModell, desc: desc };
}

function verifyWerkstattauftragSheet_(zielSheet, stockId, beschreibung, strictDesc) {
  if (!zielSheet) return { ok: false, message: "Kein Werkstattauftrag-Blatt" };
  var filledStock = String(zielSheet.getRange("D10").getValue() || "").trim();
  var filledDesc = String(zielSheet.getRange("D18").getValue() || "").trim();
  if (!cellMatchesStockId(filledStock, stockId)) return { ok: false, message: "Stock-ID nicht verifiziert" };
  if (!filledDesc) return { ok: false, message: "Beschreibung leer" };
  if (strictDesc !== false && beschreibung && filledDesc !== String(beschreibung).trim()) {
    return { ok: false, message: "Beschreibung nicht verifiziert" };
  }
  return { ok: true };
}

function exportWerkstattauftragPdf_(spreadsheetId, zielSheet) {
  var gid = zielSheet ? zielSheet.getSheetId() : "";
  var exportUrl = "https://docs.google.com/spreadsheets/d/" + spreadsheetId + "/export?exportFormat=pdf&format=pdf"
    + (gid !== "" && gid != null ? "&gid=" + gid : "")
    + "&portrait=true&size=A4&fitw=true&gridlines=false"
    + "&top_margin=0.3&bottom_margin=0.3&left_margin=0.3&right_margin=0.3"
    + "&sheetnames=false&printtitle=false&pagenumbers=false"
    + "&r1=0&c1=0&r2=46&c2=15";
  var token = ScriptApp.getOAuthToken();
  var response = UrlFetchApp.fetch(exportUrl, {
    headers: { Authorization: "Bearer " + token },
    muteHttpExceptions: true,
    followRedirects: true
  });
  var code = response.getResponseCode();
  var blob = response.getBlob();
  var bytes = blob.getBytes();
  var isPdf = bytes && bytes.length >= 4
    && bytes[0] === 0x25 && bytes[1] === 0x50 && bytes[2] === 0x44 && bytes[3] === 0x46;
  if (code !== 200 || !isPdf) {
    var hint = "HTTP " + code;
    try {
      var body = String(response.getContentText() || "").replace(/\s+/g, " ").slice(0, 120);
      if (body) hint += " · " + body;
    } catch (e) {}
    return { success: false, message: "PDF-Export fehlgeschlagen (" + hint + ")", printB64: "" };
  }
  if (!bytes || bytes.length < 100) {
    return { success: false, message: "PDF leer oder ungültig", printB64: "" };
  }
  return {
    success: true,
    message: "",
    printB64: Utilities.base64Encode(bytes)
  };
}

function trashWerkstattauftragTempFile_(fileId) {
  if (!fileId) return;
  try {
    DriveApp.getFileById(fileId).setTrashed(true);
  } catch (err) {
    try {
      SpreadsheetApp.openById(fileId).getSheets();
    } catch (e2) {}
  }
}

function buildWerkstattauftragPrint_(stockId, beschreibung, strictDesc) {
  var lock = null;
  var gotLock = false;
  var tempId = "";
  try {
    stockId = normalizeStockId(stockId);
    if (!stockId) return { success: false, message: "Keine Stock-ID", printB64: "" };

    var sourceSs = SpreadsheetApp.openById(AUFTRAG_SHEET_ID);
    var template = sourceSs.getSheetByName(AUFTRAG_TAB);
    if (!template) return { success: false, message: "Tab '" + AUFTRAG_TAB + "' nicht gefunden", printB64: "" };

    var filled = null;
    var pdf = { success: false, message: "", printB64: "" };

    try {
      var tempSs = SpreadsheetApp.create("WMS_WA_" + stockId + "_" + Date.now());
      tempId = tempSs.getId();
      var copied = template.copyTo(tempSs);
      copied.setName(AUFTRAG_TAB);
      var sheets = tempSs.getSheets();
      for (var si = 0; si < sheets.length; si++) {
        if (sheets[si].getSheetId() !== copied.getSheetId()) {
          tempSs.deleteSheet(sheets[si]);
        }
      }
      filled = fillWerkstattauftragSheet_(copied, stockId, beschreibung);
      SpreadsheetApp.flush();
      Utilities.sleep(800);
      var verifyTemp = verifyWerkstattauftragSheet_(copied, stockId, beschreibung, strictDesc);
      if (!verifyTemp.ok) {
        return { success: false, message: "Auftrag: " + verifyTemp.message, printB64: "" };
      }
      pdf = exportWerkstattauftragPdf_(tempId, copied);
      if (!pdf.success) pdf = exportWerkstattauftragPdf_(tempId, null);
    } catch (tempErr) {
      pdf = { success: false, message: "Temp: " + tempErr.message, printB64: "" };
    }

    if (!pdf.success) {
      lock = LockService.getScriptLock();
      gotLock = lock.tryLock(30000);
      if (!gotLock) {
        return { success: false, message: "Werkstattauftrag beschäftigt – bitte kurz erneut versuchen", printB64: "" };
      }
      filled = fillWerkstattauftragSheet_(template, stockId, beschreibung);
      SpreadsheetApp.flush();
      Utilities.sleep(500);
      var verifyMain = verifyWerkstattauftragSheet_(template, stockId, beschreibung, strictDesc);
      if (!verifyMain.ok) {
        return { success: false, message: "Auftrag: " + verifyMain.message, printB64: "" };
      }
      pdf = exportWerkstattauftragPdf_(AUFTRAG_SHEET_ID, template);
      if (!pdf.success) {
        return { success: false, message: pdf.message || "PDF-Export fehlgeschlagen", printB64: "" };
      }
    }

    var msg = "Werkstattauftrag befüllt (" + stockId + ")";
    if (filled && filled.dateStr) msg += " · " + filled.dateStr;
    if (filled && filled.markeModell) msg += " + " + filled.markeModell;
    return { success: true, message: msg, printB64: pdf.printB64 };
  } catch (err) {
    return { success: false, message: "Auftrag Fehler: " + err.message, printB64: "" };
  } finally {
    trashWerkstattauftragTempFile_(tempId);
    if (gotLock && lock) {
      try { lock.releaseLock(); } catch (e3) {}
    }
  }
}

function deleteWerkstattauftragTempSheet_(ss, tempSheet) {
  if (!ss || !tempSheet) return;
  try {
    ss.deleteSheet(tempSheet);
  } catch (err) {
    try { tempSheet.setName("TMP_WA_DEL_" + Date.now()); tempSheet.hideSheet(); } catch (e2) {}
  }
}

function verifyWerkstattauftragFill(stockId, beschreibung, strictDesc) {
    var zielSs = SpreadsheetApp.openById(AUFTRAG_SHEET_ID);
    var zielSheet = zielSs.getSheetByName(AUFTRAG_TAB);
    if (!zielSheet) return { ok: false, message: "Tab '" + AUFTRAG_TAB + "' nicht gefunden" };
    var check = verifyWerkstattauftragSheet_(zielSheet, stockId, beschreibung, strictDesc);
    if (!check.ok) return check;
    return { ok: true, sheet: zielSheet };
  }

function lookupHemauMarkeModell(stockId) {
    try {
      stockId = normalizeStockId(stockId);
      if (!stockId) return "";
      var ss = SpreadsheetApp.openById(HEMAU_SHEET_ID);
      var sheet = ss.getSheetByName(HEMAU_REFURB_TAB);
      if (!sheet) return "";
      var lastRow = Math.max(2, sheet.getLastRow());
      var stockColData = sheet.getRange(1, HEMAU_REFURB_STOCK_COL, lastRow, 1).getValues();
      var markeColData = sheet.getRange(1, HEMAU_REFURB_MARKE_COL, lastRow, 1).getValues();
      var found = "";
      for (var s = 1; s < stockColData.length; s++) {
        if (!cellMatchesStockId(stockColData[s][0], stockId)) continue;
        var marke = String((markeColData[s] && markeColData[s][0]) || "").trim();
        if (marke) found = marke;
      }
      return found;
    } catch (err) {
      return "";
    }
  }

function autoFillWerkstattauftrag(stockId, beschreibung) {
    var res = buildWerkstattauftragPrint_(stockId, beschreibung, true);
    if (res.success) return res.message;
    return res.message || "";
  }

function prepareWerkstattauftragPrint(stockId, beschreibung, strictDesc) {
    return buildWerkstattauftragPrint_(stockId, beschreibung, strictDesc);
  }

function requestWerkstattauftragPrint(stockId, beschreibung, typ) {
    try {
      var prep = buildWerkstattauftragPrint_(stockId, beschreibung, true);
      if (prep.success) return prep;
      var relaxed = buildWerkstattauftragPrint_(stockId, beschreibung, false);
      if (relaxed.success) return relaxed;
      return { success: false, message: prep.message || relaxed.message || "Druck nicht möglich" };
    } catch (err) {
      return { success: false, message: err.message };
    }
  }

function getHeutigeReifenausgabe() {
  try {
    var sheet = SpreadsheetApp.openById(TAGESLISTE_SHEET_ID).getSheetByName(TAGESLISTE_TAB);
    if (!sheet) return { success: false, message: "Tab '" + TAGESLISTE_TAB + "' nicht gefunden!", entries: [] };

    var data = sheet.getDataRange().getValues();
    if (data.length < 2) return { success: true, entries: [] };

    var headerIdx = -1;
    for (var h = 0; h < Math.min(10, data.length); h++) {
      var rowLc = data[h].map(function(c) { return String(c || "").toLowerCase(); });
      if (rowLc.some(function(c) { return c.indexOf("stock") !== -1; })) { headerIdx = h; break; }
    }
    if (headerIdx === -1) headerIdx = 0;

    var header = data[headerIdx];
    var cols = {};
    for (var c = 0; c < header.length; c++) {
      var txt = String(header[c] || "").toLowerCase().replace(/[^a-z0-9äöüß]/g, '');
      if (!cols.date && (txt === "datum" || txt === "date")) cols.date = c;
      if (!cols.stock && (txt.indexOf("stock") !== -1)) cols.stock = c;
      if (!cols.reifen && (txt.indexOf("reifen") !== -1)) cols.reifen = c;
    }
    if (cols.stock === undefined) return { success: false, message: "Spalte 'Stock ID' nicht gefunden!", entries: [] };
    if (cols.reifen === undefined) return { success: false, message: "Spalte 'Reifen' nicht gefunden!", entries: [] };

    var today = new Date(); today.setHours(0,0,0,0);
    var tomorrow = new Date(today); tomorrow.setDate(tomorrow.getDate() + 1);
    var dayAfter = new Date(tomorrow); dayAfter.setDate(dayAfter.getDate() + 1);

    var entries = [];
    for (var i = headerIdx + 1; i < data.length; i++) {
      var stockId = String(data[i][cols.stock] || "").trim();
      if (!stockId) continue;

      var reifenVal = String(data[i][cols.reifen] || "").trim().toLowerCase();
      var isReifen   = (reifenVal === "2 reifen"  || reifenVal === "4 reifen");
      var isGestellt = (reifenVal === "2 gestellt" || reifenVal === "4 gestellt");
      if (!isReifen && !isGestellt) continue;

      var dateVal = cols.date !== undefined ? data[i][cols.date] : null;
      var dateObj = null, dateStr = "";
      if (dateVal instanceof Date || Object.prototype.toString.call(dateVal) === '[object Date]') {
        dateObj = new Date(dateVal); dateObj.setHours(0,0,0,0);
        dateStr = Utilities.formatDate(dateVal, "Europe/Berlin", "dd.MM.yyyy");
      } else {
        var raw = String(dateVal || "");
        var m = raw.match(/^(\d{1,2})\.(\d{1,2})\.(\d{4})$/);
        if (m) { dateObj = new Date(+m[3], +m[2]-1, +m[1]); dateObj.setHours(0,0,0,0); dateStr = raw; }
      }
      if (!dateObj || dateObj < today || dateObj >= dayAfter) continue;

      entries.push({
        row: i + 1,
        date: dateStr,
        stockId: stockId,
        reifen: String(data[i][cols.reifen] || "").trim(),
        amount: reifenVal.indexOf("4") !== -1 ? 4 : 2,
        gestellt: isGestellt,
        reifenCol: cols.reifen + 1
      });
    }

    entries.sort(function(a, b) {
      if (a.gestellt !== b.gestellt) return a.gestellt ? 1 : -1;
      var ma = String(a.date).match(/^(\d{2})\.(\d{2})\.(\d{4})$/);
      var mb = String(b.date).match(/^(\d{2})\.(\d{2})\.(\d{4})$/);
      if (ma && mb) {
        var da = new Date(parseInt(ma[3], 10), parseInt(ma[2], 10) - 1, parseInt(ma[1], 10)).getTime();
        var db = new Date(parseInt(mb[3], 10), parseInt(mb[2], 10) - 1, parseInt(mb[1], 10)).getTime();
        if (da !== db) return da - db;
      }
      return a.row - b.row;
    });

    return { success: true, entries: entries };
  } catch (err) {
    return { success: false, message: err.message, entries: [] };
  }
}

function updateReifenGestellt(sheetRow, reifenCol, newValue) {
  try {
    var ss = SpreadsheetApp.openById(TAGESLISTE_SHEET_ID);
    var sheet = ss.getSheetByName(TAGESLISTE_TAB);
    if (!sheet) return { success: false, message: "Tab nicht gefunden!" };
    sheet.getRange(sheetRow, reifenCol).setValue(newValue);
    SpreadsheetApp.flush();
    var verify = String(sheet.getRange(sheetRow, reifenCol).getValue() || "").trim().toLowerCase();
    if (verify === newValue.toLowerCase()) {
      return { success: true, message: "Gespeichert!" };
    }
    return { success: false, message: "Verifikation fehlgeschlagen: '" + verify + "'" };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

function stelleAlleReifen(entries) {
  try {
    var ss = SpreadsheetApp.openById(TAGESLISTE_SHEET_ID);
    var sheet = ss.getSheetByName(TAGESLISTE_TAB);
    if (!sheet) return { success: false, message: "Tab nicht gefunden!" };
    var updated = 0;
    var failed = 0;
    for (var i = 0; i < entries.length; i++) {
      var e = entries[i];
      if (e.gestellt) continue;
      var newVal = e.amount === 4 ? "4 gestellt" : "2 gestellt";
      sheet.getRange(e.row, e.reifenCol).setValue(newVal);
      updated++;
    }
    SpreadsheetApp.flush();
    for (var j = 0; j < entries.length; j++) {
      var en = entries[j];
      if (en.gestellt) continue;
      var expected = en.amount === 4 ? "4 gestellt" : "2 gestellt";
      var actual = String(sheet.getRange(en.row, en.reifenCol).getValue() || "").trim().toLowerCase();
      if (actual !== expected.toLowerCase()) failed++;
    }
    if (failed > 0) return { success: false, message: updated + " aktualisiert, " + failed + " fehlgeschlagen!" };
    return { success: true, message: "Alle " + updated + " Reifen auf gestellt gesetzt!" };
  } catch (err) {
    return { success: false, message: err.message };
  }
}