# Messdaten-App – Claude-Kontext

## Kerninfos

- **GitHub:** `https://github.com/sEppofaz/Messwerte-sEpp`
- **Live:** `https://seppofaz.github.io/Messwerte-sEpp/`
- **Arbeitsverzeichnis:** `~/Developer/Messwerte-sEpp/` (Git-Repo, einzige aktuelle Kopie)
- **Deployment:** `git push` → GitHub Pages automatisch (kein Server)
- **Datendatei:** `/Apps/Claude/Messdaten/messdaten.json` in Dropbox (Dropbox OAuth2 PKCE im Browser)
- **Excel-Backup:** `/Apps/Claude/Messdaten/Messdaten sEpp-Claude.xlsx` – nicht mehr aktiv, nur Backup
- **Dropbox App-Key:** `s2ggv6zysmzn7fa` (gleicher wie Rauchmelder- und PKA-Todos-App)

### Deployment-Flow

```bash
cd ~/Developer/Messwerte-sEpp
git add . && git commit -m "Beschreibung" && git push
# GitHub Pages deployed automatisch
```

---

## Tabs & Felder

| Tab | Key | Pflichtfeld | Optionale Felder |
|-----|-----|-------------|-----------------|
| Strom | `strom` | Zählerstand (kWh) | Bemerkung |
| PV | `pv` | Zähler gesamt (kWh) = PV1 + PV2 | PV1 Zähler, Bemerkung |
| Wasser | `wasser` | Wasserstand (m³) | pH, Härte, Druck, Bemerkung |
| Heizung | `heizung` | Volllast-Stunden | Druck, Bemerkung |
| Wallbox | `wallbox` | Zählerstand (kWh) | Bemerkung |
| Maschinen | `maschinen` | Kategorie | Thema, Betriebsstd., Kosten, Bemerkung |

---

## Maschinen-Tab: Thema-Kategorien (seit 2026-08-02)

`thema` soll einer von fünf festen Buckets sein, Freitext-Details gehören ins Feld `bemerkung`:

| Thema | Verwendung |
|-------|-----------|
| Reparatur | Defekt behoben (kaputt, undicht, gebrochen, Ersatzteil wegen Ausfall getauscht) |
| Wartung | Geplante/routinemäßige Pflege (Ölwechsel, Schmieren, Filter, Kundendienst ohne Defektgrund) |
| Prüfung | TÜV, HU, ASU, Kilometerstand/Zählerstand ablesen |
| Sonstiges | Weder Reparatur/Wartung/Prüfung (Tanken, Bestellung, Gespräch mit Werkstatt, Inbetriebnahme) |
| Giessen | Nur bei Kategorie „Giessen Pflanzung" – `thema` ist dort der Ort (z.B. „Feuchtener Holz", „Paindlkofener Holz"), nicht „Giessen" selbst |

Historische Migration (64 von 89 Einträgen, 2026-08-02): altes `thema` (Freitext) 1:1 nach `bemerkung` verschoben, `thema` auf obiges Schema gesetzt. Kein Code-Änderung nötig – reine Datenkorrektur in `messdaten.json`.

---

## Tabellenansicht – Spalten je Tab (v8)

Alle Spalten sind immer sichtbar, die Tabelle scrollt waagrecht (`.tab-scroll`).

| Tab | Spalten (immer sichtbar) |
|-----|--------------------------|
| Strom | Datum, Tage, Zähler neu, Zähler ges., Δ kWh, kWh/Tag, Ø kWh/Tag, Bemerkung |
| PV | Datum, Tage, Zähler, PV1, Δ kWh, Δ PV1, kWh/Tag, Ø kWh/Tag, PV1/2 %, PV1/Tag, PV2/Tag, Bemerkung |
| Wasser | Datum, Tage, m³, Δ m³, m³/Tag, Ø m³/Tag, pH, Härte, Druck, Bemerkung |
| Heizung | Datum, Tage, Std., Δ Std., Std/Tag, Ø Std/Tag, Druck, Bemerkung |
| Wallbox | Datum, Tage, Zähler, Δ kWh, kWh/Tag, Ø kWh/Tag, Bemerkung |
| Maschinen | Datum, Kategorie, Thema, Betriebsstd., Kosten, Bemerkung |

---

## JSON-Schema (`messdaten.json`)

```json
{
  "v": 1,
  "strom":    [{"datum": "YYYY-MM-DD", "zaehler": 12345, "zaehler_ges": 67890, "bemerkung": null}],
  "pv":       [{"datum": "YYYY-MM-DD", "zaehler": 12345, "pv1": 6789, "bemerkung": null, "zaehler_ges": "nur Altbestand"}],
  "wasser":   [{"datum": "YYYY-MM-DD", "zaehler": 123.4, "ph": 7.2, "haerte": 14, "druck": 3.1, "bemerkung": null}],
  "heizung":  [{"datum": "YYYY-MM-DD", "zaehler": 5678, "druck": 2.1, "bemerkung": null}],
  "wallbox":  [{"datum": "YYYY-MM-DD", "zaehler": 1234, "bemerkung": null}],
  "maschinen":[{"datum": "YYYY-MM-DD", "kategorie": "Traktor", "thema": "Service", "zaehler": 1234, "kosten": 250, "bemerkung": null}]
}
```

---

## Wichtige Hinweise

- **Strom `zaehler_ges`:** Kumulierter Gesamtzähler (`prev_ges + (new_zaehler - prev_zaehler)`). Wird beim **Laden** sofort korrekt berechnet (`recalcStromGes` in `loadData()`). Beim Speichern: gezielter Recalc ab Einfügepunkt (nicht global). Beim ersten Eintrag: `zaehler_ges = zaehler` als Startwert.
- **Rückwirkende Einträge:** Datum-Feld ohne `max`-Beschränkung → beliebiges Datum wählbar. Array wird nach Datum sortiert, `zaehler_ges` automatisch neu berechnet.
- **Einträge bearbeiten:** Zeile antippen → Formular befüllt, Zeile markiert; Löschen | Abbrechen | Speichern. Ungespeicherte Eingaben werden vor Reiterwechsel und vor dem Öffnen einer anderen Zeile abgefragt.
- **Bemerkungsfeld:** Auto-grow `<textarea>` in allen Tabs – passt sich der Textmenge an.
- **Version (seit 20.0, 2026-11-30):** aktuell **20.1**. Bei jedem Deploy an **drei** Stellen gleich hochzählen: `APP_VERSION`/`APP_DATUM` (app.js), `app.js?v=` (index.html), `VERSION` (sw.js). Die App erkennt neue Fassungen am `?v=` in index.html – ohne Hochzählen merkt sie nichts. Service Worker: Netz zuerst (5 s), sonst Speicher; löscht nur `messdaten-*` (unter seppofaz.github.io liegen andere Apps).
- **Dark-/Hell-Modus-Umschalter:** im Fenster „Einstellungen“ (`renderSettings()`), Schlüssel `messwerte_theme`.
- **Kopf:** Aktualisieren, Einstellungen, Info (36 px). Einstellungen und Info sind Fenster mit History-Eintrag (`oeffneOverlay`/`schliesseOverlay`) – Zurück schließt das Fenster. „Dropbox trennen“ und Version stehen unter Info. Kein „App schließen“: eine Web-App kann sich auf iOS nicht selbst beenden (Josef 2026-11-30: weglassen).
- **Tab-Leiste am unteren Bildschirmrand (v17, PWA-Standard ab 2026-08-14):** `.tab-bar` in `renderApp()` (app.js) steht jetzt als letztes Kind von `#app` (nach `.scroll`), nicht mehr vor `.scroll`. Da `#app` bereits `display:flex;flex-direction:column;height:100%` ist, reicht die DOM-Reihenfolge – **kein** `position:fixed` nötig (anders als bei den anderen Apps mit normalem Dokumentfluss). `.tab-bar` hat jetzt `border-top` statt Padding-Lücke oben, `.app-header` hatte bereits einen `border-bottom` – die visuelle Trennung zum Content bleibt dadurch an beiden Enden erhalten.
- **Arbeitskopie in Dropbox veraltet:** `~/Dropbox/Apps/Claude/Messdaten/Messdaten-App/pwa/` ist eingefroren auf v5 – ignorieren, nur noch Git-Repo verwenden.
- **Ø-Berechnung (`calcAvg`):** Verwendet `findEffectiveStart()` – sucht letzten Zählertausch-Punkt (null→Wert-Übergang oder Rücksprung). Damit wird Ø ab dem aktuellen Zähler berechnet, nicht ab historischen Null-Einträgen.
- **`recalcStromGes` (v11-Fix):** Überspringt Einträge wo `zaehler == null` oder `prev.zaehler == null` – historische `zaehler_ges`-Werte (alter Zähler) bleiben erhalten. Nur echte Delta-Berechnung zwischen zwei Non-Null-Einträgen.
- **Excel-Formelfehler (2025-07-02 bis 2026-03-13):** Excel-Spalte „Strom Zähler # 15855" hatte Formel `=C_prev + B_current` (kumulativ aufaddiert) statt korrekt `=C_replacement + B_current`. JSON wurde korrigiert: `zaehler_ges = 92348.9 + neuer_zaehler`.
- **Strom-Datenmigration:** Eintrag 2014-11-23 (ges=18169) nachträglich aus Excel hinzugefügt. Duplikat 2026-05-21 entfernt.
- **SheetJS entfernt:** Seit v6 nicht mehr eingebunden (Migration abgeschlossen, kein Excel-Schreiben mehr).
- **Neue Redirect-URI ergänzen:** Falls weitere PWA mit gleichem App-Key → im Dropbox Developer Portal unter der App mit Key `s2ggv6zysmzn7fa` eintragen.
- **PV (ADR-002, 2026-11-30):** `zaehler` = PV1 + PV2, `pv1` eigener Zähler, nie addieren. `pvDelta()` rechnet aus Zählerständen; `zaehler_ges` nur vor dem Tausch 2024-05-13 (danach falsch hochgezählt, wird nicht gelesen und nicht geschrieben). `backfillPvGes()` gibt es nicht mehr.
- **Speichern mit Dateistand (seit 20.0):** `aendereDaten()` ändert eine Kopie und lädt mit `mode: update <rev>` hoch; `_data` wechselt erst nach Erfolg. 409 → `Konflikt` → `konfliktLoesen()` lädt neu, Eingabe bleibt, bearbeiteter Eintrag wird am Inhalt wiedergefunden. Nie wieder `overwrite`.
- **Felder:** `TABS[].zeilen` = Felder nebeneinander (Flex, bricht um), 36 px, Schrift 16 px. Datumsfeld: `display:flex` nur für Safari (`@supports (font:-apple-system-body)`), in Chrome schiebt es das Kalendersymbol aus dem Feld.
- **Texte immer über `esc()`**, Zahlen über `zahl()` (Komma = Dezimal, mit Komma sind Punkte Tausender; „125.802“ ohne Komma ist 125,802).
