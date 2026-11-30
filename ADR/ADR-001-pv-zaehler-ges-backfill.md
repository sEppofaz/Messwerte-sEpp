# ADR-001: PV zaehler_ges nur auffüllen, nie global neu berechnen

**Datum:** 2026-08-02
**Status:** ersetzt durch ADR-002 (2026-11-30: die Annahme „zaehler = nur PV2“ war falsch)
**Projekt:** Messwerte-sEpp

## Problem
Der PV-Eintrag vom 30.05.26 zeigte ein absurdes Delta (~-1,3 Mio. kWh), weil ihm das Feld `zaehler_ges` fehlte. Bei Strom gibt es dafür bereits `recalcStromGes()`, die das Feld für das komplette Array ab einem Index neu berechnet. Naheliegend war, dieselbe Funktion 1:1 für PV mitzunutzen.

Beim Testen stellte sich heraus: `zaehler_ges` bei PV ist keine reine Fortschreibung eines einzelnen Zählers über Zählertausche hinweg (wie bei Strom), sondern die **kombinierte Gesamtproduktion PV1+PV2**. Zusätzlich folgt die historische Datenreihe (vor ca. 2024-05, migriert aus einer Excel-Datei am 2026-05-21) mehreren unterschiedlichen, teils inkonsistenten alten Rechenregeln – ein Abschnitt der Historie hat z.B. `zaehler_ges`-Deltas, die schlicht dem rohen `zaehler`-Wert entsprechen (Bug einer früheren Zählweise), nicht einer sauberen Fortschreibung.

## Entscheidung
Neue Funktion `backfillPvGes()`: trägt `zaehler_ges` **nur für Einträge nach, bei denen das Feld komplett fehlt** (Delta relativ zum letzten Eintrag MIT vorhandenem Wert, berechnet aus `zaehler`-Delta + `pv1`-Delta kombiniert). Bestehende Werte werden **nie** überschrieben, unabhängig davon, ob sie nach der aktuellen Formel „korrekt" wären.

## Begründung
Ein globaler Recalc (wie `recalcStromGes`) hätte beim ersten Testlauf gegen die echten Daten sofort sichtbar gemacht, dass er die komplette 18-jährige Historie verändert hätte (verifiziert: Werte wie am 2026-03-13 wichen um mehrere Hunderttausend kWh vom Original ab). Diese historischen Werte stammen aus einer bewussten, manuellen Excel-Migration (siehe Logbuch 2026-05-21) und sind nicht algorithmisch aus den übrigen Feldern rekonstruierbar – sie zu überschreiben hätte echten Datenverlust bedeutet, nicht nur eine kosmetische Korrektur.

## Verworfen

| Alternative | Warum verworfen |
|---|---|
| `recalcStromGes()` 1:1 auch für PV verwenden (globaler Recalc ab Index 0) | Hätte die komplette historische Datenreihe überschrieben – Historie folgt mehreren alten, inkonsistenten Rechenregeln, die sich nicht aus `zaehler`+`pv1` allein reproduzieren lassen. Bei einem Testlauf gegen echte Daten vor dem Schreiben in die Live-Datei bemerkt und verworfen. |
| Historische Werte ebenfalls auf die neue zd+pd-Formel vereinheitlichen | Hätte reale Migrationsarbeit (Excel → JSON, 2026-05-21) zunichte gemacht; die alten Werte sind die korrekten, nur nach einer anderen Regel entstanden. |

## Gilt unter
Setzt voraus, dass die historischen `zaehler_ges`-Werte korrekt sind (aus der Excel-Migration) und nur *neue* Einträge das Feld vermissen lassen. Falls künftig erneut ein PV-Zählertausch stattfindet (echter Hardware-Wechsel, nicht nur eine fehlende Ablesung), muss dieser wie bei Strom explizit markiert werden (z.B. `zaehler: null`-Eintrag) – `backfillPvGes()` behandelt einen echten Tausch bislang nicht anders als eine normale Fortschreibung.

## Konsequenzen
- Neue PV-Einträge bekommen `zaehler_ges` ab sofort zuverlässig gesetzt (`onSubmit()` in `app.js`).
- Historische Daten bleiben unverändert korrekt, auch wenn sie nach der aktuellen Formel „falsch" aussehen würden.
- Ein Nachteil: Sollte in der Historie doch einmal eine fehlende `zaehler_ges`-Lücke auftreten, die NICHT direkt an einen bereits befüllten Eintrag anschließt (z.B. zwei aufeinanderfolgende fehlende Einträge), würde die Backfill-Kette trotzdem funktionieren (sucht rückwärts bis zum letzten befüllten Eintrag) – aber je weiter die Lücke reicht, desto mehr hängt die Korrektheit von der Annahme ab, dass in der Lücke kein unmarkierter Zählertausch stattfand.
