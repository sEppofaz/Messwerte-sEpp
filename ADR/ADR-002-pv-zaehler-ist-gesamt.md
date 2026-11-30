# ADR-002: PV-Ertrag direkt aus den Zählerständen, `zaehler_ges` nur vor dem Tausch

**Datum:** 2026-11-30
**Status:** aktiv (ersetzt ADR-001)
**Projekt:** Messwerte-sEpp

## Problem
Seit dem Eintrag vom 2026-05-21 zeigte der PV-Reiter zu hohe Erträge (30.11.26: 2341 statt 1584 kWh, 32/68 statt 48/52 %), Ø kWh/Tag
742,7 statt 135,1. ADR-001 nahm an, `zaehler` sei nur PV2, und addierte PV1 dazu. Außerdem sind die gespeicherten `zaehler_ges` ab
2024-06-30 falsch hochgezählt (je Eintrag der ganze Zählerstand statt des Deltas).

## Entscheidung
- `zaehler` = PV1 + PV2 (Josef 2026-11-30). `pv1` ist ein eigener Zähler und wird nie addiert.
- `pvDelta()`: zwei Zählerstände → Differenz; fehlt einer (vor dem Tausch 2024-05-13) → Differenz der `zaehler_ges`; Rücksprung → unbekannt („–“).
- Ø ab dem letzten Zählertausch aus den Zählerständen.
- Gespeicherte `zaehler_ges` bleiben unverändert, neue PV-Einträge bekommen keines, Bearbeiten erhält das vorhandene.

## Begründung
2014–2024 lag PV1 fast immer bei 44–45 % des Gesamtertrags (2019: 46,9 %). Seit dem Tausch passt nur „zaehler = gesamt“ (43 %, als PV2 wären es 30 %),
ebenso der Ertrag (135 kWh/Tag wie früher). Formularbeschriftung, Plausibilitätsprüfung und PV2/Tag rechneten schon so.

## Verworfen

| Alternative | Warum verworfen |
|---|---|
| `zaehler_ges` in der Datei berichtigen | Eingriff in gespeicherte Daten ohne Nutzen, das Feld wird nach dem Tausch nicht mehr gelesen |
| Weiter `zaehler_ges` fortschreiben | abgeleiteter Wert in der Datei, genau daran lag der Fehler |

## Gilt unter
Der Zähler misst PV1 + PV2 zusammen. Bei einer neuen Anlage oder anderem Zählerkonzept neu prüfen.

## Konsequenzen
- Nächster Zählertausch: Δ der Zeile ist „–“, Ø beginnt neu. Der Ertrag bis zum Ausbau geht nur verloren, wenn der alte Zähler
  nicht vorher noch einmal abgelesen wird – am Tauschtag zuerst den alten Endstand eintragen.
- Wurde PV1 nicht abgelesen (alter Wert übernommen, z. B. 2026-01), stimmt die Aufteilung PV1/PV2 bis zur nächsten Ablesung nicht.
- Eine noch offene Fassung bis v19 rechnet alt und speichert ohne Schutz vor Überschreiben – auf allen Geräten aktualisieren.
