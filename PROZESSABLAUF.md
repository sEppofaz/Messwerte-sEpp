# Prozessablauf – Messdaten-App

## Hauptflüsse

**1. Messwert eintragen**
App öffnen → `messdaten.json` aus Dropbox laden (mit Dateistand `rev`) → Reiter wählen → Werte eingeben → Plausibilität prüfen → Änderung an einer Kopie → nur speichern, wenn die Datei noch diesen Stand hat.

**2. Konflikt (zweites Gerät hat gespeichert)**
Dropbox lehnt ab (409) → neuer Stand wird geladen, Eingabe bleibt → noch einmal speichern.

**3. Rückwirkender Eintrag**
Älteres Datum → nach Datum einsortieren, Vorgänger nach Datum → Strom: Gesamtzähler der folgenden Einträge neu berechnen.

**4. Aktualisieren**
Beim Öffnen und Zurückkehren: neue Version (`app.js?v=`) → neu laden, sonst neue Daten holen. Nie während einer Eingabe. Von Hand: Knopf oder Herunterziehen.

## Berechnung

- **Δ:** Zählerstand − vorheriger Zählerstand, Strom über `zaehler_ges`
- **PV:** Zähler = PV1 + PV2, PV2 = Δ gesamt − Δ PV1 (ADR-002)
- **Ø:** Verbrauch bzw. Ertrag seit dem letzten Zählertausch ÷ Tage

## Beteiligte Dateien

| Datei | Zugriff |
|-------|---------|
| `messdaten.json` (Dropbox) | Lesen + Schreiben (alle Messwerte, Grenzwerte) |

## Externe Dienste

| Dienst | Zweck |
|--------|-------|
| Dropbox API | Datenhaltung (OAuth PKCE) |
