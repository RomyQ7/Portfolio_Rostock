from pathlib import Path

import pandas as pd

# Excel-Datei, heruntergeladen von https://www.govdata.de/suche/daten/klarschiff-hro-meldungen (18.12.2026)
excel_datei = Path(__file__).with_name("klarschiffhro-meldungen.xlsx")
meldungen = pd.read_excel(excel_datei)

# Für das Portfolio werden die Meldungen vom Typ „Problem“ untersucht.
probleme = meldungen.loc[meldungen["typ"] == "Problem"].copy()

# Fehlende Beschreibungen und Leerzeichen > leerer Text.
probleme["beschreibung"] = probleme["beschreibung"].fillna("").str.strip()

# Zwei Filter, damit Ausschluss nachvollziehbar bleibt.
mit_text = probleme.loc[probleme["beschreibung"] != ""]
erste_auswahl = mit_text.loc[mit_text["beschreibung"] != "."]

print("Meldungen insgesamt:", len(meldungen))
print("Davon Typ Problem:", len(probleme))
print("Ohne Beschreibung:", len(probleme) - len(mit_text))
print("Mit Beschreibung:", len(mit_text))
print("Davon nur ein Punkt:", len(mit_text) - len(erste_auswahl))
print("Nach dem ersten Filter:", len(erste_auswahl))