# GoExplore Retailer Reporting

Interaktives Streamlit- und Plotly-Dashboard auf Basis von **`GoExplore-2.xlsx`** als Alternative bzw. Ergänzung zum Looker-Studio-Aufbau. Es visualisiert Umsatz, Bruttogewinn, Bruttomarge, Händlerzahlen, regionale Entwicklungen und Zeitreihen inklusive Vorjahresvergleich (YoY), Zielwerten, CSV-Exporten und dynamischer Trendfarben.

## Überblick & Auftrag

Ziel des Projekts war es, ein bestehendes Looker-Studio-Konzept in ein reproduzierbares, lokal startbares Reporting zu überführen – inklusive:

- **Dropdown-Filtern** für Zeiträume, Händlertyp (`Retailer type`) und Regionen (`All`, `EU & USA`, `EU`, `USA` sowie Einzelstaaten),
- **konsequent dunkler Typografie** auf hellem Hintergrund (inkl. hellem Download-Button und ausgeblendetem schwarzem Streamlit-Top-Header),
- **dynamischer Farbgebung** (Grün bei Umsatzanstieg gegenüber dem Vorjahr, Rot bei Rückgang oder Stagnation),
- **technischer Dokumentation** im VS-Code-Jupyter-Notebook (`goexplore_reporting_notebook.ipynb`) sowie einer **Executive Summary** für Recruiter und Geschäftsführung.

## Projektstruktur

```text
.
├── app.py                              # Vollständige Streamlit-Dashboard-Anwendung
├── GoExplore-2.xlsx                    # Datenquelle (daily_sales, retailers, products)
├── goexplore_reporting_notebook.ipynb  # Technische Dokumentation für VS Code
├── goexplore_executive_summary.html    # Executive Summary (druckbar als PDF)
├── README.md                           # Repository-Dokumentation
└── .streamlit/
    └── config.toml                     # Erzwingt das Light-Theme im Browser
```

## Installation & Start (VS Code)

1. Abhängigkeiten installieren:

```bash
pip install streamlit pandas numpy plotly openpyxl
```

2. `.streamlit/config.toml` anlegen (verhindert Dark-Mode-Artefakte bei Header und Tabellen):

```toml
[theme]
base = "light"
primaryColor = "#2C5E8A"
backgroundColor = "#F2F4F8"
secondaryBackgroundColor = "#E6EBF2"
textColor = "#1F2933"
```

3. Dashboard im Terminal starten:

```bash
streamlit run app.py
```

## Datenmodell & Berechnungen

- **Datenquellen:** `daily_sales` (~149.000 Zeilen) wird per `left join` mit `retailers` (`Retailer code`) und `products` (`Product number`) verknüpft; Dimensionen werden vorab dedupliziert, um Mehrfachzählungen zu vermeiden.
- **KPI-Formeln:**
  - **Revenue / Profit:** Summenaggregation im gewählten Zeitraum vs. exakt ein Jahr zurückliegendem Vergleichszeitraum (YoY).
  - **Gross Margin %:** `SUM(Bruttogewinn) / SUM(Umsatz)`.
  - **Avg. Profit per Retailer:** `SUM(Bruttogewinn) / COUNT_DISTINCT(Retailer code)`.
- **Deltas:** Prozentuale Veränderungen werden mit `▲` (grün) und `▼` (rot) formatiert.

## Aufbau der 3 Dashboard-Tabs

1. **KPI Overview**
   - Gauge-Charts für *Revenue*, *Profit* und *Number of Retailers* inkl. Zielwert-Schwelle und Fortschrittsbalken.
   - Zusatzkarten für *Gross Margin %* (inkl. pp-Delta), *Revenue Gap to Target* und *Avg. Revenue per Retailer*.
   - *Top Retailers Worldwide* (mit *Share %*, *Rev % Δ* und CSV-Download) sowie *Fastest Growing Segments*.
2. **Regional Details**
   - Choropleth-Weltkarte (*Average Retailer Profit per Country*).
   - *Country Leaderboard* (Top 10 horizontal) und *Heatmap: Retailer Type × Product Line*.
   - Gestapeltes Säulendiagramm (*Average Profit of Product Lines Across Retailer Types*).
   - *Top 5 Retailer Development vs. Previous Year* (inkl. *Margin %*, Dreiecken und CSV-Export).
3. **Development Over Time**
   - *Retailer Performance Over Time* (aktueller Zeitraum, optionaler *3-Month Rolling Average* und Vorjahr).
   - *Number of Contracted Retailers* mit Y-Achsen-Puffer.
   - *Monthly Revenue YoY % Change* (Grün/Rot pro Monat) und *Monthly Retailer New vs. Churned*.

## Wartung & Anpassung

- **Regionsfilter prüfen:** Landesnamen in `EU_COUNTRIES` und `USA_NAMES` in `app.py` abgleichen, falls abweichende Schreibweisen in der Excel-Datei auftauchen.
- **Farben & Layout:** Zentrale Konstanten (`BG_COLOR`, `NAVY`, `GREEN_UP`, `RED_DOWN`) sowie der `<style>`-Block in `app.py` steuern Theme, Header-Ausblendung und Download-Buttons.