# Irish Climate Data

Download historical weather observations from Met Éireann as Excel or CSV files. Choose from 2,088 open and closed stations across Ireland. No programming experience is needed.

**[Open the web app](https://script.google.com/macros/s/AKfycbxye6dlcXVZhl37atks810iTVlX_9EfJ668yomMDsrFMpiO-5tIWLo06q8qhRnvmUyD/exec)** · [Browse the station directory](Met%20Stations.csv)

## Get your data

1. Select a station on the map or search by name, number or county. To include former stations, set **Station status** to **All**.
2. Choose a frequency and check the available dates. Select your weather variables and study period.
3. Choose **Excel** or **CSV**, then **Direct download** or **Email delivery**. Direct downloads require no email address. Keep the tab open until the file is ready.

**Try it first.** Search for Johnstown Castle 2 in Wexford (station `1775`). Select hourly rainfall and air temperature for 1–7 January 2025. Check **Data Quality** against the 168 expected hours.

### Choosing dates

The app retrieves fresh observations from Met Éireann for each request. Recent records may take time to appear. Availability varies by station and frequency.

- **1-minute and 10-minute** requests cover up to 31 and 62 calendar days respectively. For longer periods, make consecutive requests.
- **Hourly and daily** requests include both dates. Times are in UTC.
- **Monthly** requests include every whole month that overlaps your dates.

## What you receive

Each Excel workbook has four worksheets. CSV exports contain four equivalent files. Direct CSV downloads arrive as a ZIP. The app splits large exports into numbered parts.

| Worksheet or file | What it contains |
| --- | --- |
| Variables | Column names, descriptions and units |
| Weather Data | Observations and dates. Blanks indicate missing values. |
| Data Quality | Gaps, duplicates and completeness across the full request |
| Metadata | Station details, source links, retrieval date and software version |

**For research**, a recorded zero counts as a value. Even 100% completeness cannot establish measurement accuracy. The export omits source indicator columns. Consult the [original station files](https://www.met.ie/climate/available-data/historical-data) if you need to distinguish estimates from measurements.

Prefer to work in code? Use the standalone [R script](download_met_data_v5.R) or [Python script](download_met_data.py).

## Credit and support

Weather observations © Met Éireann, licensed under [CC BY 4.0](https://creativecommons.org/licenses/by/4.0/). See the [Met Éireann data licence](https://clidata.met.ie/cli/climate_data/showdata.php?action=data&file=Data_Licence.pdf). The app filters and reformats records and adds completeness checks. When sharing data, retain the attribution, licence, disclaimer and processing details in **Metadata** and describe any further changes.

Irish Climate Data is an independent project by [Dr. Benjamin Macartan](https://ie.linkedin.com/in/benjaminmacartan). It is unaffiliated with Met Éireann. Map coastline data come from [Natural Earth](https://www.naturalearthdata.com/).

For help or suggestions, open **Contact & Support** in the [web app](https://script.google.com/macros/s/AKfycbxye6dlcXVZhl37atks810iTVlX_9EfJ668yomMDsrFMpiO-5tIWLo06q8qhRnvmUyD/exec). Include the station number, frequency, dates and request reference if available.
