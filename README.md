# Irish Climate Data | Met Éireann Historical Data Downloader
![Version](https://img.shields.io/badge/Version-1.7.2-blue)
![Stations](https://img.shields.io/badge/Weather_Stations-2%2C088-green)
![Data Source](https://img.shields.io/badge/Data_Source-Met_Éireann-darkgreen)
![R Script](https://img.shields.io/badge/R_Script-v5.0.1-276DC3)
![Python Script](https://img.shields.io/badge/Python_Script-v5.0.1-3776AB)
![Platform](https://img.shields.io/badge/Platform-Google_Apps_Script-orange)
[![Data Licence](https://img.shields.io/badge/Data_Licence-CC_BY_4.0-green)](https://clidata.met.ie/cli/climate_data/showdata.php?action=data&file=Data_Licence.pdf)

## Overview

**Irish Climate Data** is an independent, research-oriented web application designed to simplify the extraction, processing and assessment of historical meteorological observations from Met Éireann.

The application provides access to a directory of **2,088 open and closed weather stations** across Ireland through an interactive geographical interface. Users can select observation frequencies, weather variables and study periods, with automated data cleaning, completeness assessment and metadata generation.

The platform produces structured **Excel and CSV datasets** suitable for further statistical analysis, supporting researchers, students, agricultural professionals and environmental practitioners without requiring programming experience.

Weather observations are retrieved directly from Met Éireann for each request, ensuring users receive the latest available source records.

**[Open the Irish Climate Data web app](https://script.google.com/macros/s/AKfycbxye6dlcXVZhl37atks810iTVlX_9EfJ668yomMDsrFMpiO-5tIWLo06q8qhRnvmUyD/exec)** · [Browse the station directory](Met%20Stations.csv) · [Download the CSV](https://raw.githubusercontent.com/bsocialsites/Met_data_download/main/Met%20Stations.csv)

## Application Preview

![Irish Climate Data Web Application](Station_Map_Layout.png)

## Key Features

- **Interactive station map** for geographical station selection.
- **2,088 weather stations**, including operational and closed stations.
- **Hourly, daily and monthly** meteorological observations.
- **Custom variable selection** based on research requirements.
- **Automated data cleaning** and standardisation.
- **Data completeness assessment** for individual weather variables.
- **Automatic detection** of missing observations, duplicate timestamps and data gaps.
- **Agricultural seasonal presets**, including growing and winter housing periods.
- **Automatic dataset splitting** for large exports.
- **Structured Excel and CSV exports** with comprehensive documentation.
- **Direct download and email delivery.**
- **Research reproducibility** through automatically generated metadata.
- **Fresh weather observations** retrieved directly from Met Éireann.
- **No programming experience required** to use the web application.

## Download weather data

1. Choose **Open**, **Closed** or **All** under **Station status**. Filter by county, search by name or number, or select a marker on the map.
2. Check the station number, coordinates and operating years in **Request summary**. Nearby sites can share a name.
3. Choose a frequency, select the weather variables and enter your dates. Leave **All available** selected to include every measurement in the source file.
4. Choose **Excel** or **CSV**, then select **Direct download** or **Email delivery**. Direct downloads require no email address. Keep the tab open until the file is ready.

**Try it with Johnstown Castle 2.** Search for station `1775` in County Wexford. Choose hourly data from 15 November 2024 to 5 April 2025 and select rainfall and air temperature. The period contains 3,408 expected UTC hours. Compare this with the **Data Quality** report to check for gaps or duplicates.

For a historical example, select **Closed** and search for `326`, Aasleagh Hse. in County Mayo. Try daily rainfall for January 1941.

## Station directory

The [23 December 2026 snapshot](https://github.com/bsocialsites/Met_data_download/blob/3ea60e75543732645b02ddf0ce213a17c9b4e2a1/Met%20Stations.csv) contains **2,088 unique station numbers**. Each frequency column counts stations with a listed file. A station can appear in several columns.

| Status | Stations | Minutely | Hourly | Daily | Monthly |
|---|---:|---:|---:|---:|---:|
| Open | 597 | 20 | 25 | 597 | 531 |
| Closed | 1,491 | 0 | 6 | 1,477 | 1,409 |
| **Total** | **2,088** | **20** | **31** | **2,074** | **1,940** |

Minutely availability is included for reference. The web app and Version 5 scripts support hourly, daily and monthly downloads.

<details>
<summary><strong>Station CSV column guide</strong></summary>

| Column | Meaning |
|---|---|
| `Station Number` | Met Éireann identifier. Use this field to match records across datasets. |
| `Station Name`, `County` | Station label and county. Check the notes for inferred or unlisted values. |
| `Minutely`, `Hourly`, `Daily`, `Monthly` | `Yes` indicates a listed source file at that frequency. |
| `Status` | Open or Closed, as recorded by Met Éireann. |
| `Latitude`, `Longitude` | Decimal degrees. West longitudes are negative. |
| `Elevation (m)` | Station elevation in metres. |
| `Opening Year`, `Closing Year` | Reported operating years. Blank entries mean that no year was supplied. |
| `In Historical Data Selector` | Whether the station appeared in the Met Éireann selector at the time of the audit. |
| `Metadata Notes` | Additional information about names, counties, coordinates or conflicting dates. |

</details>

**Check coverage before analysis.** In this snapshot, 114 stations marked open also have a closing year. The app warns about conflicting dates and lets you continue. A listed file does not guarantee every variable or every date is available. Check the first and last observations and completeness for your chosen variable.

## What the download contains

Excel workbooks contain four worksheets in the order below. CSV exports contain the equivalent four files. Direct CSV downloads arrive as a ZIP. The web app splits large exports into parts of up to 50,000 observations each and packages multiple parts together.

| Worksheet or file | Contents |
|---|---|
| **Variables** | Field names, descriptions and units for the exported columns |
| **Weather Data** | Time fields and selected observations, with missing measurements left blank |
| **Data Quality** | Coverage, missing periods, duplicates, irregular timestamps and invalid measurements |
| **Metadata** | Station details, requested and returned dates, source URL, download time and software version |

The app retrieves observations directly from Met Éireann for each accepted request. It caches the station directory for up to six hours. If GitHub is unavailable, the app displays a notice and uses its bundled station directory. It does not substitute stored weather observations.

### Interpreting dates and missing values

- **Hourly and daily** requests include both boundary dates. `Days` ranks the distinct dates present in the result. A missing calendar day does not advance this counter.
- **Monthly** requests include every calendar month overlapping the requested period. A request from 15 November to 5 April includes six whole months. The first day labels each month.
- **Completeness** counts each expected time slot once per variable, even when duplicate rows are present. A recorded zero counts as a value. An off-hour observation does not fill a missing whole hour.
- **Observation conventions** can vary by station. Check the original file for rainfall reporting periods, weather codes, indicator flags and special numeric values before calculating summaries.

## Find stations in R or Python

These examples read the public CSV directly. Both find open stations in County Wexford with hourly files.

### R

```r
url <- "https://raw.githubusercontent.com/bsocialsites/Met_data_download/main/Met%20Stations.csv"
stations <- read.csv(url, check.names = FALSE, colClasses = "character")

subset(
  stations,
  County == "Wexford" & Status == "Open" & Hourly == "Yes",
  select = c("Station Number", "Station Name", "Opening Year")
)
```

### Python

```python
import pandas as pd

url = "https://raw.githubusercontent.com/bsocialsites/Met_data_download/main/Met%20Stations.csv"
stations = pd.read_csv(url, dtype={"Station Number": str})
matches = stations.query("County == 'Wexford' and Status == 'Open' and Hourly == 'Yes'")
print(matches[["Station Number", "Station Name", "Opening Year"]])
```

## Download observations with the Version 5.0.1 scripts

The Version 5.0.1 scripts are available directly from this repository.

| Language | Script | Version |
|---|---|---|
| R | [Download R Script](download_met_data_v5.R) | 5.0.1 |
| Python | [Download Python Script](download_met_data.py) | 5.0.1 |

Download the appropriate script and save it in your working directory
before running the examples below.

Both implementations retrieve weather observations directly from
Met Éireann and include a backup directory of 2,088 weather stations.

### R and RStudio

Use R 4.1 or later. Install `httr2` for downloads and `writexl` for Excel export.

```r
# Install once
install.packages(c("httr2", "writexl"))
source("download_met_data_v5.R", encoding = "UTF-8")

weather <- download_met_data(
  station = 1775,
  timeline = "hourly",
  start_date = "2024-11-15",
  end_date = "2025-04-05",
  variables = c("rain", "temp"),
  export_excel = "Johnstown_R.xlsx"
)

head(weather)
attr(weather, "variables")
attr(weather, "data_quality")
attr(weather, "metadata")
```

### Python and Spyder

Use Python 3.10 or later. Install the dependencies in the environment used by your Python interpreter.

```bash
python -m pip install "pandas>=2.2" "numpy>=1.26" "openpyxl>=3.1"
```

Save your analysis under a different filename from `download_met_data.py`. In Spyder, double-click `weather` in Variable Explorer after running the example.

```python
from download_met_data import download_met_data

weather = download_met_data(
    station=1775,
    timeline="hourly",
    start_date="2024-11-15",
    end_date="2025-04-05",
    variables=["rain", "temp"],
    export_excel="Johnstown_Python.xlsx",
)

print(weather.head())
print(weather.attrs["variables"])
print(weather.attrs["data_quality"])
print(weather.attrs["metadata"])
```

### Function arguments

| Argument | R default | Python default | Purpose |
|---|---|---|---|
| `timeline` | `"hourly"` | `"hourly"` | Select hourly, daily or monthly observations. |
| `start_date` | `NULL` | `None` | First date, in YYYY-MM-DD format. Omit to start at the beginning of the record. |
| `end_date` | `NULL` | `None` | Last date. Omit to include the rest of the record. |
| `station` | `"1775"` | `"1775"` | Supply a station number as digits or an integer. |
| `timeout_sec` | `60` | `60` | Network timeout in seconds per attempt. |
| `max_retries` | `3` | `3` | Maximum total attempts for retryable failures. |
| `refresh_cache` | `FALSE` | `False` | Refresh the station directory. Each call retrieves fresh observations. |
| `verbose` | `TRUE` | `True` | Display progress and the completion summary. |
| `variables` | `NULL` | `None` | Select measurement codes or leave unset for all available measurements. |
| `quality_check` | `TRUE` | `True` | Calculate the data quality report. |
| `export_excel` | `NULL` | `None` | Write a new Excel workbook in an existing folder. |

## Weather variable reference

The fields below are common examples. Consult the **Variables** sheet for the exact columns in your download. Wind speeds are in knots (kt). Present and past weather codes are categories.

<details>
<summary><strong>Hourly weather variables</strong></summary>

| Variable | Description | Unit |
|---|---|---|
| `date` | Date and time | UTC |
| `rain` | Precipitation amount | mm |
| `temp` | Air temperature | °C |
| `wetb` | Wet bulb temperature | °C |
| `dewpt` | Dew point temperature | °C |
| `vappr` | Vapour pressure | hPa |
| `rhum` | Relative humidity | % |
| `msl` | Mean sea level pressure | hPa |
| `wdsp` | Mean wind speed | kt |
| `wddir` | Predominant wind direction | degrees |
| `ww` | Present weather | SYNOP code |
| `w` | Past weather | SYNOP code |
| `sun` | Sunshine duration | hours |
| `vis` | Horizontal visibility | m |
| `clht` | Cloud ceiling height | hundreds of feet |
| `clamt` | Cloud amount | oktas |

</details>

<details>
<summary><strong>Daily weather variables</strong></summary>

| Variable | Description | Unit |
|---|---|---|
| `date` | Observation date | UTC |
| `rain` | Precipitation amount | mm |
| `maxtp` | Maximum air temperature | °C |
| `mintp` | Minimum air temperature | °C |
| `gmin` | Grass minimum temperature | °C |
| `soil` | Mean 10 cm soil temperature | °C |
| `cbl` | Mean CBL pressure | hPa |
| `wdsp` | Mean wind speed | kt |
| `hm` | Highest 10-minute mean wind speed | kt |
| `ddhm` | Wind direction at maximum 10-minute mean | degrees |
| `hg` | Highest gust | kt |
| `pe` | Potential evapotranspiration | mm |
| `evap` | Evaporation | mm |
| `smd_wd` | Soil moisture deficit, well-drained soil | mm |
| `smd_md` | Soil moisture deficit, moderately drained soil | mm |
| `smd_pd` | Soil moisture deficit, poorly drained soil | mm |
| `glorad` | Global radiation | J cm⁻² |
| `sun` | Sunshine duration | hours |

</details>

<details>
<summary><strong>Monthly weather variables</strong></summary>

| Variable | Description | Unit |
|---|---|---|
| `year` | Year | calendar year |
| `month` | Month | 1 to 12 |
| `rain` | Precipitation amount | mm |
| `meant` | Mean air temperature | °C |
| `maxtp` | Maximum air temperature | °C |
| `mintp` | Minimum air temperature | °C |
| `mnmax` | Mean maximum temperature | °C |
| `mnmin` | Mean minimum temperature | °C |
| `gmin` | Grass minimum temperature | °C |
| `wdsp` | Mean wind speed | kt |
| `mxgt` or `maxgt` | Highest gust | kt |
| `sun` | Sunshine duration | hours |

</details>

## Troubleshooting

| Problem | What to check |
|---|---|
| Station missing from search | Select **All**, clear the county and search by station number. |
| Frequency or measurement unavailable | Check the station’s frequency flags and try **All available** to inspect the actual file. |
| No matching observations | Check operating years and try a wider period. Coverage varies by frequency. |
| Large export fails | Select fewer variables, shorten the period or try CSV. Splitting cannot reduce the size of the original file retrieved from Met Éireann. |
| R or Python cannot find the script | Confirm the filename and working folder with `getwd()` in R or `Path.cwd()` from Python’s `pathlib` module. |

## Data Source and Licence

Weather observations and station metadata are obtained from
[Met Éireann Historical Data](https://www.met.ie/climate/available-data/historical-data).

### Data Attribution

- **Copyright:** Copyright Met Éireann
- **Source:** [Met Éireann](https://www.met.ie)
- **Licence:** [Creative Commons Attribution 4.0 International (CC BY 4.0)](https://creativecommons.org/licenses/by/4.0/)
- **Official licence document:** [Met Éireann Data Licence (PDF)](https://clidata.met.ie/cli/climate_data/showdata.php?action=data&file=Data_Licence.pdf)
- **Liability:** Met Éireann assumes no responsibility for inaccuracies,
  omissions, data availability or losses resulting from the use of its data.
- **Modifications:** The original meteorological data and station metadata
  have been processed, filtered, standardised and reformatted by Irish
  Climate Data. Additional derived fields, completeness assessments and
  metadata have been generated to facilitate research and analysis.

### Sharing downloaded data

Each Excel workbook or CSV part carries the source, licence links, liability notice and processing details in **Metadata**. Keep this information with the observations when sharing extracts. Describe any further changes you make. The combined R and Python example workbooks include a **Data Licence** sheet.

The data licence applies to Met Éireann material. Software licensing is separate.

### Research Acknowledgement

Users should acknowledge Met Éireann as the original data provider
in publications, reports and other research outputs.

For reproducibility, users are encouraged to retain the station number,
observation frequency, study period, retrieval date, original source URL
and software version.

### Map Attribution

The interactive station map uses coastline data from
[Natural Earth](https://www.naturalearthdata.com/).

**Developer:** [Dr. Benjamin Macartan](https://ie.linkedin.com/in/benjaminmacartan) · [GitHub](https://github.com/bsocialsites/Met_data_download)

Use **Contact, Feedback & Support** in the [web app](https://script.google.com/macros/s/AKfycbxye6dlcXVZhl37atks810iTVlX_9EfJ668yomMDsrFMpiO-5tIWLo06q8qhRnvmUyD/exec) to report errors or suggest improvements. Include the station number, frequency, dates and request reference where available.

No separate software licence is specified in this repository.

## Disclaimer

Irish Climate Data is an independent research tool developed by
Dr. Benjamin Macartan. It is not affiliated with, endorsed by or
operated by Met Éireann.

All original meteorological observations remain attributable to
Met Éireann.

The automated data quality assessment evaluates data availability,
completeness and structural consistency. It does not replace official
meteorological quality assurance procedures or scientific validation.

Users are responsible for assessing the suitability of downloaded
datasets for their intended applications.
