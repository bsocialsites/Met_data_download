# Irish Climate Data | Met Éireann Historical Data Downloader
![Version](https://img.shields.io/badge/Version-1.8.6-blue)
![Stations](https://img.shields.io/badge/Weather_Stations-2%2C088-green)
![Data Source](https://img.shields.io/badge/Data_Source-Met_Éireann-darkgreen)
![R Script](https://img.shields.io/badge/R_Script-v5.1.0-276DC3)
![Python Script](https://img.shields.io/badge/Python_Script-v5.1.0-3776AB)
![Platform](https://img.shields.io/badge/Platform-Google_Apps_Script-orange)
[![Data Licence](https://img.shields.io/badge/Data_Licence-CC_BY_4.0-green)](https://clidata.met.ie/cli/climate_data/showdata.php?action=data&file=Data_Licence.pdf)

## Overview

**Irish Climate Data** is an independent, research-oriented web application designed to simplify the extraction, processing and assessment of historical meteorological observations from Met Éireann.

The application provides access to a directory of **2,088 open and closed weather stations** across Ireland through an interactive geographical interface. Users can select observation frequencies, weather variables and study periods, with automated data cleaning, completeness assessment and metadata generation.

The platform produces structured **Excel and CSV datasets** suitable for further statistical analysis, supporting researchers, students, agricultural professionals and environmental practitioners without requiring programming experience.

Weather observations are retrieved directly from Met Éireann for each request, ensuring users receive the latest available source records.

**[Open the Irish Climate Data web app](https://script.google.com/macros/s/AKfycbxye6dlcXVZhl37atks810iTVlX_9EfJ668yomMDsrFMpiO-5tIWLo06q8qhRnvmUyD/exec)** · [Browse the station directory](Met%20Stations.csv) · [Download the CSV](https://raw.githubusercontent.com/bsocialsites/Met_data_download/main/Met%20Stations.csv)

## What changed in v1.8.6

Administrator access is available from the top navigation. Verified administrators can open the dashboard independently of delivery, download directly or send files to the verified mailbox. Switching modes and refreshing the dashboard preserve the original ten-minute session deadline. Individual limits and cooldowns still apply to standard users. Shared limits apply to everyone.

## Changes in v1.8.5

The web app now follows the indicator exclusion rules in the R and Python scripts for hourly, daily and monthly files. It excludes columns starting with `ind` and the seven named indicators `igmin`, `imaxdy`, `imindy`, `irrd`, `iffhm`, `iddhm` and `iffhg`. The observation `gmin` remains available when the station supplies it. Unknown measurements still generate a private administrator notice.

The administrator dashboard separates active warnings from recent history. It shows UTC timestamps and supports dismissal. Acknowledging a warning leaves the underlying request history intact.

**Research use.** Completeness measures the presence of numeric observations. For analyses that distinguish estimates from measured values, retain the original Met Éireann files with their indicator columns.

## Finding available observations

Choose a station and frequency. The **Data availability** panel checks the published source records for that selection. Publication dates can vary by station and frequency. The last timestamp can fall partway through a day, and individual variables may have gaps.

The default window covers the **last 30 calendar days ending on the latest record**, limited by the start of coverage. Monthly data defaults to the latest available month. Review the dates before requesting a file.

| Quick dates | Choices |
| --- | --- |
| Latest available observations | Last 7 or 30 available days, latest available calendar month, latest 12 available months, current year to latest available observation |
| Historical periods | Previous calendar year, last 5 or 10 complete years |
| Research periods | Growing season, winter housing period, custom period |

A seven-day period includes the latest date and the six preceding calendar dates. Missing days remain visible in the quality assessment. Monthly records do not support daily windows. Minute requests must fit the limits below. Current-year selection requires published records for the current year.

If a check fails, enter a custom period or retry later. The availability check uses a separate rate limit and never submits a download. The page retains the coverage summary for the current selection. Each request retrieves fresh weather data from Met Éireann.

For a failed request, keep the reference and use Contact & Support if needed. The private request history stores the same sanitised message returned by the server, available date bounds when known, and any allowance adjustment. It excludes recipient addresses, session identifiers and administrator credentials. The normal cooldown still applies after a restored allowance.

## Minute observations

Select Johnstown Castle 2 (1775) and choose **1-minute** or **10-minute**. Both dates are required. The web form uses separate UTC hour and minute selectors. The 10-minute option offers only 00, 10, 20, 30, 40 and 50. Changing frequency resets both times to the full day. Use a completed calendar month. Met Éireann may publish a month after it ends. The application fetches a fresh ZIP for each month touched and reads the requested CSV. An unavailable archive stops the request to avoid returning an incomplete set of months.

| Frequency | Calendar days per request | UTC times | Expected per complete day |
|---|---:|---|---:|
| 1-minute | 31 | 00:00 through 23:59 | 1,440 |
| 10-minute | 62 | 00:00 through 23:50 in 10-minute steps | 144 |

Both limits count calendar dates inclusively. Times set the endpoints of one continuous interval. Longer series can be requested in adjacent date ranges. The ten-minute file contains its own summary variables. Use `maxdry` for maximum dry bulb temperature and `mindry` for minimum. The one-minute file uses `drybulb` for dry bulb temperature.

Each UTC timestamp counts at most once towards completeness. A numeric zero counts. Blank readings and measurements marked rejected (indicator 4) remain missing. Estimates are retained. The export omits the original indicators. For research that distinguishes estimated values from measured ones, retain the original archives. The source bounds in minute reports describe only the months retrieved. Script file sizes and MD5 values for minute data describe each script's normalised CSV and can differ between implementations.

In the web app, minute Excel parts are limited to 250,000 observation cells to reduce memory use. Each part repeats the full-period quality report. The scripts write a single workbook per call.

### Reproduce a 21-minute interval across two months

Run after loading the R script or importing the Python function as shown below.

```r
minute_data <- download_met_data(
  "1min", "2026-10-31", "2026-11-01", station = 1775,
  start_time = "23:50", end_time = "00:10", variables = c("drybulb", "rain")
)
head(minute_data)
```

```python
minute_data = download_met_data(
    "1min", "2026-10-31", "2026-11-01", station=1775,
    start_time="23:50", end_time="00:10", variables=["drybulb", "rain"]
)
print(minute_data.head())
```

For three ten-minute timestamps in the same interval, change `1min` to `10min` and select `maxdry` and `mindry`.

## Application Preview

![Irish Climate Data Web Application](Station_Map_Layout.png)

## Key Features

- **Interactive station map** for geographical station selection.
- **2,088 weather stations**, including operational and closed stations.
- **1-minute, 10-minute, hourly, daily and monthly** meteorological observations.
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

The 20 stations marked Minutely offer the two minute options in the interface. Actual availability depends on the station, archive month and CSV member. A listing does not guarantee complete records.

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

The app retrieves observations directly from Met Éireann for each accepted request. It caches the station directory for up to six hours and coverage dates for up to 30 minutes. If GitHub is unavailable, the app displays a notice and uses its bundled station directory. It does not substitute stored weather observations.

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

## Download observations with the Version 5.1.0 scripts

The Version 5.1.0 scripts are available directly from this repository.

| Language | Script | Version |
|---|---|---|
| R | [Download R Script](download_met_data_v5.R) | 5.1.0 |
| Python | [Download Python Script](download_met_data.py) | 5.1.0 |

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
| `timeline` | `"hourly"` | `"hourly"` | Choose `1min`, `10min`, `hourly`, `daily` or `monthly`. |
| `start_date` | `NULL` | `None` | First date, in YYYY-MM-DD format. Required for minute data. Otherwise omit to start at the beginning of the record. |
| `end_date` | `NULL` | `None` | Last date. Required for minute data. Otherwise omit to include the rest of the record. |
| `station` | `"1775"` | `"1775"` | Supply a station number as digits or an integer. |
| `timeout_sec` | `60` | `60` | Network timeout in seconds per attempt. |
| `max_retries` | `3` | `3` | Maximum total attempts for retryable failures. |
| `refresh_cache` | `FALSE` | `False` | Refresh the station directory. Each call retrieves fresh observations. |
| `verbose` | `TRUE` | `True` | Display progress and the completion summary. |
| `variables` | `NULL` | `None` | Select measurement codes or leave unset for all available measurements. |
| `quality_check` | `TRUE` | `True` | Calculate the data quality report. |
| `start_time` | `NULL` | `None` | Minute data only. UTC HH:MM on the first date, default 00:00. |
| `end_time` | `NULL` | `None` | Minute data only. UTC HH:MM on the final date, default 23:59 or 23:50. |
| `export_excel` | `NULL` | `None` | Write a new Excel workbook in an existing folder. |

## Weather variable reference

The fields below are common examples. Consult the **Variables** sheet for the exact columns in your download. Wind speeds are in knots (kt). Present and past weather codes are categories.

<details>
<summary><strong>1-minute weather variables</strong></summary>

| Variable | Description | Unit |
|---|---|---|
| `speed` | Wind speed | kt |
| `dir` | Wind direction | degrees |
| `maxgust` | Maximum instantaneous wind speed | kt |
| `dirmgust` | Direction at maximum gust | degrees |
| `timemgust` | Time of maximum gust | s |
| `minspeed` | Minimum instantaneous wind speed | kt |
| `speedstdev` | Wind speed standard deviation | kt |
| `drybulb` | Dry bulb temperature | °C |
| `grasstemp` | Grass temperature | °C |
| `t5cm` | Soil temperature at 5 cm | °C |
| `t10cm` | Soil temperature at 10 cm | °C |
| `t20cm` | Soil temperature at 20 cm | °C |
| `t30cm` | Earth temperature at 30 cm | °C |
| `t50cm` | Earth temperature at 50 cm | °C |
| `t100cm` | Earth temperature at 100 cm | °C |
| `relhum` | Relative humidity | % |
| `cbl` | CBL pressure | hPa |
| `soltot` | Solar radiation | J/cm² |
| `rain` | Precipitation amount | mm |

</details>

<details>
<summary><strong>10-minute weather variables</strong></summary>

| Variable | Description | Unit |
|---|---|---|
| `maxdry` | Maximum dry bulb temperature | °C |
| `mindry` | Minimum dry bulb temperature | °C |
| `stdddry` | Standard deviation of dry bulb temperature | °C |
| `maxgrass` | Maximum grass temperature | °C |
| `mingrass` | Minimum grass temperature | °C |
| `stdgrass` | Standard deviation of grass temperature | °C |
| `maxsoil5` | Maximum soil temperature at 5 cm | °C |
| `minsoil5` | Minimum soil temperature at 5 cm | °C |
| `stdsoil5` | Standard deviation of soil temperature at 5 cm | °C |
| `maxsoil10` | Maximum soil temperature at 10 cm | °C |
| `minsoil10` | Minimum soil temperature at 10 cm | °C |
| `stdsoil10` | Standard deviation of soil temperature at 10 cm | °C |
| `maxsoil20` | Maximum soil temperature at 20 cm | °C |
| `minsoil20` | Minimum soil temperature at 20 cm | °C |
| `stdsoil20` | Standard deviation of soil temperature at 20 cm | °C |
| `maxearth30` | Maximum earth temperature at 30 cm | °C |
| `minearth30` | Minimum earth temperature at 30 cm | °C |
| `stdearth30` | Standard deviation of earth temperature at 30 cm | °C |
| `maxearth50` | Maximum earth temperature at 50 cm | °C |
| `minearth50` | Minimum earth temperature at 50 cm | °C |
| `stdearth50` | Standard deviation of earth temperature at 50 cm | °C |
| `maxearth100` | Maximum earth temperature at 100 cm | °C |
| `minearth100` | Minimum earth temperature at 100 cm | °C |
| `stdearth100` | Standard deviation of earth temperature at 100 cm | °C |
| `maxhum` | Maximum relative humidity | % |
| `minhum` | Minimum relative humidity | % |
| `stdhum` | Standard deviation of relative humidity | % |
| `maxbaro` | Maximum CBL pressure | hPa |
| `minbaro` | Minimum CBL pressure | hPa |
| `stdbaro` | Standard deviation of CBL pressure | hPa |

</details>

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
