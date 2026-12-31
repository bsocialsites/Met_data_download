# Irish Climate Data | Met Éireann Historical Data Downloader
![Version](https://img.shields.io/badge/Version-1.9.4-blue)
[![Software v1.8.6 DOI](https://zenodo.org/badge/DOI/10.5281/zenodo.25595877.svg)](https://doi.org/10.5281/zenodo.25595877)
[![Dataset DOI](https://zenodo.org/badge/DOI/10.5281/zenodo.25827679.svg)](https://doi.org/10.5281/zenodo.25827679)
![Stations](https://img.shields.io/badge/Weather_Stations-2%2C088-green)
![Data Source](https://img.shields.io/badge/Data_Source-Met_Éireann-darkgreen)
![R Script](https://img.shields.io/badge/R_Script-v5.2.0-276DC3)
![Python Script](https://img.shields.io/badge/Python_Script-v5.2.0-3776AB)
![Platform](https://img.shields.io/badge/Platform-Google_Apps_Script-orange)
[![Data Licence](https://img.shields.io/badge/Data_Licence-CC_BY_4.0-green)](https://clidata.met.ie/cli/climate_data/showdata.php?action=data&file=Data_Licence.pdf)

## Overview

**Irish Climate Data** is an independent, research-oriented web application designed to simplify the extraction, processing and assessment of historical meteorological observations from Met Éireann.

The application provides access to a directory of **2,088 open and closed weather stations** across Ireland through an interactive geographical interface. Users can select observation frequencies, weather variables and study periods, with automated data cleaning, completeness assessment and metadata generation.

The platform produces structured **Excel and CSV datasets** suitable for further statistical analysis, supporting researchers, students, agricultural professionals and environmental practitioners without requiring programming experience.

Weather observations are retrieved directly from Met Éireann for each request, ensuring users receive the latest available source records.

**[Open the Irish Climate Data web app](https://script.google.com/macros/s/AKfycbxye6dlcXVZhl37atks810iTVlX_9EfJ668yomMDsrFMpiO-5tIWLo06q8qhRnvmUyD/exec)** · [Browse the station directory](Met%20Stations.csv) · [Download the CSV](https://raw.githubusercontent.com/bsocialsites/Met_data_download/main/Met%20Stations.csv)

## Finding available observations

Choose a station and frequency. The **Data availability** panel checks the published source records for that selection. Publication dates can vary by station and frequency. The last timestamp can fall partway through a day, and individual variables may have gaps.

The default window covers the **last 30 calendar days ending on the latest record**, limited by the start of coverage. Monthly data defaults to the latest available month. Review the dates before requesting a file.

| Quick dates | Choices |
| --- | --- |
| Latest available observations | Last 7 or 30 available days, latest available calendar month, latest 12 available months, current year to latest available observation |
| Historical periods | Previous calendar year, last 5 or 10 complete years |
| Research periods | Growing season, winter housing period, custom period |

A seven-day period includes the latest date and the six preceding calendar dates. Missing days remain visible in the quality assessment. Monthly records do not support daily windows. One-minute requests are limited to 31 calendar days, while ten-minute requests are limited to 62 calendar days. Current-year selection requires published records for the current year.

If a check fails, enter a custom period or retry later. The availability check uses a separate rate limit and never submits a download. The page retains the coverage summary for the current selection. Each request retrieves fresh weather data from Met Éireann.

If your request fails, retain the request reference and use Contact & Support to report the issue.

## Application Preview

![Irish Climate Data Web Application](Station_Map_Layout.png)

## Key Features

- **Interactive station map** for geographical station selection.
- **2,088 weather stations**, including operational and closed stations.
- **1-minute, 10-minute, hourly, daily and monthly** meteorological observations.
- **Station-specific variable selection** before your first download. The live file confirms the fields available.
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

**Example:** Select Johnstown Castle 2 (Station `1775`), choose hourly observations, specify your preferred date range and download rainfall and air temperature data.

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

Weather observations are retrieved directly from Met Éireann for every request. Station information and data availability dates are temporarily cached to improve application performance.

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

The Version 5.2.0 scripts are available directly from this repository.

| Language | Script | Version |
|---|---|---|
| R | [Download R Script](download_met_data_v5.R) | 5.2.0 |
| Python | [Download Python Script](download_met_data.py) | 5.2.0 |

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

### Python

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

## Checking units and availability

The web app compares each requested file with the station reference. If a recognised live unit conflicts with the expected unit, the app withholds that measurement and explains the omission. If no selected measurements can be supplied, the request stops. Check **Variables** and **Metadata** for unverified units, source changes and unavailable selections. Verify uncertain units against the original source before conversion or analysis.

## Weather variable reference

The [coverage table](Met_Station_Coverage.csv) reports the first and last readable dates for each station and frequency. Select **Find stations by study period** to match any overlap or both endpoints. These ranges can include gaps. The November 2026 minute sample cannot establish historical availability. Use **All listed files** and **Refresh availability** to check for updates to files that were empty at the audit.

The [station field list](Met_Station_Variables.csv) covers 4,085 station and frequency combinations. The [variable dictionary](Met_Variables.csv) describes source codes, units and equivalent names. A listed field may contain gaps. The minute inventory uses November 2026 samples. Verify minute units before converting values.

Daily reporting periods vary by station. Check **Metadata** before combining records. The app preserves original field names, including daily `maxt`, `mint` and `g_rad` (equivalent to `maxtp`, `mintp` and `glorad`) and monthly `maxgt` (equivalent to `mxgt`). The meaning and unit of `dos` remain unconfirmed.

Monthly `gdf` is the greatest daily rainfall in mm. The counts `rd` and `wd` use daily rainfall thresholds of at least 0.2 mm and 1.0 mm respectively.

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

Each Excel workbook or CSV part carries the source, licence links, liability notice and processing details in **Metadata**. 

### Map Attribution 
The interactive station map uses coastline data from [Natural Earth](https://www.naturalearthdata.com/).

## How to cite

**Station metadata and variable availability**

> Macartan, B. P. (2026). *Harmonised station metadata and meteorological variable availability for 2,088 weather stations in Ireland* (Version 1.1.0) [Data set]. Zenodo. https://doi.org/10.5281/zenodo.25827679

**Software**

Cite the release you used. The following DOI identifies the earlier v1.8.6 archive. For the v1.9.4 web app, record the version, web address and access date until its own DOI is available.

> Macartan, B. P. (2026). *Irish Climate Data: A Research-Oriented Tool for the Extraction, Processing and Completeness Assessment of Historical Meteorological Observations in Ireland* (Version 1.8.6) [Computer software]. Zenodo. https://doi.org/10.5281/zenodo.25595877

[![Software v1.8.6 DOI](https://zenodo.org/badge/DOI/10.5281/zenodo.25595877.svg)](https://doi.org/10.5281/zenodo.25595877)

Please also acknowledge Met Éireann as the original provider
of the meteorological observations.


## Developer
[Dr. Benjamin Macartan](https://ie.linkedin.com/in/benjaminmacartan) · [GitHub](https://github.com/bsocialsites/Met_data_download)

Use **Contact, Feedback & Support** in the [web app](https://script.google.com/macros/s/AKfycbxye6dlcXVZhl37atks810iTVlX_9EfJ668yomMDsrFMpiO-5tIWLo06q8qhRnvmUyD/exec) to report errors or suggest improvements. Include the station number, frequency, dates and request reference where available.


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
