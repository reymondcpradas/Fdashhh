QUICK START
Extract all files to a new folder. Double-click Run_Dashboard.bat or open the folder in VS Code and press Ctrl+Shift+B. This opens the included HTML directly without installing packages. You can also use python app.py.

PALAY PRODUCTION IN AGUSAN DEL SUR
Extract all files. Open Palay_Verified.html or run python app.py
in the extracted folder. Both open the reference layout with no packages
to install. Use included dataset loads a copy of the original workbook.
You may instead upload a compatible workbook. Processing stays local.

For the optional Streamlit version on Windows run .\Run_Streamlit.bat
from PowerShell. Setup needs internet and standard 64-bit Python 3.11–3.14.
The launcher uses a separate environment. Stop the server with Ctrl+C.

Open Correlations and choose Monthly weather. Select year, calendar month,
location and Same semester or Annual. January–June match S1 and July–December
match S2. Production, area, yield and price describe the entire harvest period.
The year selects a displayed observation. Pearson r uses the same calendar
month across all available years, one pair per year.

For municipal weather, expand Optional municipal weather measurements.
Download the CSV template and enter observed monthly rainfall totals in mm
and mean temperatures in degrees Celsius. Remove unobserved rows. Upload
the CSV there. Missing local observations remain blank. This CSV applies
only to the monthly correlation view. Other results use provincial weather.
The main CSV template contains semester values only. Use Excel for months.

For differences from manuscript Table 13, select the province and annual
production relationships in Correlations. Expand the price and temperature
calculation comparison. See Study_review.txt for findings.
