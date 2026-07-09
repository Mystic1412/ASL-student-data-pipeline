# Student Data Fiscal Year Pipeline

A standalone Python automation tool designed to streamline internal student application tracking. This pipeline dynamically reads, cleans, and consolidates raw application data across multiple spreadsheet formats (`.csv` and `.xlsx`) into a singular master matrix report.

## 🚀 Key Features Built-In
* **Universal Multi-Format Ingestion:** Dynamically detects and processes both Excel workbooks and flat CSV files simultaneously within the workspace directory.
* **Academic Calendar Shift Logic:** Automatically maps dates into unified Fiscal Year cycles based on academic boundaries (e.g., separating `Sept - May` academic blocks from `June - Aug` summer tracking).
* **Data Anomaly Guardrails:** * Filters out invalid user age inputs (omits ages equal to `0` or greater than `115`).
  * Marks missing age records cleanly as `N/A`.
* **Application Status Filtering:** Automatically scans the tracking data and strips out records with an application status of `Declined` to preserve active enrollment metrics.
* **Pristine Matrix Layouts:** Generates multi-tab Excel reports (`Academic Year` vs. `Summer`) while masking zero-count grid sections as empty cells for maximum readability.

## 🛠️ How To Use (For Non-Technical Users)
1. Drop the compiled application file `ASLSeedsFY.exe` into the folder containing your raw data files.
2. Double-click the `ASLSeedsFY.exe` icon.
3. Open the newly generated master file named `Final_FY_Report.xlsx`.
