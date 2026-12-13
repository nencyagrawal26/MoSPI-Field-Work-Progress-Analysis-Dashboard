MoSPI Field Work Progress Analysis Dashboard
A Streamlit application for monitoring survey field-work progress and
submission status across Regional Offices (ROs) and Sub-Regional Offices
(SROs).
Dashboard features
The dashboard is organised into six sections:
---
Section                             Purpose
---
Dataset Overview                Review the uploaded dataset,
available quarters, records,
variables and column details.
Field Work Completion           Compare allotted work, expected
completion and completed work by
RO/SRO.
FSUs Pending with RO            Identify FSUs pending with the RO
beyond the configured
submission-day limit.
Referred-Back FSUs Pending with   Review referred-back FSUs pending
RO                                beyond the configured
refer-back-day limit.
Uniformity in Month-wise Field    Examine month-wise field-work
Work Submission to DS             submission patterns.
ZO Scrutiny                     Review scrutiny information using
the uploaded ZO scrutiny workbook.
The sidebar provides the survey configuration and analysis controls,
including the survey name, analysis period, reference date and
configurable day limits.
Repository structure
``` text
MoSPI-Field-Work-Progress-Analysis-Dashboard/
├── Paradata.py
├── Paradate.py
├── requirements.txt
├── mospi_logo.jpeg
└── README.md
```
Both Python files are retained as separate application scripts. Run the
script you intend to use; this README does not treat either file as an
obsolete version.
Getting started
1. Requirements
Python 3.9 or later
pip
2. Clone the repository
Replace the placeholder with the repository's HTTPS or SSH URL.
``` bash
git clone <YOUR_REPOSITORY_URL>
cd MoSPI-Field-Work-Progress-Analysis-Dashboard
```
3. Install dependencies
``` bash
pip install -r requirements.txt
```
4. Start the dashboard
Run either application:
``` bash
streamlit run Paradata.py
```
Or:
``` bash
streamlit run Paradate.py
```
Open the local URL displayed in the terminal (typically
`http://localhost:8501`).
Keep `mospi_logo.jpeg` in the repository root, alongside the Python
script. The applications look for the logo using this filename.
Input files
Upload the required files through the dashboard sidebar. Survey and
reference workbooks are not included in this repository.
---
Input                   Format                  Purpose / required fields
---
Survey dataset          CSV                     Main survey data. Quarter filtering uses the
`Quater` column.
RO/SRO reference        `.xlsx` or `.xls`       Maps SRO abbreviations to names. Requires `SRO`
and `Abbreviation` columns.
ZO scrutiny data        `.xlsx` or `.xls`       Supplies scrutiny information. Requires `RO`,
`SRO` and
`Total grading alloted at ZO during scrutiny`
columns.
The analysis tabs also rely on survey identifiers, office fields and
submission-date fields. Ensure that the uploaded CSV contains the
columns expected by the selected analysis.
Dependencies
Dependencies are maintained in `requirements.txt`:
Streamlit
pandas
openpyxl
xlrd
Data protection
Do not commit confidential, personally identifiable or otherwise
restricted survey data.
Do not commit passwords, API keys, access tokens or credentials.
Use only approved datasets and follow applicable data-sharing and
information-security requirements.
A private GitHub repository does not automatically secure data
entered into a deployed application. Apply appropriate access
restrictions to any deployment.
Deployment
The dashboard can be deployed on a Streamlit-compatible hosting
platform.
Before deployment:
Select the intended application script (`Paradata.py` or
`Paradate.py`).
Confirm that `requirements.txt` and `mospi_logo.jpeg` are present.
Test the selected script with an approved sample dataset.
Configure deployment access appropriately for the data being
processed.
---
Project: MoSPI Field Work Progress Analysis Dashboard  
Framework: Streamlit  
Language: Python
