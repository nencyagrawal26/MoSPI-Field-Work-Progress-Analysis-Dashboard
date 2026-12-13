# MoSPI Field Work Progress Analysis Dashboard

A Streamlit-based dashboard for monitoring survey field-work progress and submission status across Regional Offices (ROs) and Sub-Regional Offices (SROs).

## Dashboard Features

The dashboard contains six sections:

1. **Dataset Overview** – Review the uploaded dataset, available quarters, record counts, variables, and column details.
2. **Field Work Completion** – Compare allotted work, expected completion, completed work, and completion percentages by RO/SRO.
3. **FSUs Pending with RO** – Identify FSUs pending with the RO beyond the configured submission-day limit.
4. **Referred-Back FSUs Pending with RO** – Review referred-back FSUs pending beyond the configured refer-back-day limit.
5. **Uniformity in Month-wise Field Work Submission to DS** – Examine month-wise field-work submission patterns.
6. **ZO Scrutiny** – Review scrutiny information using the uploaded ZO scrutiny workbook.

The sidebar provides survey configuration and analysis controls, including the survey name, analysis period, reference date, and configurable day limits.

## Repository Structure

```text
MoSPI-Field-Work-Progress-Analysis-Dashboard/
├── Paradata.py
├── Paradate.py
├── requirements.txt
├── mospi_logo.jpeg
└── README.md
```

`Paradata.py` and `Paradate.py` are separate application scripts. Run the script you intend to use.

## Getting Started

### 1. Requirements

- Python 3.9 or later
- pip

### 2. Clone the Repository

Replace the placeholder with your GitHub repository URL.

```bash
git clone https://github.com/nencyagrawal26/MoSPI-Field-Work-Progress-Analysis-Dashboard
cd MoSPI-Field-Work-Progress-Analysis-Dashboard
```

### 3. Install Dependencies

```bash
pip install -r requirements.txt
```
or
```bash
py -m pip install -r requirements.txt
```

### 4. Run the Dashboard

To run `Paradata.py`:

```bash
streamlit run Paradata.py
```
or
```bash
py -m streamlit run Paradata.py
```

To run `Paradate.py`:

```bash
streamlit run Paradate.py
```

Streamlit will display a local URL in the terminal. Open that URL in your browser. It is usually:

```text
http://localhost:8501
```

Keep `mospi_logo.jpeg` in the same directory as the Python scripts. The application expects this exact filename.

## Input Files

Upload the required files through the dashboard sidebar. Survey data and reference workbooks are not included in this repository.

### Survey Dataset

- **Format:** CSV
- **Purpose:** Main survey dataset.
- **Required for quarter filtering:** A column named `Quater`.

The analysis tabs also use survey identifiers, office fields, and submission-date fields. Ensure that the CSV contains the columns required by the analysis being used.

### RO/SRO Reference File

- **Format:** Excel (`.xlsx` or `.xls`)
- **Purpose:** Maps SRO abbreviations to their full names.
- **Required columns:**
  - `SRO`
  - `Abbreviation`

### ZO Scrutiny File

- **Format:** Excel (`.xlsx` or `.xls`)
- **Purpose:** Provides data for the ZO Scrutiny section.
- **Required columns:**
  - `RO`
  - `SRO`
  - `Total grading alloted at ZO during scrutiny`

## Dependencies

The Python packages required by the applications are listed in [`requirements.txt`](requirements.txt):

- Streamlit
- pandas
- openpyxl
- xlrd

Install them with:

```bash
pip install -r requirements.txt
```

## Data Protection

- Do not commit confidential, personally identifiable, or otherwise restricted survey data.
- Do not commit passwords, API keys, access tokens, or other credentials.
- Use only approved datasets and follow applicable data-sharing and information-security requirements.
- A private GitHub repository does not automatically secure data entered into a deployed application. Apply appropriate access restrictions to any deployment.

## Deployment

The dashboard can be deployed on a Streamlit-compatible hosting platform.

Before deployment:

1. Select the application script to deploy (`Paradata.py` or `Paradate.py`).
2. Confirm that `requirements.txt` and `mospi_logo.jpeg` are present in the repository.
3. Test the selected script with an approved sample dataset.
4. Configure deployment access appropriately for the data being processed.

---

**Framework:** Streamlit  
**Language:** Python  
**Project:** MoSPI Field Work Progress Analysis Dashboard
