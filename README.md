# Instagram Content Performance Analysis

An Excel-based data analytics project that explores Instagram content
performance across **29,999 posts** and **20 unique account IDs**,
covering **November 2024 to November 2025**. The project focuses on
understanding content performance and communicating the analysis through
an interactive Excel dashboard, supporting charts, and a
presentation/report.

------------------------------------------------------------------------

## Table of Contents

-   [Project Overview](#project-overview)
-   [Project Objectives](#project-objectives)
-   [Project at a Glance](#project-at-a-glance)
-   [Dataset](#dataset)
-   [Repository Structure](#repository-structure)
-   [Tools and Techniques](#tools-and-techniques)
-   [Data Preparation](#data-preparation)
-   [Analysis and Dashboard](#analysis-and-dashboard)
-   [Project Workflow](#project-workflow)
-   [Results and Deliverables](#results-and-deliverables)
-   [How to Explore the Project](#how-to-explore-the-project)
-   [Limitations and Future
    Improvements](#limitations-and-future-improvements)
-   [Author](#author)
-   [License](#license)

------------------------------------------------------------------------

## Project Overview

Instagram is a highly competitive content platform where performance can
vary by account, publishing period, and content. This project uses
Microsoft Excel to examine a dataset of Instagram posts and organise the
information into an analysis-ready format.

The workflow starts with the raw dataset, proceeds through data checks
and preparation, and then uses Excel analysis features to explore
performance. The final outputs include an Excel analysis workbook, a
dashboard, supporting screenshots, a PDF report, and a PowerPoint
presentation.

The repository is intended as a portfolio project demonstrating
practical spreadsheet-based data preparation, analysis, visualisation,
and communication.

## Project Objectives

The primary objective is to **understand Instagram content performance**
using the available post-level and account-level data.

The analysis is organised around questions such as:

-   How does Instagram reach change over time?
-   How does performance vary across the reporting months?
-   How many followers are gained over the analysed period?
-   What patterns can be identified across accounts and posts?
-   Which content or performance measures appear strongest in the
    dataset?
-   How can the results be communicated clearly through a dashboard?

These are the analytical questions the project is designed to explore.
Specific rankings and numerical conclusions should be taken from the
workbook and report rather than inferred from the project description
alone.

## Project at a Glance

  -----------------------------------------------------------------------
  Item                                Details
  ----------------------------------- -----------------------------------
  Project                             Instagram Content Performance
                                      Analysis

  Platform                            Instagram

  Dataset size                        29,999 posts

  Unique accounts                     20 account IDs

  Reporting period                    November 2024 -- November 2025

  Main tool                           Microsoft Excel

  Dataset source                      Kaggle

  Main outputs                        Excel analysis workbook, dashboard,
                                      PDF report, PowerPoint presentation
  -----------------------------------------------------------------------

## Dataset

The dataset was sourced from **Kaggle** and contains Instagram post
performance information for 20 unique account IDs.

-   **Number of records:** 29,999 posts
-   **Coverage:** November 2024 through November 2025
-   **Unit of analysis:** Instagram posts, with account identifiers
    available for account-level comparisons
-   **Source:** [Kaggle](https://www.kaggle.com/datasets)

> **Dataset attribution:** The specific Kaggle dataset page or author
> URL was not included in the project information supplied for this
> README. Replace the general Kaggle link above with the exact dataset
> URL if you have it. Check the dataset's terms before redistributing
> the raw data.

The repository contains both raw and cleaned data workbooks. Refer to
the Excel files for the complete field names, data types, and underlying
records.

## Repository Structure

``` text
INSTAGRAM-CONTENT-PERFORMANCE-ANALYSIS/
│
├── Analysis/
│   └── Instagram_Analytics (Autosaved).xlsx
│
├── clean data/
│   └── Clean data 1.xlsx
│
├── raw data/
│   └── RAW DATA.xlsx
│
├── Result/
│   ├── Account Information Screenshot.png
│   ├── Dashboard Screenshot.png
│   ├── Data screenshot 1.png
│   ├── Data screenshot 2.png
│   ├── Instagram_Content_Performance_Analysis PDF.pdf
│   ├── Instagram_Content_Performance_Analysis PPT.pptx
│   ├── followers gained screenshot.png
│   └── month-wise reach screenshot.png
│
└── README.md
```

### Folder guide

  -----------------------------------------------------------------------------------------------------------------------------------------------------
  Folder / file                                                                                                     Purpose
  ----------------------------------------------------------------------------------------------------------------- -----------------------------------
  [`raw data/`](./raw%20data/)                                                                                      Original dataset workbook

  [`RAW DATA.xlsx`](./raw%20data/RAW%20DATA.xlsx)                                                                   Raw Instagram data

  [`clean data/`](./clean%20data/)                                                                                  Prepared dataset workbook

  [`Clean data 1.xlsx`](./clean%20data/Clean%20data%201.xlsx)                                                       Cleaned/prepared data

  [`Analysis/`](./Analysis/)                                                                                        Excel analysis and dashboard
                                                                                                                    workbook

  [`Instagram_Analytics (Autosaved).xlsx`](./Analysis/Instagram_Analytics%20%28Autosaved%29.xlsx)                   Main analysis workbook

  [`Result/`](./Result/)                                                                                            Visual outputs and final project
                                                                                                                    deliverables

  [`Dashboard Screenshot.png`](./Result/Dashboard%20Screenshot.png)                                                 Dashboard preview

  [`Instagram_Content_Performance_Analysis PDF.pdf`](./Result/Instagram_Content_Performance_Analysis%20PDF.pdf)     PDF project report

  [`Instagram_Content_Performance_Analysis PPT.pptx`](./Result/Instagram_Content_Performance_Analysis%20PPT.pptx)   Project presentation
  -----------------------------------------------------------------------------------------------------------------------------------------------------

## Tools and Techniques

### Tools

-   **Microsoft Excel** --- data preparation, analysis, calculations,
    charts, and dashboard development.
-   **GitHub** --- project storage, documentation, and portfolio
    sharing.

### Excel techniques

The project uses the following Excel features:

-   **Pivot Tables** to summarise and explore data across relevant
    dimensions.
-   **Pivot Charts and charts** to visualise patterns and comparisons.
-   **Excel formulas** to calculate and derive analytical measures.
-   **Slicers** to interactively filter dashboard views.
-   **Dashboard creation** to bring important summaries and
    visualisations together.
-   **Sorting, filtering, formatting, and other spreadsheet features**
    to support exploration and presentation.

## Data Preparation

The source dataset was reported to be largely clean before the
project-specific preparation. The preparation work therefore focused on
standardising dates and text, along with other necessary checks and
adjustments.

The documented preparation approach includes:

1.  Opening and reviewing the raw workbook.
2.  Checking the available data and its structure.
3.  Standardising date values to support consistent time-based analysis.
4.  Standardising text values where needed to improve consistency.
5.  Performing other necessary preparation checks while retaining the
    source data.
6.  Using the prepared workbook as the basis for the Excel analysis.

The raw and cleaned workbooks are both retained in the repository so
that the preparation stage can be reviewed. This README does not claim
that particular duplicate-removal, missing-value-imputation, or
outlier-treatment procedures were performed unless those steps are
documented in the workbook.

### Data preparation previews

The following screenshots provide visual references for the data used in the project.

**Data view — screenshot 1**

![Supporting data view 1](./Result/Data%20screenshot%201.png)

**Data view — screenshot 2**

![Supporting data view 2](./Result/Data%20screenshot%202.png)

## Analysis and Dashboard

The analysis workbook brings together spreadsheet-based calculations,
summaries, charts, and dashboard elements. The repository's result
assets indicate that the project includes views related to:

-   Account information
-   Overall dashboard
-   Month-wise reach
-   Followers gained
-   Supporting data views

The dashboard uses slicers and visualisations to make it easier to
explore the available information. For exact KPI values, account
rankings, best-performing periods, and other numerical findings, consult
the analysis workbook and final report.

### Interactive dashboard preview

The main dashboard brings the key performance views together in one place.

![Instagram content performance dashboard](./Result/Dashboard%20Screenshot.png)

### Account-level analysis

![Account information screenshot](./Result/Account%20Information%20Screenshot.png)

### Reach trend analysis

The month-wise view supports comparison of reach across the reporting period.

![Month-wise reach screenshot](./Result/month-wise%20reach%20screenshot.png)

### Follower growth analysis

![Followers gained screenshot](./Result/followers%20gained%20screenshot.png)

## Project Workflow

The following diagram summarises the project workflow from source data
to final communication.

``` mermaid
flowchart TD
    A["Kaggle dataset"] --> B["Raw data workbook"]
    B --> C["Review data structure and quality"]
    C --> D["Standardise dates and text"]
    D --> E["Other required data checks"]
    E --> F["Clean data workbook"]
    F --> G["Excel analysis"]
    G --> H["Pivot Tables and formulas"]
    H --> I["Charts and slicers"]
    I --> J["Interactive dashboard"]
    J --> K["Insights and interpretation"]
    K --> L["PDF report and PowerPoint presentation"]

    B -. "Source retained" .-> M["Repository"]
    F --> M
    G --> M
    J --> M
    L --> M
```

## Results and Deliverables

The repository includes the following deliverables:

  -----------------------------------------------------------------------
  Deliverable                         What it contains
  ----------------------------------- -----------------------------------
  Excel analysis workbook             Main Excel analysis and dashboard
                                      file

  Dashboard screenshot                Static preview of the dashboard

  Month-wise reach screenshot         Supporting visual focused on reach
                                      over time

  Followers gained screenshot         Supporting visual focused on
                                      follower growth

  Account information screenshot      Account-related supporting view

  PDF report                          Shareable project report

  PowerPoint presentation             Presentation version of the project
  -----------------------------------------------------------------------

Open the files directly:

-   [Excel analysis
    workbook](./Analysis/Instagram_Analytics%20%28Autosaved%29.xlsx)
-   [Raw data workbook](./raw%20data/RAW%20DATA.xlsx)
-   [Cleaned data workbook](./clean%20data/Clean%20data%201.xlsx)
-   [PDF
    report](./Result/Instagram_Content_Performance_Analysis%20PDF.pdf)
-   [PowerPoint
    presentation](./Result/Instagram_Content_Performance_Analysis%20PPT.pptx)

## How to Explore the Project

1.  Open the
    [repository](https://github.com/soumyaa27-ux/INSTAGRAM-CONTENT-PERFORMANCE-ANALYSIS).
2.  Review the original dataset in
    [`raw data/RAW DATA.xlsx`](./raw%20data/RAW%20DATA.xlsx).
3.  Compare it with
    [`clean data/Clean data 1.xlsx`](./clean%20data/Clean%20data%201.xlsx).
4.  Open
    [`Analysis/Instagram_Analytics (Autosaved).xlsx`](./Analysis/Instagram_Analytics%20%28Autosaved%29.xlsx)
    in Microsoft Excel.
5.  Explore the available Pivot Tables, charts, formulas, and slicers.
6.  Review the [PDF
    report](./Result/Instagram_Content_Performance_Analysis%20PDF.pdf)
    and [PowerPoint
    presentation](./Result/Instagram_Content_Performance_Analysis%20PPT.pptx)
    for the project outputs.

**Recommended:** Use a desktop version of Microsoft Excel for the best
experience with workbook features such as slicers and interactive
dashboard controls. Some features may behave differently in spreadsheet
applications other than Excel.

## Limitations and Future Improvements

Potential next steps to extend the project include:

-   Add the exact Kaggle dataset citation and dataset
    license/attribution details.
-   Document the full data dictionary and exact column names.
-   Record the definitions and calculation logic for each KPI.
-   Add a concise findings section with verified numerical insights from
    the workbook.
-   Add validation notes describing the specific data-quality checks
    performed.
-   Extend the analysis with additional account, content-format, and
    time-period comparisons where the dataset supports them.
-   Rebuild or supplement the analysis in Power BI or Python for
    additional interactivity and reproducibility.

## Author

**Soumya Raghuwanshi**

-   GitHub: [@soumyaa27-ux](https://github.com/soumyaa27-ux)
-   Email: <soumyarghwnsh@gmail.com>

For questions or feedback about this project, feel free to connect
through GitHub or email.

## License

No license has been added to this repository at this time. All rights
remain with the respective content owner(s). Unless a license is added,
do not assume that the project files or dataset may be reused, modified,
or redistributed.

------------------------------------------------------------------------

```{=html}
<p align="center">
```
`<i>`{=html}Instagram Content Performance Analysis \| Microsoft Excel
Data Analytics Project`</i>`{=html}
```{=html}
</p>
```
