# Student Academic Performance Dashboard

## Overview

This project provides a Python-based tool for analyzing students'
academic performance across semesters and identifying courses with
higher failure rates.

The program processes an anonymized Excel spreadsheet containing student
academic records and course information, generating an interactive HTML
dashboard.

The main objectives are to:

-   Analyze students' academic performance over successive semesters.
-   Monitor student progression and academic results.
-   Identify courses with higher failure rates.
-   Support the identification of courses that may require attention in
    terms of teaching and student support.
-   Provide a visual overview of academic performance indicators.

## Data Source and Privacy

The original data used in this project come from semester academic
reports (grade transcripts) at the Universidade Federal Fluminense
(UFF), Brazil.

At UFF, semester reports are used to compile student academic records.
These records are processed and organized into an Excel spreadsheet
(`ResumoSemestres_Anonimo.xlsx`), which serves as the input for the
Python program.

**Important privacy notice:**

-   The original semester reports are not included in this repository
    due to student privacy considerations.
-   Student names and identification numbers have been changed.
-   The data included in the example spreadsheet have been modified and
    do not represent the original student records.
-   No actual personal student information is intentionally provided in
    the distributed example data.

The anonymized and modified Excel file is used to demonstrate the data
processing workflow and dashboard generation. Anonymization does not, by
itself, guarantee that re-identification is impossible. Before
publishing or sharing any dataset, ensure that it has been reviewed for
indirect identifiers and complies with applicable institutional rules
and privacy requirements.

## Requirements

Python 3 is required.

Install the dependencies listed in `requirements.txt`:

``` bash
python -m pip install -r requirements.txt
```

## Input Data

The program requires an Excel spreadsheet containing anonymized student
academic records and course information.

Example input file:

`ResumoSemestres_Anonimo.xlsx`

The spreadsheet is prepared from semester academic reports and organized
for processing by the Python program. The original academic reports are
not distributed with this project.

## Usage

Run the program from the terminal in the project directory:

``` bash
python gera_dashboard_semestres.py ResumoSemestres_Anonimo.xlsx THG_Total.html
```

The command-line arguments are:

-   `gera_dashboard_semestres.py`: Python script responsible for
    processing the data and generating the dashboard.
-   `ResumoSemestres_Anonimo.xlsx`: Input Excel spreadsheet containing
    anonymized and modified academic records.
-   `THG_Total.html`: Output HTML file containing the dashboard.

After execution, open `THG_Total.html` in a web browser to explore the
results.

## Project Workflow

The processing workflow consists of three main steps:

1.  **Data preparation:** Semester academic reports are organized into
    an anonymized and modified Excel spreadsheet.
2.  **Data processing:** The Python program reads and processes the
    student and course information.
3.  **Dashboard generation:** An interactive HTML dashboard is generated
    to visualize academic performance and course failure patterns.

## Suggested Repository Structure

``` text
project/
├── gera_dashboard_semestres.py
├── ResumoSemestres_Anonimo.xlsx
├── requirements.txt
├── README.md
├── LICENSE
└── CITATION.cff
```

The spreadsheet shown above is an example input file. Do not include
original semester reports or files containing identifiable student
information in the public repository.

## License

This project is distributed under the **Apache License 2.0**.

You are free to use, modify, adapt, and redistribute this software,
including for commercial purposes, subject to the terms and conditions
of the license.

When redistributing the software or derivative works, preserve the
applicable copyright, license, and attribution notices identifying the
original authors and project. The Apache License 2.0 does not generally
require derivative works to be distributed under the same license or
their source code to be made public.

See the [`LICENSE`](LICENSE) file for the complete license terms.

## Citation and Attribution

If you use this software in academic publications, technical reports,
research projects, or other work, please acknowledge and cite the
original project and its authors.

The recommended citation information is provided in
[`CITATION.cff`](CITATION.cff). GitHub can use this file to display a
**Cite this repository** option.

Please preserve the applicable attribution and license notices when
redistributing the software, as required by the Apache License 2.0.

## Acknowledgements

This project uses anonymized and modified academic data derived from
semester reports at the Universidade Federal Fluminense (UFF).

The project is intended to support academic performance analysis,
institutional assessment, and the identification of courses that may
present challenges to student progression.
