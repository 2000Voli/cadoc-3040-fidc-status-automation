\# CADOC 3040 FIDC Status Automation



!\[Python](https://img.shields.io/badge/Python-3.11-blue)

!\[Selenium](https://img.shields.io/badge/Selenium-Web%20Automation-green)

!\[BACEN](https://img.shields.io/badge/BACEN-SCR%20Monitoring-red)

!\[BeautifulSoup](https://img.shields.io/badge/BeautifulSoup-HTML%20Parsing-purple)

!\[Excel](https://img.shields.io/badge/Excel-Batch%20Processing-success)

!\[Status](https://img.shields.io/badge/Status-Active-success)



Python automation for large-scale FIDC status consultation in SCR/BACEN environments.



\---



\# Overview



This project automates the consultation of FIDC reporting status inside the SCR/BACEN platform.



The automation processes Excel spreadsheets containing multiple CNPJs, performs batch consultations for reporting periods and exports consolidated monitoring results to Excel.



The solution was developed to support CADOC 3040 operational closing routines and regulatory monitoring workflows.



\---



\# Problem Solved



Manual FIDC status verification inside SCR/BACEN was operationally inefficient and highly time-consuming.



When spreadsheets contained hundreds of FIDCs, the process could take approximately one full working day.



This automation enabled large-scale consultation, reduced manual effort and improved operational visibility during regulatory closing periods.



\---



\# Main Features



\- Batch FIDC consultation

\- Multi-period status monitoring

\- Selenium web automation

\- Manual SCR/BACEN login support

\- Dynamic HTML parsing

\- BeautifulSoup integration

\- Automatic status extraction

\- Last remittance identification

\- Excel report generation

\- Screenshot capture on failures

\- Support for large spreadsheets

\- Operational monitoring support



\---



\# Technical Stack



\- Python

\- Selenium

\- BeautifulSoup

\- pandas

\- openpyxl

\- xlsxwriter

\- Web automation

\- HTML parsing

\- Regulatory operations monitoring



\---



\# Project Structure



```text

cadoc-3040-fidc-status-automation/

│

├── README.md

├── requirements.txt

├── .gitignore

│

├── src/

│   └── fidc\_status\_automation.py

│

├── docs/

│   └── README.md

│

├── samples/

│   └── README.md

│

└── outputs/

```



\---



\# Operational Impact



This automation reduced a manual process that could consume approximately one full working day.



The solution improved monitoring efficiency for CADOC 3040 operational routines and enabled large-scale consultation of FIDC regulatory submission statuses.



\---



\# Security \& Privacy



This repository does not contain real CNPJs, credentials, screenshots, Excel outputs or sensitive regulatory information.



All examples must be anonymized before publication.



\---



\# Future Improvements



\- Add headless browser execution

\- Add structured logging

\- Add retry logic

\- Add configurable reporting periods

\- Add dashboard generation

\- Add automatic status comparison

\- Add parallelized consultation

\- Add execution metrics

