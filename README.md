# Wunderbar — Reporting Automation

**Author of the original project: Luis Felipe Paulinyi**

Wunderbar was an Excel/VBA tool I developed at COGEA, within the Brazilian Federal Revenue Service, before the widespread availability of generative AI. The purpose was to simplify the preparation of daily operational monitoring reports and produce an HTML report automatically, rather than manually drafting the same analysis every day.

The original workbook consolidated activity across in-person and digital service channels. The VBA routines prepared the spreadsheet for incoming observations, located reporting dates and national totals, computed changes from the previous reporting day, identified the most requested services, and assembled HTML text with the results. The code illustrates the practical use of VBA for routine data processing, numerical comparisons and automated reporting.

## Repository contents

| File | Purpose |
| --- | --- |
| [HistoricalReport.bas](vba/historical/HistoricalReport.bas) | Original-era HTML report generation routine, adapted for disclosure. |
| [HistoricalDataPreparation.bas](vba/historical/HistoricalDataPreparation.bas) | Original-era spreadsheet preparation routine, adapted for disclosure. |
| [Wunderbar_Demo.xlsx](workbook/Wunderbar_Demo.xlsx) | Clean demonstration workbook using fabricated metrics and live formulas. |
| [WunderbarDemo.bas](vba/demo/WunderbarDemo.bas) | New portable VBA demonstration module for exporting a local HTML report. |
| [Historical-style narrative report](sample-output/historical-style.html) | English recreation of the original narrative format, using only synthetic values. |
| [Example HTML report](sample-output/index.html) | Illustrative rendering of the demo's reporting format, calculated from the same synthetic inputs. |

![Demonstration workbook with synthetic data](screenshots/dashboard.png)

## Original work vs. portfolio edition

The historical routines were written by me before generative AI tools were widely available. The 2026 portfolio edition was prepared with AI assistance: comments were translated into English, internal references and identifiers were removed or generalized, and a separate mock workbook and portable export module were created. The historical routines retain their original procedural structure but are provided for review, not as a runnable implementation against the mock workbook. The original workbook contains additional routines for institutional systems; those modules, real operational records, embedded VBA binaries, pivot caches and internal links are intentionally excluded.

The example values are entirely fictitious, not transformed or sampled official records. Both HTML examples are illustrative renderings, not execution logs from Microsoft Excel. The workbook's formulas were checked in the authoring engine. Native Excel VBA execution has not been verified here.

## Run the portable demonstration

1. Download and open the demonstration workbook in desktop Microsoft Excel.
2. Save a copy as **Excel Macro-Enabled Workbook (.xlsm)**.
3. Press **Alt+F11** (Windows) to open the Visual Basic Editor. Import the module WunderbarDemo.bas from vba/demo using **File > Import File**.
4. On the **Input** worksheet, edit the amber values. Confirm the category totals agree with the latest-day in-person count.
5. Press **Alt+F8**, select ExportDemoReport, and run it. Choose a local HTML destination.
6. Open the resulting HTML file in your browser.

Only enable macros after reviewing the source. The demo module reads the workbook and writes a local HTML file; it does not query external systems. The historical source files are not needed for this exercise and should not be imported into the demonstration workbook.

## Scope and disclosure

This repository is a technical work sample, not an official publication or an operational version of the system. No license for redistribution of the historical institutional work is asserted. Publication or sharing of historical source remains subject to applicable institutional authorization.
