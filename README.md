# DocFiller – Automated DOCX Report Generator

DocFiller is a tool that allows you to generate multiple `.docx` reports automatically from a template and an Excel dataset. It replaces placeholders in Word documents with real data and produces individual output files in a structured `results` folder.

## Features

- Select one or multiple `.docx` template files.
- Load dataset from an `.xlsx` Excel file.
- Replace placeholders in the document, header, and footer.
- Generate output files automatically in a `results` folder next to each template.
- Simple, resizable GUI built with Tkinter.

## Installation

1. Clone this repository:

```bash
git clone <https://github.com/xiaixue/docfiller.git>
cd DocFiller
```

## Usage

1. Run the application:
```
python main.py
```
2. In the GUI:
> Click Browse… to select one or more ```.docx ```templates.

> Click Browse… to select your Excel ```.xlsx``` dataset.

> Click Proceed to generate reports.

3. Generated reports will be saved in a ```results``` folder next to each template.

## UsagExcel Dataset Format

* The first non-empty row is treated as the header row.
* The first column is treated as a unique key for each contract or item.
* Subsequent columns correspond to placeholders in the ```.docx``` template.
```
+-------------+------------+-------------+---------------+---------------+------------+
| contract_no | type_ctr   | amount      | coordinates_x | coordinates_y | area_name  |
+-------------+------------+-------------+---------------+---------------+------------+
| CTR-2020-88 | Structure  | $1,400,000  | 19.3732       | -99.0919      | Laboratory |
| CTR-2020-89 | Electrical | $38,000,000 | 19.3727       | -99.0893      | Substation |
| CTR-2020-90 | Hydraulic  | $800,000    | 19.3687       | -99.0931      | Bathrooms  |
+-------------+------------+-------------+---------------+---------------+------------+

```
* Placeholders in the Word template should match the Excel header names exactly.

## Output File Naming
Each generated file is named:
```
{contract_no}_{template_filename}.docx
```
and placed inside a ```results``` folder next to the original template file.