# CV and Cover Letter Generator

A set of Python scripts to automatically generate modern and sleek Word (DOCX) resumes and cover letters. This project uses `python-docx` to programmatically build perfectly formatted, styled templates.

## Features
- Generates French & English CVs.
- Generates Cover Letters matching the CV design.
- Uses custom colors, beautiful fonts (Calibri), and narrow margins.
- Extensible code - easily swap in your own details and jobs!

## Requirements
- Python 3.x
- `python-docx`

## Installation
1. Clone the repository
2. Install requirements:
```bash
pip install -r requirements.txt
```

## Usage
Run the desired script to generate a DOCX file in the same directory:
```bash
python generate_cv.py
python generate_english.py
python generate_letter.py
```

## Customization
We use a central data storage file called `cv_data.json`. The data logic has been externalized. Open `cv_data.json` to insert your name, jobs, skills, and cover letter text. The Python scripts will automatically read from this JSON to generate your formatted docx files. This also sets the stage for future upgrades like parsing an existing PDF CV into the `cv_data.json` format.

## License
MIT License
