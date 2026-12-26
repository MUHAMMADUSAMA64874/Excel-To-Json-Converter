
# Excel to JSON Converter

## Overview
This project is a web application built with Streamlit that allows users to create custom Excel templates and convert Excel/CSV files to flattened JSON format. 

## Features
- Create custom Excel templates with specified column names and sample values.
- Convert existing Excel and CSV files into JSON format.
- View data in both table and JSON formats.
- Download converted files in CSV and JSON formats.

## Installation
To run this application locally, follow these steps:

1. Clone the repository:
   ```bash
   git clone https://github.com/MUHAMMADUSAMA64874/Excel-To-Json-Converter.git
   cd Excel-To-Json-Converter
   ```

2. Install the required packages:
   ```bash
   pip install streamlit pandas textblob xlsxwriter openpyxl xlrd
   ```

3. Run the application:
   ```bash
   streamlit run main.py
   ```

## Usage
1. **Create a Template**: Navigate to the "Create Template" section to define your columns and download the template.
2. **Convert Files**: Upload your Excel or CSV file in the "Convert File" section to get the JSON output.

Blank cells and non-finite numbers export as JSON `null`. Excel dates and times use ISO 8601 strings. Column names must remain unique when converted to text.

Enable **Preserve text IDs and codes** for identifiers such as `00123` or region codes like `NA`. With this option, CSV values stay as text and Excel keeps its stored cell types. Empty cells become `null`. Store Excel IDs as text because a numeric cell formatted with leading zeros only stores the number.

Run the conversion tests with `python -m unittest discover -s tests`.

## Images
Here are some screenshots of the application:

1. ![Screenshot 1](Images/Screenshot%202025-06-28%20234825.png)
2. ![Screenshot 2](Images/Screenshot%202025-06-28%20234837.png)
3. ![Screenshot 3](Images/Screenshot%202025-06-28%20234852.png)
4. ![Screenshot 4](Images/Screenshot%202025-06-28%20234902.png)

## Contributing
Contributions are welcome! Please submit a pull request or open an issue to discuss any changes.

## License
This project is licensed under the MIT License - see the [LICENSE](LICENSE) file for details.

## Contact
For support, please contact: [tahir12721@gmail.com](mailto:tahir12721@gmail.com)

