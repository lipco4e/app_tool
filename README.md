# Appointment Creation Tool v1.5

A Python-based tool for processing appointment data and extracting contact information from Excel files.

## Features

- 📅 Extracts Address & Cell Numbers from source data
- 🧹 Cleans phone numbers to +260 format
- 🔄 Aggregates unique values per client
- 📊 Outputs ready-to-use appointment dataset
- 🖥️ User-friendly GUI for file selection

## Requirements

- Python 3.7+
- pandas
- openpyxl
- tkinter (usually included with Python)

## Installation

1. Clone this repository
2. Install dependencies:
   ```bash
   pip install pandas openpyxl
   ```

## Usage

### Running from Source
```bash
python appointment_tool.py
```

### Running the Executable
Double-click `appointment_tool.exe` in the `dist` folder, or run:
```bash
./dist/appointment_tool.exe
```

The tool will prompt you to:
1. Select the Appointment List (main appointment data file)
2. Select the Source List (contact information file)
3. Choose output location for the processed Excel file

## Input Files

- **Appointment List**: Excel file containing appointment data with columns like NUPN, ART/SM Number, dates, etc.
- **Source List**: Excel file containing contact information with address and phone number data

## Output

The tool generates an Excel file with:
- Merged appointment and contact data
- Cleaned phone numbers in +260 format
- Extracted addresses and cell numbers
- Notes and flags for data quality

## Version History

- **v1.5**: Improved user prompts and interface, fixed duplicate output messages

## License

This project contains original code and uses only standard Python libraries. No copyrighted materials are included.

## Contributing

Please ensure any contributions do not include copyrighted materials or violate licensing terms.

## Support & Contact

**Developer:** lipco4e  
**Email:** remote.brittle616@passinbox.com  

For support, bug reports, or feature requests, please reach out via email. We appreciate your feedback and look forward to helping you make the most of this tool!