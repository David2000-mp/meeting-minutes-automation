# Meeting Minutes Automation

This project automates the generation of meeting minutes based on a list of pending items stored in a Google Sheets document. It integrates with Google Drive to fetch the Excel file and processes the data to create structured meeting minutes.

## Project Structure

```
meeting-minutes-automation
├── src
│   ├── main.py               # Entry point of the application
│   ├── google_drive
│   │   └── drive_client.py   # Handles Google Drive API interactions
│   ├── excel
│   │   └── excel_reader.py   # Reads data from the Excel file
│   ├── minutes
│   │   └── generator.py      # Generates meeting minutes
│   └── utils
│       └── helpers.py        # Utility functions
├── requirements.txt          # Project dependencies
└── README.md                 # Project documentation
```

## Setup Instructions

1. Clone the repository:
   ```
   git clone <repository-url>
   cd meeting-minutes-automation
   ```

2. Install the required dependencies:
   ```
   pip install -r requirements.txt
   ```

3. Set up Google Drive API credentials:
   - Follow the instructions in the Google Drive API documentation to create a project and obtain credentials.
   - Save the credentials file in the appropriate directory.

## Usage

To run the application, execute the following command:
```
python src/main.py
```

This will initialize the Google Drive client, read the specified Excel file, and generate the meeting minutes based on the pending items.

## Examples

- Ensure your Excel file is structured correctly with a list of pending items.
- The generated meeting minutes will be formatted and printed to the console or saved as specified in the implementation.

## Contributing

Feel free to submit issues or pull requests for improvements or bug fixes.