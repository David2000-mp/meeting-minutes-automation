# Meeting Minutes Automation

This project automates the generation of meeting minutes based on a list of tasks stored in a Google Drive Excel file.

## Project Structure

```
meeting-minutes-automation
├── src
│   ├── index.py                # Entry point of the application
│   ├── google_drive
│   │   └── drive_client.py      # Handles Google Drive API interactions
│   ├── excel
│   │   └── excel_reader.py      # Reads tasks from the Excel file
│   ├── minutes
│   │   └── generator.py         # Generates meeting minutes
│   └── utils
│       └── helpers.py           # Utility functions
├── requirements.txt             # Project dependencies
└── README.md                    # Project documentation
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
   - Follow the instructions on the Google Developers Console to create a project and obtain your credentials.
   - Save the credentials file in the project directory.

## Usage

1. Ensure your Excel file with tasks is uploaded to Google Drive.
2. Update the `index.py` file with the path to your Excel file.
3. Run the application:
   ```
   python src/index.py
   ```

The application will authenticate with Google Drive, read the specified Excel file, and generate meeting minutes based on the tasks listed.

## Contributing

Feel free to submit issues or pull requests for improvements or bug fixes.