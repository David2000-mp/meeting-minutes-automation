# main.py

from google_drive.drive_client import DriveClient
from excel.excel_reader import ExcelReader
from minutes.generator import MinutesGenerator

def main():
    # Initialize Google Drive client
    drive_client = DriveClient()
    drive_client.authenticate()

    # Read the Excel file
    excel_reader = ExcelReader('path/to/your/excel/file.xlsx')
    pending_items = excel_reader.read_pending_items()

    # Generate meeting minutes
    minutes_generator = MinutesGenerator(pending_items)
    meeting_minutes = minutes_generator.generate_minutes()

    # Output the meeting minutes
    print(meeting_minutes)

if __name__ == "__main__":
    main()