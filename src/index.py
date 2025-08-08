from google_drive.drive_client import DriveClient
from excel.excel_reader import ExcelReader
from minutes.generator import MinutesGenerator

def main():
    # Initialize Google Drive client
    drive_client = DriveClient()
    drive_client.authenticate()

    # Read tasks from the Excel file
    excel_reader = ExcelReader(drive_client)
    tasks = excel_reader.read_tasks()

    # Generate meeting minutes
    minutes_generator = MinutesGenerator(tasks)
    minutes = minutes_generator.format_minutes()
    minutes_generator.save_minutes(minutes)

if __name__ == "__main__":
    main()