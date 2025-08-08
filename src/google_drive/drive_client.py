class DriveClient:
    def __init__(self, credentials):
        self.credentials = credentials
        self.service = None

    def authenticate(self):
        from google.oauth2.service_account import Credentials
        from googleapiclient.discovery import build

        self.service = build('drive', 'v3', credentials=self.credentials)

    def list_files(self):
        results = self.service.files().list(pageSize=10, fields="nextPageToken, files(id, name)").execute()
        items = results.get('files', [])
        return items

    def download_file(self, file_id, destination):
        request = self.service.files().get_media(fileId=file_id)
        with open(destination, 'wb') as fh:
            downloader = MediaIoBaseDownload(fh, request)
            done = False
            while done is False:
                status, done = downloader.next_chunk()