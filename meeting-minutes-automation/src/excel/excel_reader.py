class ExcelReader:
    def __init__(self, file_path):
        self.file_path = file_path

    def read_pending_items(self):
        import pandas as pd
        
        # Read the Excel file
        df = pd.read_excel(self.file_path)

        # Assuming the pending items are in a column named 'Pending Items'
        pending_items = df['Pending Items'].dropna().tolist()
        return pending_items