class MinutesGenerator:
    def __init__(self, pending_items):
        self.pending_items = pending_items

    def generate_minutes(self):
        minutes = "Meeting Minutes\n"
        minutes += "=" * 50 + "\n\n"
        minutes += "Pending Items:\n"
        
        for item in self.pending_items:
            minutes += f"- {item}\n"
        
        return minutes.strip()