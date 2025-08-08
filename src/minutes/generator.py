class MinutesGenerator:
    def __init__(self, tasks):
        self.tasks = tasks

    def format_minutes(self):
        formatted_minutes = "Meeting Minutes\n\n"
        for task in self.tasks:
            formatted_minutes += f"- {task}\n"
        return formatted_minutes

    def save_minutes(self, filename):
        with open(filename, 'w') as file:
            file.write(self.format_minutes())