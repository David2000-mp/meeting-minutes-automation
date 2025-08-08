def format_date(date):
    return date.strftime("%Y-%m-%d")

def format_string(input_string):
    return input_string.strip().title()

def log_message(message):
    print(f"[LOG] {message}")