def log_message(message):
    print(f"[LOG] {message}")

def format_string(input_string):
    return input_string.strip().title()

def save_to_file(filename, content):
    with open(filename, 'w') as file:
        file.write(content)

def load_from_file(filename):
    with open(filename, 'r') as file:
        return file.read()