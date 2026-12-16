import configparser

CONFIG_PATH = "config.ini"


def load_config():
    config = configparser.ConfigParser()
    config.read(CONFIG_PATH)
    return {
        "theme": config.get("Settings", "theme", fallback="light"),
        "language": config.get("Settings", "language", fallback="es")
    }


def save_config(config):
    config_parser = configparser.ConfigParser()
    config_parser['Settings'] = {
        "theme": config.get("theme", "light"),
        "language": config.get("language", "es"),
    }
    with open(CONFIG_PATH, 'w') as configfile:
        config_parser.write(configfile)

config = load_config()

def create_default_config():
    if not configparser.ConfigParser().read(CONFIG_PATH):
        default_config = {
            "theme": "system",
            "language": "es"
        }
        save_config(default_config)
