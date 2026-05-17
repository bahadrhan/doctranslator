import logging
import os
import sys

class LoggerWriter:
    """
    Helper class to redirect sys.stdout and sys.stderr to logging.
    """
    def __init__(self, level):
        self.level = level

    def write(self, message):
        message = message.strip()
        if message:
            self.level(message)

    def flush(self):
        pass

class TranslationLogger:
    def __init__(self, output_folder):
        self.output_folder = output_folder
        self.logs_dir = os.path.join(self.output_folder, "logs")
        os.makedirs(self.logs_dir, exist_ok=True)
        self.log_file = os.path.join(self.logs_dir, "translation_debug.log")
        self.configure_logger()

        sys.stdout = LoggerWriter(logging.info)
        sys.stderr = LoggerWriter(logging.error)

    def configure_logger(self):
        for handler in logging.root.handlers[:]:
            logging.root.removeHandler(handler)

        logging.basicConfig(
            filename=self.log_file,
            level=logging.DEBUG,
            format="%(asctime)s [%(levelname)s] %(message)s"
        )
        logging.info(f"Logging initialized at {self.log_file}")

    def set_output_folder(self, new_output_folder):
        """
        Optional method to reconfigure the logger for a new output folder.
        """
        self.output_folder = new_output_folder
        self.logs_dir = os.path.join(self.output_folder, "logs")
        os.makedirs(self.logs_dir, exist_ok=True)
        self.log_file = os.path.join(self.logs_dir, "translation_debug.log")
        self.configure_logger()
