import time
import win32print
import win32ui
import os
from datetime import datetime

BASE_DIR = r"C:\PrinterAgent"
JOB_FILE = BASE_DIR + r"\jobs\job.txt"
LOG_FILE = BASE_DIR + r"\logs\printer.log"

# Auto create folders
os.makedirs(BASE_DIR + r"\jobs", exist_ok=True)
os.makedirs(BASE_DIR + r"\logs", exist_ok=True)

# Auto create job file
if not os.path.exists(JOB_FILE):
    open(JOB_FILE, "w").close()

def log(message):
    ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    entry = f"[{ts}] {message}"
    print(entry)
    with open(LOG_FILE, "a", errors="ignore") as f:
        f.write(entry + "\n")

def get_printer():
    try:
        return win32print.GetDefaultPrinter()
    except:
        return None

def print_raw(printer, text):
    try:
        hPrinter = win32print.OpenPrinter(printer)
        win32print.StartDocPrinter(hPrinter, 1, ("AutoPrint", None, "RAW"))
        win32print.StartPagePrinter(hPrinter)
        win32print.WritePrinter(hPrinter, text.encode("ascii", errors="ignore"))
        win32print.EndPagePrinter(hPrinter)
        win32print.EndDocPrinter(hPrinter)
        win32print.ClosePrinter(hPrinter)
        return True
    except:
        return False

def print_windows(printer, text):
    try:
        hDC = win32ui.CreateDC()
        hDC.CreatePrinterDC(printer)
        hDC.StartDoc("AutoPrint")
        hDC.StartPage()
        hDC.TextOut(100, 100, text)
        hDC.EndPage()
        hDC.EndDoc()
        hDC.DeleteDC()
        return True
    except:
        return False

def print_text(text):
    printer = get_printer()
    if not printer:
        log("ERROR: No printer detected")
        return

    log(f"Using printer: {printer}")

    if print_raw(printer, text):
        log("SUCCESS: Printed using RAW mode")
    elif print_windows(printer, text):
        log("SUCCESS: Printed using Windows mode")
    else:
        log("FAILED: Printer rejected both modes")

def watch_file():
    log("Printer Agent Started")
    last = ""

    while True:
        try:
            with open(JOB_FILE, "r", errors="ignore") as f:
                content = f.read().strip()

            if content and content != last:
                log("New print job detected")
                print_text(content)
                last = content

        except Exception as e:
            log(f"CRITICAL ERROR: {e}")

        time.sleep(2)

if __name__ == "__main__":
    watch_file()
