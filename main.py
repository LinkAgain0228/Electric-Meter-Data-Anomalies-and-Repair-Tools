
import sys
from src.ui.main_window import run_ui

if __name__ == "__main__":
    # This allows the program to find the 'src' directory
    sys.path.append('.') 
    run_ui()
