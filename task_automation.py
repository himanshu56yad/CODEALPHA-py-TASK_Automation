import re
import pandas as pd  # <-- MODIFICATION: Added pandas import
import sys           # <-- MODIFICATION: Added for better error handling

# --- Configuration ---
# Your input file is now an Excel file
INPUT_FILE = "C:/Users/yadav/OneDrive/Desktop/source_text.xlsx"
OUTPUT_FILE = "extracted_emails.txt"
# --- End of Configuration ---

# Regex to find most standard email addresses (your regex is good)
EMAIL_REGEX = r"[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}"

def extract_emails(input_file, output_file):
    """
    Extracts email addresses from an EXCEL file and saves them to output_file.
    """
    print(f"Reading from '{input_file}'...")
    
    # --- MODIFICATION: Replaced the 'open(file)' logic with pandas ---
    try:
        # Use pandas to read the Excel file.
        # This will load the first sheet by default.
        df = pd.read_excel(input_file, engine='openpyxl')
        
    except FileNotFoundError:
        print(f"Error: The file '{input_file}' was not found.")
        return
    except ImportError:
        print("Error: 'pandas' or 'openpyxl' library not found.")
        print("Please install them by running: pip install pandas openpyxl")
        return
    except Exception as e:
        print(f"An error occurred while reading the Excel file: {e}")
        return

    # Use a set to automatically store only unique emails
    found_emails = set()

    # Iterate over every single row
    for index, row in df.iterrows():
        # Iterate over every single item (cell) in that row
        for item in row:
            # We only care if the cell contains a string
            if isinstance(item, str):
                # Find all email matches in this one cell
                matches = re.findall(EMAIL_REGEX, item)
                
                # Add all found emails from this cell to our set
                found_emails.update(matches)
    
    # Convert the set of unique emails back to a list
    emails = list(found_emails)
    # --- End of Modification ---

    if not emails:
        print("No email addresses found.")
        return

    # Sort the list for a clean output file
    emails.sort()
    
    print(f"Found {len(emails)} unique email(s). Saving to '{output_file}'...")
    
    try:
        # Open the output file and write the emails, one per line
        # (This part of your code was already correct)
        with open(output_file, 'w', encoding='utf-8') as f_out:
            for email in emails:
                f_out.write(email + "\n")
                
        print("Done.")

    except Exception as e:
        print(f"An error occurred while writing to the output file: {e}")

# --- Run the script ---
if __name__ == "__main__":
    # Make sure you have a file named "source_text.xlsx"
    # in the same directory as this script.
    extract_emails(INPUT_FILE, OUTPUT_FILE)