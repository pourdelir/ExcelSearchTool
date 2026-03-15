import os
import pandas as pd
from openpyxl import load_workbook

#Class of  ANSI color codes for terminal output 
class bcolors:
    HEADER = '\033[95m'
    OKBLUE = '\033[94m'
    OKCYAN = '\033[96m'
    OKGREEN = '\033[92m'
    WARNING = '\033[93m'
    FAIL = '\033[91m'
    ENDC = '\033[0m'
    BOLD = '\033[1m'
    UNDERLINE = '\033[4m'


def get_folder_path():
    """
    Asks the user for a local folder path and validates it.
    """
    while True:
        path = input("Please enter the folder path containing Excel files: ").strip()
        # Remove quotes if user dragged and dropped the folder
        path = path.replace('"', '').replace("'", "")
        
        if os.path.isdir(path):
            return path
        else:
            print(bcolors.FAIL + f"Error: The path '{path}' is not a valid directory. Please try again." + bcolors.ENDC)
            
def get_search_parameters():
    """
    Asks the user for the search string, match mode, and case sensitivity.
    """
    print("\n--- Search Parameters ---")
    search_string = input("Enter the value to search for: ")
    
    print("\nSelect Match Mode:")
    print("1. Contains (Default)")
    print("2. Starts with")
    mode_choice = input("Enter choice (1 or 2): ").strip()
    
    # Default to 'contains' if input is invalid
    match_mode = 'starts_with' if mode_choice == '2' else 'contains'
    
    case_choice = input("Case sensitive? (y/n): ").strip().lower()
    case_sensitive = True if case_choice == 'y' else False
    
    return search_string, match_mode, case_sensitive

def check_cell_value(cell_value, search_string, match_mode, case_sensitive):
    """
    Checks if a cell's value matches the search criteria.
    """
    # Skip None or empty values
    if cell_value is None:
        return False
    
    # Convert to string for comparison
    cell_str = str(cell_value)
    search_str = str(search_string)
    
    if not case_sensitive:
        cell_str = cell_str.lower()
        search_str = search_str.lower()
        
    if match_mode == 'starts_with':
        return cell_str.startswith(search_str)
    else: # contains
        return search_str in cell_str

def search_in_excel_files(folder_path, search_string, match_mode, case_sensitive):
    """
    Iterates through all Excel files in the folder and searches cell by cell.
    Returns a list of dictionaries containing the results.
    """
    results = []
    excel_extensions = ('.xlsx', '.xlsm', '.xls')
    
    print(bcolors.OKCYAN + f"\nScanning folder: {folder_path} ..." + bcolors.ENDC)
    
    # Walk through the directory
    for root, dirs, files in os.walk(folder_path):
        for file in files:
            if file.endswith(excel_extensions):
                file_path = os.path.join(root, file)
                print(f"Processing: {file}")
                
                try:
                    # read_only=True is faster for large files and prevents editing locks
                    wb = load_workbook(filename=file_path, read_only=True, data_only=True)
                    
                    for sheet_name in wb.sheetnames:
                        sheet = wb[sheet_name]
                        
                        # Iterate through rows and columns
                        for row in sheet.iter_rows():
                            for cell in row:
                                if check_cell_value(cell.value, search_string, match_mode, case_sensitive):
                                    results.append({
                                        'File Name': file,
                                        'Sheet Name': sheet_name,
                                        'Location': cell.coordinate,
                                        'Found Value': str(cell.value)
                                    })
                    wb.close()
                    
                except Exception as e:
                    print(f"Error reading {file}: {e}")
                    
    return results

def save_results_to_excel(results_df):
    """
    Asks the user if they want to save results and saves them if yes.
    """
    if results_df.empty:
        print(bcolors.WARNING + "\nNo matches found. So the results file will not be created." + bcolors.ENDC)
        return

    print("\nSearch completed.")
    save = input("Do you want to save the results to an Excel file? (y/n): ").strip().lower()
    
    if save == 'y':
        output_name = "search_results.xlsx"
        try:
            results_df.to_excel(output_name, index=False)
            print(bcolors.OKGREENf + "Results successfully saved to: {os.path.abspath(output_name)}"+ bcolors.ENDC)
        except Exception as e:
            print(bcolors.FAIL + f"Error saving file: {e}" + bcolors.ENDC)
    else:
        print(bcolors.BOLD+ results_df.to_string(index=False) + bcolors.ENDC)
        print(bcolors.WARNING + "Results not saved." + bcolors.ENDC)
        print(bcolors.OKBLUE + "\n" + "-- End-- " + bcolors.ENDC)

def main():
    os.system('cls' if os.name == 'nt' else 'clear')  # Clear terminal for better readability (Linux and Windows compatible)

    print(bcolors.OKCYAN + "### Excel File Search Tool ###" + bcolors.ENDC)
    print(bcolors.OKGREEN + "This tool allows you to search for specific values across multiple Excel files in a folder.\n")
    print(bcolors.ENDC)
    
    # 1. Get folder address from user
    target_folder = get_folder_path()
    
    # 2. Get search parameters
    s_str, s_mode, s_case = get_search_parameters()
    
    # 3 & 4. Open files and search
    search_results = search_in_excel_files(target_folder, s_str, s_mode, s_case)
    
    # 5. Convert to DataFrame
    df_results = pd.DataFrame(search_results)
    
    # Display preview of results
    if not df_results.empty:
        print(f"\nFound {len(df_results)} matches.")
        print("\nPreview of results:")
        print(df_results.head(10).to_string(index=False))
    else:
        print(bcolors.WARNING + "\nNo matches found!" + bcolors.ENDC)
        
    # 6. Allow saving
    save_results_to_excel(df_results)

if __name__ == "__main__":
    main()