#!/usr/bin/env python3
from ny_dos_scraper import NYDOSScraper
import os

def main():
    scraper = NYDOSScraper()
    
    print("\n--- NY DOS Entity Information Scraper ---")
    print("This script will help you retrieve entity information from the NY Department of State.")
    print("Please make sure 'ny_dos_scraper.py' is in the same directory as this script.")

    # Get Excel file path from user
    excel_file_path = input("\nEnter the full path to your Excel file (e.g., /home/user/data/customers.xlsx): ")
    while not os.path.exists(excel_file_path):
        print("Error: File not found. Please check the path and try again.")
        excel_file_path = input("Enter the full path to your Excel file: ")

    # Get legal name column from user
    legal_name_column = input("Enter the exact name of the column containing legal names: ")

    # Define output file path
    output_file_path = "dos_search_results.xlsx"

    print(f"\nStarting to process Excel file: {excel_file_path}")
    print(f"Using column for legal names: {legal_name_column}")
    print(f"Results will be saved to: {output_file_path}")

    try:
        results_df = scraper.process_excel_file(
            excel_file_path=excel_file_path,
            legal_name_column=legal_name_column,
            output_file_path=output_file_path
        )
        print("\nProcessing complete!")
        print(f"Total entities processed: {len(results_df)}")
        print(f"Entities found: {len(results_df[results_df['Search_Status'] == 'Found'])}")
        print(f"Entities not found: {len(results_df[results_df['Search_Status'] == 'Not found'])}")
        print(f"Results saved to {output_file_path}")
    except ValueError as e:
        print(f"Error: {e}")
        print(f"Please ensure the column name '{legal_name_column}' is correct and exists in your Excel file.")
    except Exception as e:
        print(f"An unexpected error occurred: {e}")

if __name__ == "__main__":
    main()

