#!/usr/bin/env python3
"""
New York Department of State Entity Information Scraper

This script searches the NY DOS Public Inquiry database for business entities
and extracts DOS ID, entity name, and next statement due date information.
"""

import requests
import pandas as pd
import time
from bs4 import BeautifulSoup
import re
from urllib.parse import urljoin
import logging

# Set up logging
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)

class NYDOSScraper:
    def __init__(self):
        self.base_url = "https://apps.dos.ny.gov/publicInquiry/"
        self.session = requests.Session()
        self.session.headers.update({
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/91.0.4472.124 Safari/537.36'
        })
    
    def search_entity(self, entity_name):
        """
        Search for an entity by name and return the search results.
        
        Args:
            entity_name (str): The legal name of the entity to search for
            
        Returns:
            dict: Dictionary containing entity information or None if not found
        """
        try:
            logger.info(f"Searching for entity: {entity_name}")
            
            # Prepare search data
            search_data = {
                'searchBy': 'EntityName',
                'entityName': entity_name.strip(),
                'entityType': 'AllStatuses',
                'searchFunctionality': 'BaseWord',
                'corporation': 'on',
                'limitedLiabilityCompany': 'on',
                'limitedPartnership': 'on',
                'limitedLiabilityPartnership': 'on'
            }
            
            # Submit search request
            search_url = urljoin(self.base_url, "EntityListDisplay")
            response = self.session.post(search_url, data=search_data)
            response.raise_for_status()
            
            # Parse the response
            soup = BeautifulSoup(response.content, 'html.parser')
            
            # Check if results were found
            if "No business entities were found" in response.text:
                logger.warning(f"No entities found for: {entity_name}")
                return None
            
            # Look for the results table
            table = soup.find('table')
            if not table:
                logger.warning(f"No results table found for: {entity_name}")
                return None
            
            # Extract entity information from the first row (most relevant match)
            rows = table.find_all('tr')[1:]  # Skip header row
            if not rows:
                logger.warning(f"No data rows found for: {entity_name}")
                return None
            
            # Parse the first result
            first_row = rows[0]
            cells = first_row.find_all('td')
            
            if len(cells) >= 6:
                entity_info = {
                    'entity_name': cells[0].get_text(strip=True),
                    'dos_id': cells[1].get_text(strip=True),
                    'status': cells[2].get_text(strip=True),
                    'entity_type': cells[3].get_text(strip=True),
                    'formation_date': cells[4].get_text(strip=True),
                    'county': cells[5].get_text(strip=True),
                    'next_statement_due_date': self._get_next_statement_due_date(cells[1].get_text(strip=True))
                }
                
                logger.info(f"Found entity: {entity_info['entity_name']} (DOS ID: {entity_info['dos_id']})")
                return entity_info
            else:
                logger.warning(f"Unexpected table structure for: {entity_name}")
                return None
                
        except requests.RequestException as e:
            logger.error(f"Request error while searching for {entity_name}: {e}")
            return None
        except Exception as e:
            logger.error(f"Unexpected error while searching for {entity_name}: {e}")
            return None
    
    def _get_next_statement_due_date(self, dos_id):
        """
        Calculate the next statement due date based on DOS ID and formation date.
        This is a simplified calculation - in reality, this would require
        accessing additional entity details or biennial statement information.
        
        Args:
            dos_id (str): The DOS ID of the entity
            
        Returns:
            str: Next statement due date or "Unknown"
        """
        # This is a placeholder implementation
        # In a real scenario, you would need to access additional pages
        # or API endpoints to get the actual next statement due date
        return "Unknown - Requires additional lookup"
    
    def process_excel_file(self, excel_file_path, legal_name_column, output_file_path=None):
        """
        Process an Excel file containing legal names and retrieve entity information.
        
        Args:
            excel_file_path (str): Path to the Excel file
            legal_name_column (str): Name of the column containing legal names
            output_file_path (str): Path for the output Excel file (optional)
            
        Returns:
            pd.DataFrame: DataFrame with entity information
        """
        try:
            # Read the Excel file
            df = pd.read_excel(excel_file_path)
            
            if legal_name_column not in df.columns:
                raise ValueError(f"Column '{legal_name_column}' not found in Excel file")
            
            # Initialize result columns
            df['DOS_ID'] = ''
            df['Entity_Name_Found'] = ''
            df['Status'] = ''
            df['Entity_Type'] = ''
            df['Formation_Date'] = ''
            df['County'] = ''
            df['Next_Statement_Due_Date'] = ''
            df['Search_Status'] = ''
            
            # Process each legal name
            for index, row in df.iterrows():
                legal_name = str(row[legal_name_column]).strip()
                
                if pd.isna(legal_name) or legal_name == '' or legal_name.lower() == 'nan':
                    df.at[index, 'Search_Status'] = 'Empty legal name'
                    continue
                
                logger.info(f"Processing {index + 1}/{len(df)}: {legal_name}")
                
                # Search for the entity
                entity_info = self.search_entity(legal_name)
                
                if entity_info:
                    df.at[index, 'DOS_ID'] = entity_info['dos_id']
                    df.at[index, 'Entity_Name_Found'] = entity_info['entity_name']
                    df.at[index, 'Status'] = entity_info['status']
                    df.at[index, 'Entity_Type'] = entity_info['entity_type']
                    df.at[index, 'Formation_Date'] = entity_info['formation_date']
                    df.at[index, 'County'] = entity_info['county']
                    df.at[index, 'Next_Statement_Due_Date'] = entity_info['next_statement_due_date']
                    df.at[index, 'Search_Status'] = 'Found'
                else:
                    df.at[index, 'Search_Status'] = 'Not found'
                
                # Add delay to be respectful to the server
                time.sleep(1)
            
            # Save results
            if output_file_path:
                df.to_excel(output_file_path, index=False)
                logger.info(f"Results saved to: {output_file_path}")
            
            return df
            
        except Exception as e:
            logger.error(f"Error processing Excel file: {e}")
            raise

def main():
    """
    Example usage of the NYDOSScraper
    """
    scraper = NYDOSScraper()
    
    # Test with a single entity
    test_entity = "MAPLE PRO INC"
    result = scraper.search_entity(test_entity)
    
    if result:
        print(f"Found entity information:")
        for key, value in result.items():
            print(f"  {key}: {value}")
    else:
        print(f"No information found for: {test_entity}")

if __name__ == "__main__":
    main()

