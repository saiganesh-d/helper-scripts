import pandas as pd
import openpyxl
from openpyxl.utils.dataframe import dataframe_to_rows
import os
import shutil
from datetime import datetime

class ExcelSheetMerger:
    def __init__(self, master_file_path):
        """
        Initialize the merger with the master file path
        
        Args:
            master_file_path (str): Path to the master Excel file
        """
        self.master_file_path = master_file_path
        self.backup_created = False
    
    def create_backup(self):
        """Create a backup of the master file before any operations"""
        if not self.backup_created:
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            backup_path = f"{self.master_file_path}.backup_{timestamp}"
            shutil.copy2(self.master_file_path, backup_path)
            print(f"Backup created: {backup_path}")
            self.backup_created = True
    
    def merge_sheets(self, slave_file_path, sheet_name, merge_method='append'):
        """
        Merge a specific sheet from slave file with master file
        
        Args:
            slave_file_path (str): Path to the slave Excel file
            sheet_name (str): Name of the sheet to merge
            merge_method (str): 'append', 'replace', or 'concat'
                - 'append': Add slave data below master data
                - 'replace': Replace master sheet with slave sheet
                - 'concat': Concatenate horizontally (side by side)
        """
        try:
            # Create backup on first run
            self.create_backup()
            
            # Check if files exist
            if not os.path.exists(self.master_file_path):
                raise FileNotFoundError(f"Master file not found: {self.master_file_path}")
            if not os.path.exists(slave_file_path):
                raise FileNotFoundError(f"Slave file not found: {slave_file_path}")
            
            # Read master and slave data
            print(f"Reading master file: {self.master_file_path}")
            try:
                master_df = pd.read_excel(self.master_file_path, sheet_name=sheet_name, engine='openpyxl')
                print(f"Master sheet '{sheet_name}' loaded successfully. Shape: {master_df.shape}")
            except Exception as e:
                print(f"Could not read sheet '{sheet_name}' from master file. Creating new sheet.")
                master_df = pd.DataFrame()
            
            print(f"Reading slave file: {slave_file_path}")
            try:
                slave_df = pd.read_excel(slave_file_path, sheet_name=sheet_name, engine='openpyxl')
                print(f"Slave sheet '{sheet_name}' loaded successfully. Shape: {slave_df.shape}")
            except Exception as e:
                raise Exception(f"Could not read sheet '{sheet_name}' from slave file: {str(e)}")
            
            # Merge data based on method
            if merge_method == 'replace':
                merged_df = slave_df.copy()
                print("Using replace method - slave data will replace master data")
            elif merge_method == 'concat':
                merged_df = pd.concat([master_df, slave_df], axis=1, ignore_index=False)
                print("Using concat method - data merged horizontally")
            else:  # append (default)
                merged_df = pd.concat([master_df, slave_df], axis=0, ignore_index=True)
                print("Using append method - slave data appended below master data")
            
            print(f"Merged data shape: {merged_df.shape}")
            
            # Write back to master file
            self._write_to_master(merged_df, sheet_name)
            
            print(f"Successfully merged sheet '{sheet_name}' from {slave_file_path}")
            return True
            
        except Exception as e:
            print(f"Error merging sheets: {str(e)}")
            return False
    
    def _write_to_master(self, merged_df, sheet_name):
        """
        Write the merged dataframe back to the master file
        
        Args:
            merged_df (pd.DataFrame): The merged data
            sheet_name (str): Name of the sheet to write to
        """
        # Load the existing workbook
        try:
            workbook = openpyxl.load_workbook(self.master_file_path)
        except Exception as e:
            print(f"Could not load existing workbook, creating new one: {str(e)}")
            workbook = openpyxl.Workbook()
            # Remove default sheet if it exists
            if 'Sheet' in workbook.sheetnames:
                workbook.remove(workbook['Sheet'])
        
        # Remove the existing sheet if it exists
        if sheet_name in workbook.sheetnames:
            workbook.remove(workbook[sheet_name])
            print(f"Removed existing sheet '{sheet_name}'")
        
        # Create new sheet
        worksheet = workbook.create_sheet(sheet_name)
        
        # Write dataframe to worksheet
        for r in dataframe_to_rows(merged_df, index=False, header=True):
            worksheet.append(r)
        
        # Save the workbook
        workbook.save(self.master_file_path)
        workbook.close()
        print(f"Data written to sheet '{sheet_name}' in master file")
    
    def merge_multiple_sheets(self, slave_file_path, sheet_names, merge_method='append'):
        """
        Merge multiple sheets from a slave file
        
        Args:
            slave_file_path (str): Path to the slave Excel file
            sheet_names (list): List of sheet names to merge
            merge_method (str): Method to use for merging
        """
        results = {}
        for sheet_name in sheet_names:
            print(f"\n--- Processing sheet: {sheet_name} ---")
            success = self.merge_sheets(slave_file_path, sheet_name, merge_method)
            results[sheet_name] = success
        
        return results
    
    def get_sheet_names(self, file_path):
        """Get all sheet names from an Excel file"""
        try:
            workbook = openpyxl.load_workbook(file_path, read_only=True)
            sheet_names = workbook.sheetnames
            workbook.close()
            return sheet_names
        except Exception as e:
            print(f"Error reading sheet names from {file_path}: {str(e)}")
            return []


def main():
    """
    Example usage of the ExcelSheetMerger
    """
    # Configuration
    master_file = "mastercopy-1.xlsx"
    slave_files = ["slave_copy1.xlsx", "slave_copy2.xlsx"]  # Add more as needed
    
    # Initialize merger
    merger = ExcelSheetMerger(master_file)
    
    # Example 1: Merge specific sheet from each slave file
    sheet_to_merge = "Sheet1"  # Change this to your target sheet name
    merge_method = "append"    # Options: 'append', 'replace', 'concat'
    
    for slave_file in slave_files:
        if os.path.exists(slave_file):
            print(f"\n{'='*50}")
            print(f"Processing slave file: {slave_file}")
            print(f"{'='*50}")
            
            success = merger.merge_sheets(slave_file, sheet_to_merge, merge_method)
            
            if success:
                print(f"✓ Successfully processed {slave_file}")
            else:
                print(f"✗ Failed to process {slave_file}")
        else:
            print(f"⚠ Slave file not found: {slave_file}")
    
    # Example 2: Merge all sheets from a single slave file
    # if os.path.exists("slave_copy1.xlsx"):
    #     sheet_names = merger.get_sheet_names("slave_copy1.xlsx")
    #     print(f"Available sheets: {sheet_names}")
    #     results = merger.merge_multiple_sheets("slave_copy1.xlsx", sheet_names, "append")
    #     print(f"Results: {results}")


if __name__ == "__main__":
    main()


# Alternative simple function for quick usage
def quick_merge(master_file, slave_file, sheet_name, method='append'):
    """
    Quick function to merge a single sheet
    
    Args:
        master_file (str): Path to master Excel file
        slave_file (str): Path to slave Excel file  
        sheet_name (str): Name of sheet to merge
        method (str): 'append', 'replace', or 'concat'
    
    Returns:
        bool: Success status
    """
    merger = ExcelSheetMerger(master_file)
    return merger.merge_sheets(slave_file, sheet_name, method)


# Example usage:
# success = quick_merge("mastercopy-1.xlsx", "slave_copy1.xlsx", "Sheet1", "append")
