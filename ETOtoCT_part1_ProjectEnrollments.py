"""
ETO to ClientTrack Program Enrollment Reconciliation Script
============================================================

Purpose: Reconcile ETO Project Enrollments with ClientTrack Program Enrollments
         for Fiscal Year 2026 and generate action items for Power Automate flow.

Author: Generated based on IRC NJ requirements
Date: January 2026
"""

import re
import pandas as pd
from pathlib import Path
from datetime import datetime
from dateutil.relativedelta import relativedelta
import warnings
import sys
from typing import Tuple, List, Dict, Optional

warnings.filterwarnings('ignore', category=UserWarning)

# ============================================================================
# CONFIGURATION / CONSTANTS
# ============================================================================

# Fiscal Year Definition
FY26_START = pd.Timestamp('2025-10-01')
FY26_END = pd.Timestamp('2026-09-30')

# Gap threshold for enrollment consolidation (days)
ENROLLMENT_GAP_THRESHOLD = 30


def enrollment_overlaps_fy26(enroll_date: pd.Timestamp, exit_date: pd.Timestamp) -> bool:
    """
    Check if an enrollment has at least one day overlapping with FY26.
    
    Args:
        enroll_date: Enrollment start date
        exit_date: Enrollment exit date (can be NaT for open enrollments)
    
    Returns:
        True if enrollment overlaps with FY26, False otherwise
    """
    # Convert NaT to far future for comparison
    exit_compare = exit_date if pd.notna(exit_date) else pd.Timestamp('2099-12-31')
    
    # Check overlap: enrollment starts before FY26 ends AND enrollment ends after FY26 starts
    return enroll_date <= FY26_END and exit_compare >= FY26_START

# Date validation ranges
MIN_VALID_DATE = pd.Timestamp('1990-01-01')
MAX_VALID_DATE = pd.Timestamp('2030-12-31')

# Output folder - will be created if doesn't exist
OUTPUT_FOLDER = r'C:\Users\calebhu\Box\NJ Data Analysis\IRC NJ Data Infrastructure\ETO to CT ELT Pipeline\Output'

# File paths configuration
FILE_CONFIGS = {
    'key': {
        'path': r'C:\Users\calebhu\Box\NJ Data Analysis\IRC NJ Data Infrastructure\Client Key ETO and CT\KEY ETO Pariticipant ID to ClientTrack Client ID for Local Identifier.xlsx',
        'sheet': 'Key',
        'type': 'specific'
    },
    'ct_enrollments': {
        'path': r'C:\Users\calebhu\Box\NJ Data Analysis\IRC NJ Data Infrastructure\ClientTrack Questions Reports DROP folder\DROP HERE ClientTrack 5 YEARSSSSSS of CT program enrollments',
        'sheet': 'Table1',
        'type': 'most_recent'
    },
    'wfd': {
        'path': r'C:\Users\calebhu\Box\NJ Data Analysis\IRC NJ Data Infrastructure\ETO reports to BOX scheduled or not DROP folder\WFD Active Client Report Scheduled Drop from ETO_4 yearssss',
        'sheet': 'Detail Report - Workforce',
        'type': 'most_recent'
    },
    'safety_wellness': {
        'path': r'C:\Users\calebhu\Box\NJ Data Analysis\IRC NJ Data Infrastructure\ETO reports to BOX scheduled or not DROP folder\Safety and Wellness Active Client_4 yearssss',
        'sheet': 'Detail Report',
        'type': 'most_recent'
    },
    'adult_ed': {
        'path': r'C:\Users\calebhu\Box\NJ Data Analysis\IRC NJ Data Infrastructure\ETO reports to BOX scheduled or not DROP folder\Education Active Client Report_drop from ETO_4 Yearssss',
        'sheet': 'Detail Report',
        'type': 'most_recent'
    },
    'youth': {
        'path': r'C:\Users\calebhu\Box\NJ Data Analysis\IRC NJ Data Infrastructure\ETO reports to BOX scheduled or not DROP folder\Youth Active Client Report_4 yearsssss',
        'sheet': 'Detail Report',
        'type': 'most_recent'
    },
    'fincap': {
        'path': r'C:\Users\calebhu\Box\NJ Data Analysis\IRC NJ Data Infrastructure\ETO reports to BOX scheduled or not DROP folder\Financial Capability Report_Start Date 10.1.2021',
        'sheet': 'Client Project Details',
        'type': 'most_recent'
    },
    'equivalencies': {
        'path': r'C:\Users\calebhu\Box\NJ Data Analysis\IRC NJ Data Infrastructure\Core Demographic Data ETO and CT_Includes Equivalencies.xlsx',
        'sheet': 'ETO to CT Project Equiv',
        'type': 'specific'
    },
    'ct_exemptions': {
        'path': r'C:\Users\calebhu\Box\NJ Data Analysis\IRC NJ Data Infrastructure\ClientTrack Questions Reports DROP folder\DROP HERE ClientTrack Employment Exemptions NJ ALL TIME EVER',
        'sheet': None,  # Will auto-detect first sheet
        'type': 'most_recent'
    },
    'ct_all_participants': {
        'path': r'C:\Users\calebhu\Box\NJ Data Analysis\IRC NJ Data Infrastructure\ClientTrack Questions Reports DROP folder\DROP HERE ClientTrack All CT created clients EVER client id and fam ID',
        'sheet': None,  # Will auto-detect first sheet
        'type': 'most_recent'
    }
}

# Column name standardization mapping
COLUMN_STANDARDIZATION = {
    'participant site identifier': 'Participant_Site_Identifier',
    'participant_site_identifier': 'Participant_Site_Identifier',
    'participant id': 'Participant_Site_Identifier',
    'client id': 'Client_ID',
    'client_id': 'Client_ID',
    'funding source': 'Funding_Source',
    'funding stream': 'Funding_Source',
    'funding_source': 'Funding_Source',
    'funding_stream': 'Funding_Source',
    'secondary funding stream': 'Secondary_Funding_Stream',
    'project start date': 'Project_Start_Date',
    'project end date': 'Project_End_Date',
    'project name': 'Project_Name',
    'response id': 'Response_ID',
    'enroll date': 'Enroll_Date',
    'exit date': 'Exit_Date',
    'program': 'Program',
    'enrollid': 'EnrollID',
    'name': 'Name',
    'alien number': 'Alien_Number',
    # Exemption-related columns
    'employment exemption id': 'Employment_Exemption_ID',
    'exemption start date': 'Exemption_Start_Date',
    'exemption expiration date': 'Exemption_Expiration_Date',
    'exemption reason': 'Exemption_Reason',
    'exemption status': 'Exemption_Status',
    'exemption completed by': 'Exemption_Completed_By',
    'exemption requested from the tanf office?': 'Exemption_Requested_From_TANF',
    'other exemption reason': 'Other_Exemption_Reason',
    'related program': 'Related_Program',
    'comments': 'Comments',
    'affirmation': 'Affirmation',
    'agency': 'Agency',
    'client name': 'Client_Name',
    # Exit/End reason columns
    'exit reason': 'Exit_Reason',
    'other exit reason': 'Exit_Reason_Other',
    'project end reason': 'Project_End_Reason',
    'project end reason - other': 'Project_End_Reason___Other',
    # Exit reason mapping columns
    'eto project name': 'ETO_Project_Name',
    'eto project end reason': 'ETO_Project_End_Reason',
    'ct program name': 'CT_Program_Name',
    'ct exit reason': 'CT_Exit_Reason',
    # Date of ORR Eligibility
    'date of orr eligibility': 'Date_of_ORR_Eligibility',
    # Funding filter columns (in equivalencies table)
    'funding source matters?': 'Funding_Source_Matters',
    'funding source = should be in clienttrack': 'Required_Funding_Sources',
    # Family enrollment columns (in equivalencies table)
    'family or individual': 'Family_Or_Individual',
    'head of the enrollment': 'Head_Of_Enrollment',
    # Family structure columns (in ALL CT Participants file)
    'familyacct': 'FamilyAcct',
    'family member count': 'Family_Member_Count',
    'relationship to principal applicant': 'Relationship_To_Principal_Applicant'
}

# ============================================================================
# LOGGING SETUP
# ============================================================================

class Logger:
    """Custom logger for both console and file output"""
    
    def __init__(self, log_file):
        self.log_file = log_file
        self.console = True
        
    def log(self, message, level="INFO"):
        """Log message to both console and file"""
        timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        log_message = f"[{timestamp}] [{level}] {message}"
        
        if self.console:
            print(log_message)
        
        with open(self.log_file, 'a', encoding='utf-8') as f:
            f.write(log_message + '\n')
    
    def info(self, message):
        self.log(message, "INFO")
    
    def warning(self, message):
        self.log(message, "WARNING")
    
    def error(self, message):
        self.log(message, "ERROR")
    
    def section(self, message):
        """Log a section header"""
        separator = "=" * 80
        self.log(separator, "INFO")
        self.log(message, "INFO")
        self.log(separator, "INFO")

# ============================================================================
# FILE ERROR POPUP
# ============================================================================

def show_file_error_popup(file_key: str, folder_path: str, error_msg: str, critical: bool = False) -> bool:
    """
    Show a Windows pop-up dialog when a source file fails to load.
    Gives the user the choice to continue the run or abort.

    Args:
        file_key:    Short name of the file that failed (e.g. 'adult_ed')
        folder_path: The folder path that was searched
        error_msg:   The error message from the exception
        critical:    If True, the message warns that continuing will likely fail

    Returns:
        True  = user chose to continue
        False = user chose to abort
    """
    try:
        import tkinter as tk
        from tkinter import messagebox

        root = tk.Tk()
        root.withdraw()          # Hide the blank root window
        root.attributes('-topmost', True)  # Bring dialog to front

        if critical:
            title = f"⛔ CRITICAL File Load Failure — {file_key}"
            message = (
                f"A CRITICAL source file failed to load and the reconciliation\n"
                f"cannot complete without it.\n\n"
                f"File: {file_key}\n"
                f"Folder: {folder_path}\n\n"
                f"Error: {error_msg}\n\n"
                f"Click OK to abort, or Cancel to attempt to continue anyway\n"
                f"(continuing will likely cause the run to fail)."
            )
        else:
            title = f"⚠️ File Load Failure — {file_key}"
            message = (
                f"A source file failed to load. The reconciliation can\n"
                f"continue without it, but results will be incomplete.\n\n"
                f"File: {file_key}\n"
                f"Folder: {folder_path}\n\n"
                f"Error: {error_msg}\n\n"
                f"Click OK to abort the run, or Cancel to continue without this file."
            )

        # askokcancel: OK = first button, Cancel = second button
        # We map: OK → abort, Cancel → continue
        user_wants_abort = messagebox.askokcancel(title, message)
        root.destroy()
        return not user_wants_abort  # True = continue, False = abort

    except Exception:
        # If tkinter isn't available, default to continuing (don't crash)
        print(f"\n[POPUP FAILED] File load error for '{file_key}': {error_msg}")
        print("Continuing without popup — check log for details.")
        return True  # continue


# ============================================================================
# FAMILY IDENTIFICATION AND VALIDATION FUNCTIONS
# ============================================================================

def build_family_structure(ct_all_participants_df: pd.DataFrame, logger: Logger) -> Dict:
    """
    Build family structure from ALL ClientTrack Participants data.
    
    Args:
        ct_all_participants_df: DataFrame with all CT participant data
        logger: Logger instance
    
    Returns:
        Dictionary with family structure information:
        {
            'families': {family_acct: [list of client_ids]},
            'client_to_family': {client_id: family_acct},
            'family_details': {family_acct: {pa_client_id, member_count, members_info}},
            'errors': [list of error dicts]
        }
    """
    logger.info("Building family structure from ALL CT Participants data...")
    
    families = {}
    client_to_family = {}
    family_details = {}
    errors = []
    
    # PASS 1: Group by FamilyAcct (treat null FamilyAcct as individual)
    for _, row in ct_all_participants_df.iterrows():
        client_id = row.get('Client_ID')
        family_acct = row.get('FamilyAcct')
        
        if pd.isna(client_id):
            continue
        
        # Treat blank/null FamilyAcct as individual (family of 1)
        if pd.isna(family_acct):
            family_acct = f"INDIVIDUAL_{client_id}"
        else:
            # Convert to string to ensure consistent type
            family_acct = str(family_acct)
        
        # Add to family mapping
        if family_acct not in families:
            families[family_acct] = []
        
        families[family_acct].append(client_id)
        client_to_family[client_id] = family_acct
    
    # PASS 2: CT assigns a FamilyAcct to every client, even solo clients.
    # A 'real' family requires more than one member. Reassign any single-member
    # FamilyAcct group to an INDIVIDUAL_ sentinel so downstream logic treats
    # them correctly as individuals.
    single_member_count = 0
    for family_acct, client_ids in list(families.items()):
        if len(client_ids) == 1 and not str(family_acct).startswith('INDIVIDUAL_'):
            client_id = client_ids[0]
            new_key = f"INDIVIDUAL_{client_id}"
            families[new_key] = client_ids
            del families[family_acct]
            client_to_family[client_id] = new_key
            single_member_count += 1
    
    real_family_count = sum(1 for f in families.keys() if not str(f).startswith('INDIVIDUAL_'))
    individual_count = sum(1 for f in families.keys() if str(f).startswith('INDIVIDUAL_'))
    logger.info(f"  Found {len(families):,} FamilyAcct groups total")
    logger.info(f"  Real families (2+ members): {real_family_count:,}")
    logger.info(f"  Individual clients (solo FamilyAcct): {individual_count:,} ({single_member_count:,} reassigned from single-member groups)")
    
    # Build family details and validate
    for family_acct, client_ids in families.items():
        # Skip individuals
        if str(family_acct).startswith('INDIVIDUAL_'):
            continue
        
        # Get all family members' data
        family_members = ct_all_participants_df[
            ct_all_participants_df['Client_ID'].isin(client_ids)
        ].copy()
        
        # Find Principal Applicant
        pas = family_members[
            family_members['Relationship_To_Principal_Applicant'].astype(str).str.strip().str.lower() == 'principal applicant'
        ]
        
        pa_client_id = None
        pa_info = None
        
        if len(pas) == 0:
            # No PA found - error
            errors.append({
                'Error_Type': 'Family - No Principal Applicant',
                'Error_Severity': 'High',
                'FamilyAcct': family_acct,
                'Family_Member_Count': len(client_ids),
                'Family_Members': ', '.join([str(c) for c in client_ids]),
                'Error_Description': f'Family {family_acct} has no Principal Applicant. Cannot create family enrollments.',
                'Suggested_Resolution': 'Review family structure in ClientTrack and designate a Principal Applicant'
            })
        elif len(pas) > 1:
            # Multiple PAs - error
            pa_ids = pas['Client_ID'].tolist()
            errors.append({
                'Error_Type': 'Family - Multiple Principal Applicants',
                'Error_Severity': 'High',
                'FamilyAcct': family_acct,
                'Family_Member_Count': len(client_ids),
                'Family_Members': ', '.join([str(c) for c in client_ids]),
                'Principal_Applicants_Found': ', '.join([str(p) for p in pa_ids]),
                'Error_Description': f'Family {family_acct} has {len(pas)} Principal Applicants. Only one PA allowed per family.',
                'Suggested_Resolution': 'Review family structure in ClientTrack and designate only one Principal Applicant'
            })
        else:
            # Exactly one PA - good
            pa_client_id = pas.iloc[0]['Client_ID']
            pa_info = {
                'Client_ID': pa_client_id,
                'Name': get_client_name(pas.iloc[0]),
                'Date_of_ORR_Eligibility': pas.iloc[0].get('Date_of_ORR_Eligibility')
            }
        
        # Build member info
        members_info = []
        for _, member in family_members.iterrows():
            members_info.append({
                'Client_ID': member['Client_ID'],
                'Name': get_client_name(member),
                'Relationship': member.get('Relationship_To_Principal_Applicant'),
                'Date_of_ORR_Eligibility': member.get('Date_of_ORR_Eligibility')
            })
        
        family_details[family_acct] = {
            'pa_client_id': pa_client_id,
            'pa_info': pa_info,
            'member_count': len(client_ids),
            'members': client_ids,
            'members_info': members_info
        }
    
    logger.info(f"  Families validated: {len(family_details):,}")
    logger.info(f"  Family validation errors: {len(errors):,}")
    
    return {
        'families': families,
        'client_to_family': client_to_family,
        'family_details': family_details,
        'errors': errors
    }


def get_family_for_client(client_id: str, family_structure: Dict) -> Optional[str]:
    """Get FamilyAcct for a client."""
    return family_structure['client_to_family'].get(client_id)


def get_family_members(family_acct: str, family_structure: Dict) -> List[str]:
    """Get list of client IDs in a family."""
    if family_acct and family_acct in family_structure['families']:
        return family_structure['families'][family_acct]
    return []


def get_principal_applicant(family_acct: str, family_structure: Dict) -> Optional[str]:
    """Get Principal Applicant client ID for a family."""
    if family_acct and family_acct in family_structure['family_details']:
        return family_structure['family_details'][family_acct]['pa_client_id']
    return None


def is_individual_enrollment(family_acct: str) -> bool:
    """Check if this is an individual (not a family)."""
    return family_acct is None or str(family_acct).startswith('INDIVIDUAL_')


def validate_family_members_in_key(family_acct: str, family_structure: Dict, key_df: pd.DataFrame) -> Dict:
    """
    Check if all family members are in the Key file.
    
    Returns:
        Dict with validation results: {
            'all_in_key': bool,
            'missing_members': [list of client_ids not in key],
            'error': error dict if validation fails
        }
    """
    if is_individual_enrollment(family_acct):
        return {'all_in_key': True, 'missing_members': [], 'error': None}
    
    family_members = get_family_members(family_acct, family_structure)
    key_client_ids = set(key_df['Client_ID'].dropna().astype(str))
    
    missing = []
    for member_id in family_members:
        if str(member_id) not in key_client_ids:
            missing.append(member_id)
    
    if missing:
        family_details = family_structure['family_details'].get(family_acct, {})
        return {
            'all_in_key': False,
            'missing_members': missing,
            'error': {
                'Error_Type': 'Family - Member Not in Key File',
                'Error_Severity': 'High',
                'FamilyAcct': family_acct,
                'Family_Member_Count': len(family_members),
                'Missing_Client_IDs': ', '.join([str(m) for m in missing]),
                'Error_Description': f'Family {family_acct} has {len(missing)} member(s) not in Key file. Cannot process family enrollments.',
                'Suggested_Resolution': 'Add missing family members to Key file linking ETO Participant ID to ClientTrack Client ID'
            }
        }
    
    return {'all_in_key': True, 'missing_members': [], 'error': None}


def calculate_60_month_limit_for_family(family_acct: str, family_structure: Dict, as_of_date: pd.Timestamp, limit_to_members: set = None) -> Dict:
    """
    Calculate 60-month limit status for each family member.
    
    Args:
        limit_to_members: Optional set of Client_IDs to restrict the check to.
                          If provided, only members in this set are evaluated.
                          Use this to avoid flagging members who have no ETO
                          enrollment in the current program being processed.
    
    Returns:
        Dict with:
        {
            'eligible_members': [list of client_ids within 60 months],
            'over_limit_members': [list of client_ids over 60 months],
            'null_eligibility_members': [list of client_ids with null Date of ORR Eligibility],
            'member_details': {client_id: {limit_date, status, etc.}},
            'errors': [list of error dicts]
        }
    """
    if is_individual_enrollment(family_acct):
        # For individuals, just return empty (will be handled by existing logic)
        return {
            'eligible_members': [],
            'over_limit_members': [],
            'null_eligibility_members': [],
            'member_details': {},
            'errors': []
        }
    
    family_details = family_structure['family_details'].get(family_acct)
    if not family_details:
        return {
            'eligible_members': [],
            'over_limit_members': [],
            'null_eligibility_members': [],
            'member_details': {},
            'errors': []
        }
    
    eligible = []
    over_limit = []
    null_eligibility = []
    member_details = {}
    errors = []
    
    for member_info in family_details['members_info']:
        client_id = member_info['Client_ID']

        # Skip members not in the restricted set (e.g. not enrolled in current program)
        if limit_to_members is not None and client_id not in limit_to_members:
            continue

        orr_date = member_info.get('Date_of_ORR_Eligibility')
        
        if pd.isna(orr_date):
            null_eligibility.append(client_id)
            member_details[client_id] = {
                'status': 'null_eligibility',
                'name': member_info['Name'],
                'relationship': member_info.get('Relationship')
            }
        else:
            limit_date = orr_date + pd.DateOffset(months=60)
            
            if as_of_date > limit_date:
                over_limit.append(client_id)
                member_details[client_id] = {
                    'status': 'over_limit',
                    'orr_eligibility_date': orr_date,
                    'limit_date': limit_date,
                    'days_over': (as_of_date - limit_date).days,
                    'name': member_info['Name'],
                    'relationship': member_info.get('Relationship')
                }
            else:
                eligible.append(client_id)
                member_details[client_id] = {
                    'status': 'eligible',
                    'orr_eligibility_date': orr_date,
                    'limit_date': limit_date,
                    'days_remaining': (limit_date - as_of_date).days,
                    'name': member_info['Name'],
                    'relationship': member_info.get('Relationship')
                }
    
    # Create error if any have null eligibility
    if null_eligibility:
        errors.append({
            'Error_Type': 'Family - Null Date of ORR Eligibility',
            'Error_Severity': 'High',
            'FamilyAcct': family_acct,
            'Clients_With_Null_Eligibility': ', '.join([str(c) for c in null_eligibility]),
            'Error_Description': f'Family {family_acct} has {len(null_eligibility)} member(s) with null Date of ORR Eligibility. Cannot determine 60-month limit.',
            'Suggested_Resolution': 'Update Date of ORR Eligibility in ClientTrack for these family members'
        })
    
    return {
        'eligible_members': eligible,
        'over_limit_members': over_limit,
        'null_eligibility_members': null_eligibility,
        'member_details': member_details,
        'errors': errors
    }

# ============================================================================
# UTILITY FUNCTIONS
# ============================================================================

def find_header_row(file_path: str, sheet_name: str, logger: Logger, max_rows_to_check: int = 20) -> int:
    """
    Find which row contains the column headers in an Excel file.
    
    ETO files ALWAYS have "Participant Site Identifier" (or variant) in the header row.
    This is the most reliable way to find headers.
    
    Args:
        file_path: Path to Excel file
        sheet_name: Name of sheet
        logger: Logger instance
        max_rows_to_check: Maximum number of rows to check (default 20)
    
    Returns:
        Row index (0-based) where headers are found, or 0 if not found
    """
    try:
        # Read first N rows without headers to examine
        df_peek = pd.read_excel(file_path, sheet_name=sheet_name, header=None, nrows=max_rows_to_check)
        
        # Key header indicators - these appear in column NAMES, not data
        required_headers = [
            'participant site identifier',
            'participant_site_identifier', 
            'participant id',
            'participant_id'
        ]
        
        strong_headers = [
            'alien number',
            'alien_number',
            'first name',
            'last name',
            'site name'
        ]
        
        # Check each row
        for row_idx in range(len(df_peek)):
            row_values = df_peek.iloc[row_idx]
            
            # Convert all values to lowercase strings for comparison
            row_strings = []
            for val in row_values:
                if pd.notna(val):
                    row_strings.append(str(val).lower().strip())
                else:
                    row_strings.append('')
            
            # Check if this row has the required header
            has_required = any(
                any(req_header in cell for req_header in required_headers)
                for cell in row_strings
            )
            
            if has_required:
                # Count additional header indicators for confidence
                strong_count = sum(
                    any(strong_header in cell for strong_header in strong_headers)
                    for cell in row_strings
                )
                
                logger.info(f"  Found header row at row {row_idx} (has Participant identifier + {strong_count} other key headers)")
                return row_idx
        
        # If no Participant identifier found, fall back to row 0
        logger.warning(f"  No 'Participant Site Identifier' column found in first {max_rows_to_check} rows, using row 0")
        return 0
        
    except Exception as e:
        logger.warning(f"  Error finding header row: {e}, defaulting to row 0")
        return 0


def load_most_recent_file(folder_path: str, sheet_name: str, logger: Logger) -> Tuple[Optional[pd.DataFrame], Optional[str]]:
    """
    Load the most recent Excel file from a folder.
    
    Args:
        folder_path: Path to folder containing Excel files
        sheet_name: Name of sheet to load (or None to use first sheet)
        logger: Logger instance
    
    Returns:
        Tuple of (DataFrame, filename) or (None, None) if error
    """
    try:
        folder = Path(folder_path)
        if not folder.exists():
            logger.error(f"Folder not found: {folder_path}")
            return None, None
        
        # Get all Excel files
        excel_files = list(folder.glob('*.xlsx')) + list(folder.glob('*.xls'))
        excel_files = [f for f in excel_files if not f.name.startswith('~$')]  # Exclude temp files
        
        if not excel_files:
            logger.error(f"No Excel files found in: {folder_path}")
            return None, None
        
        # Get most recent file
        most_recent = max(excel_files, key=lambda f: f.stat().st_mtime)
        mod_time = datetime.fromtimestamp(most_recent.stat().st_mtime)
        
        logger.info(f"Loading: {most_recent.name}")
        logger.info(f"  Modified: {mod_time.strftime('%Y-%m-%d %H:%M:%S')}")
        
        # If sheet_name is None, use first sheet
        if sheet_name is None:
            # Read Excel file to get sheet names
            xl_file = pd.ExcelFile(most_recent)
            sheet_name = xl_file.sheet_names[0]
            logger.info(f"  Using first sheet: {sheet_name}")
        
        # Find the header row dynamically
        header_row = find_header_row(most_recent, sheet_name, logger)
        
        # Load the file with correct header row
        # FIXED: The header parameter already tells pandas which row to use as column names
        # No need for skiprows - that was causing double-skipping!
        df = pd.read_excel(most_recent, sheet_name=sheet_name, header=header_row)
        
        initial_rows = len(df)
        logger.info(f"  Initial rows read from Excel: {initial_rows:,}")
        
        # Remove completely empty rows (sometimes Excel has trailing blank rows)
        df = df.dropna(how='all')
        after_empty = len(df)
        if after_empty < initial_rows:
            logger.info(f"  Removed {initial_rows - after_empty:,} completely empty rows")
        
        # Remove rows where ALL key columns are empty (helps remove junk rows)
        # Check if the first 5 columns are all empty - if so, likely a junk row
        if len(df.columns) >= 5:
            first_5_cols = df.columns[:5]
            before_junk = len(df)
            df = df.dropna(subset=first_5_cols, how='all')
            after_junk = len(df)
            if after_junk < before_junk:
                logger.info(f"  Removed {before_junk - after_junk:,} junk rows (first 5 columns empty)")
        
        logger.info(f"  Final rows loaded: {len(df):,}")
        
        return df, most_recent.name
        
    except Exception as e:
        logger.error(f"Error loading file from {folder_path}: {str(e)}")
        return None, None


def load_specific_file(file_path: str, sheet_name: str, logger: Logger) -> Tuple[Optional[pd.DataFrame], Optional[str]]:
    """
    Load a specific Excel file.
    
    Args:
        file_path: Path to specific Excel file
        sheet_name: Name of sheet to load
        logger: Logger instance
    
    Returns:
        Tuple of (DataFrame, filename) or (None, None) if error
    """
    try:
        file = Path(file_path)
        if not file.exists():
            logger.error(f"File not found: {file_path}")
            return None, None
        
        mod_time = datetime.fromtimestamp(file.stat().st_mtime)
        logger.info(f"Loading: {file.name}")
        logger.info(f"  Modified: {mod_time.strftime('%Y-%m-%d %H:%M:%S')}")
        
        # Find the header row dynamically
        header_row = find_header_row(file, sheet_name, logger)
        
        # Load the file with correct header row
        # FIXED: The header parameter already tells pandas which row to use as column names
        # No need for skiprows - that was causing double-skipping!
        df = pd.read_excel(file, sheet_name=sheet_name, header=header_row)
        
        initial_rows = len(df)
        logger.info(f"  Initial rows read from Excel: {initial_rows:,}")
        
        # Remove completely empty rows (sometimes Excel has trailing blank rows)
        df = df.dropna(how='all')
        after_empty = len(df)
        if after_empty < initial_rows:
            logger.info(f"  Removed {initial_rows - after_empty:,} completely empty rows")
        
        # Remove rows where ALL key columns are empty (helps remove junk rows)
        # Check if the first 5 columns are all empty - if so, likely a junk row
        if len(df.columns) >= 5:
            first_5_cols = df.columns[:5]
            before_junk = len(df)
            df = df.dropna(subset=first_5_cols, how='all')
            after_junk = len(df)
            if after_junk < before_junk:
                logger.info(f"  Removed {before_junk - after_junk:,} junk rows (first 5 columns empty)")
        
        logger.info(f"  Final rows loaded: {len(df):,}")
        
        return df, file.name
        
    except Exception as e:
        logger.error(f"Error loading file {file_path}: {str(e)}")
        return None, None


def get_client_name(row) -> str:
    """
    Safely extract client name from a row, handling various column name formats.
    
    Args:
        row: DataFrame row or dict-like object
    
    Returns:
        Client name as string
    """
    first_name = str(row.get('First Name', row.get('first name', '')))
    last_name = str(row.get('Last Name', row.get('last name', '')))
    
    # Handle pandas NA/NaN values
    if first_name in ['nan', 'None', '']:
        first_name = ''
    if last_name in ['nan', 'None', '']:
        last_name = ''
    
    full_name = f"{first_name} {last_name}".strip()
    return full_name if full_name else 'Unknown'


def standardize_column_names(df: pd.DataFrame) -> pd.DataFrame:
    """
    Standardize column names to consistent format, and normalize known numeric
    ID columns (Client_ID, EnrollID) to plain integer strings so that
    float-formatted values from Excel (e.g. "12345.0") match correctly across
    all files without needing per-call workarounds.

    Args:
        df: DataFrame with original column names

    Returns:
        DataFrame with standardized column names and normalized ID columns
    """
    # Create a mapping of old to new names
    new_columns = {}
    for col in df.columns:
        col_lower = str(col).lower().strip()
        if col_lower in COLUMN_STANDARDIZATION:
            new_columns[col] = COLUMN_STANDARDIZATION[col_lower]

    # Rename columns that have standardized names
    if new_columns:
        df = df.rename(columns=new_columns)

    # Normalize numeric ID columns to plain integer strings.
    # Converts e.g. 12345 (int), 12345.0 (float), "12345.0" (str) -> "12345".
    # Non-numeric values (truly alphanumeric IDs) are left as stripped strings.
    def _norm_id_col(val):
        if pd.isna(val):
            return val
        try:
            return str(int(float(str(val).strip())))
        except (ValueError, TypeError):
            return str(val).strip()

    ID_COLUMNS_TO_NORMALIZE = ['Client_ID', 'EnrollID']
    for col in ID_COLUMNS_TO_NORMALIZE:
        if col in df.columns:
            df[col] = df[col].map(_norm_id_col)

    return df


def parse_date_column(df: pd.DataFrame, col_name: str, logger: Logger) -> pd.DataFrame:
    """
    Parse a date column, handling various formats and errors.
    
    Args:
        df: DataFrame containing the date column
        col_name: Name of the column to parse
        logger: Logger instance
    
    Returns:
        DataFrame with parsed date column
    """
    if col_name not in df.columns:
        return df
    
    try:
        originally_null = df[col_name].isna().sum()
        df[col_name] = pd.to_datetime(df[col_name], errors='coerce')
        after_null = df[col_name].isna().sum()
        parse_failures = after_null - originally_null
        if parse_failures > 0:
            logger.warning(f"  {col_name}: {parse_failures} non-blank values could not be parsed as dates (coerced to NaT)")
        elif originally_null > 0:
            logger.info(f"  {col_name}: {originally_null} blank/null values (expected for open records)")
    except Exception as e:
        logger.warning(f"  Error parsing {col_name}: {str(e)}")
    
    return df


def validate_dates(df: pd.DataFrame, start_col: str, end_col: str, logger: Logger) -> pd.DataFrame:
    """
    Validate date ranges and flag invalid dates.
    
    Args:
        df: DataFrame with date columns
        start_col: Name of start date column
        end_col: Name of end date column
        logger: Logger instance
    
    Returns:
        DataFrame with validation flags added
    """
    df = df.copy()
    
    # Add validation flags
    df['_date_validation_issues'] = ''
    
    # Check if columns exist
    has_start = start_col in df.columns
    has_end = end_col in df.columns
    
    if has_start:
        # Check for future dates
        future_mask = df[start_col] > MAX_VALID_DATE
        if future_mask.any():
            df.loc[future_mask, '_date_validation_issues'] += 'Start date too far in future; '
        
        # Check for very old dates
        old_mask = df[start_col] < MIN_VALID_DATE
        if old_mask.any():
            df.loc[old_mask, '_date_validation_issues'] += 'Start date before valid range; '
    
    if has_end:
        # Check for future dates
        future_mask = df[end_col] > MAX_VALID_DATE
        if future_mask.any():
            df.loc[future_mask, '_date_validation_issues'] += 'End date too far in future; '
    
    if has_start and has_end:
        # Check for end before start
        invalid_range = (df[end_col].notna()) & (df[start_col].notna()) & (df[end_col] < df[start_col])
        if invalid_range.any():
            df.loc[invalid_range, '_date_validation_issues'] += 'End date before start date; '
            logger.warning(f"  Found {invalid_range.sum()} records with end date before start date")
    
    return df


def flag_fy26(df: pd.DataFrame, start_col: str, end_col: str, logger: Logger) -> pd.DataFrame:
    """
    Add a flag indicating if record overlaps with FY26, but don't filter.
    This allows us to reconcile all historical data for closing CT enrollments,
    while only adding new CT enrollments for FY26 records.
    
    Args:
        df: DataFrame to flag
        start_col: Name of start date column
        end_col: Name of end date column
        logger: Logger instance
    
    Returns:
        DataFrame with _is_fy26 flag added
    """
    initial_count = len(df)
    
    # Flag if: (Start Date <= FY26_END) AND (End Date >= FY26_START OR End Date is null)
    df['_is_fy26'] = (
        (df[start_col] <= FY26_END) & 
        ((df[end_col] >= FY26_START) | (df[end_col].isna()))
    )
    
    fy26_count = df['_is_fy26'].sum()
    non_fy26_count = initial_count - fy26_count
    
    logger.info(f"  FY26 flagging: {fy26_count:,} in FY26, {non_fy26_count:,} outside FY26 (keeping all for reconciliation)")
    
    return df


def filter_fy26(df: pd.DataFrame, start_col: str, end_col: str, logger: Logger) -> pd.DataFrame:
    """
    Filter DataFrame to only include records with at least one day in FY26.
    
    Args:
        df: DataFrame to filter
        start_col: Name of start date column
        end_col: Name of end date column
        logger: Logger instance
    
    Returns:
        Filtered DataFrame
    """
    initial_count = len(df)
    
    # Include if: (Start Date <= FY26_END) AND (End Date >= FY26_START OR End Date is null)
    fy26_mask = (
        (df[start_col] <= FY26_END) & 
        ((df[end_col] >= FY26_START) | (df[end_col].isna()))
    )
    
    df_filtered = df[fy26_mask].copy()
    filtered_count = len(df_filtered)
    
    logger.info(f"  FY26 filter: {initial_count:,} → {filtered_count:,} records ({initial_count - filtered_count:,} excluded)")
    
    return df_filtered


def filter_by_project_funding_rules(df: pd.DataFrame, equivalencies_df: pd.DataFrame, logger: Logger) -> Tuple[pd.DataFrame, pd.DataFrame, List[Dict]]:
    """
    Filter DataFrame based on project-specific funding rules from equivalencies table.
    
    For each ETO project:
    - If "Funding Source matters?" = Yes: Only include enrollments with required funding sources
    - If "Funding Source matters?" = No: Include ALL enrollments regardless of funding
    - If "Funding Source matters?" is blank/missing: Flag as error
    
    Args:
        df: DataFrame to filter (must have Project_Name and funding columns)
        equivalencies_df: Equivalencies table with funding rules
        logger: Logger instance
    
    Returns:
        Tuple of (included DataFrame, excluded DataFrame, errors list)
    """
    initial_count = len(df)
    
    # Check required columns
    has_project_name = 'Project_Name' in df.columns
    has_funding = 'Funding_Source' in df.columns
    has_secondary_funding = 'Secondary_Funding_Stream' in df.columns
    
    if not has_project_name:
        logger.warning("  No Project_Name column - including all records")
        return df, pd.DataFrame(), []
    
    if not has_funding and not has_secondary_funding:
        logger.warning("  No funding source columns found - including all records")
        return df, pd.DataFrame(), []
    
    # Check if equivalencies has required columns
    if 'ETO proj enrollment name' not in equivalencies_df.columns:
        logger.warning("  Equivalencies table missing 'ETO proj enrollment name' - including all records")
        return df, pd.DataFrame(), []
    
    # Check if funding rule columns exist
    has_funding_matters = 'Funding_Source_Matters' in equivalencies_df.columns
    has_required_sources = 'Required_Funding_Sources' in equivalencies_df.columns
    
    if not has_funding_matters or not has_required_sources:
        logger.warning("  ⚠️  Equivalencies table missing funding rule columns!")
        logger.warning("     Missing columns:")
        if not has_funding_matters:
            logger.warning("     - 'Funding Source matters?' (should have Yes/No values)")
        if not has_required_sources:
            logger.warning("     - 'Funding Source = Should be in ClientTrack' (e.g., 'NJOR OR RSIG')")
        logger.warning("  ")
        logger.warning("  ACTION REQUIRED: Add these two columns to your equivalencies table:")
        logger.warning("     1. Column: 'Funding Source matters?' with values: Yes or No")
        logger.warning("     2. Column: 'Funding Source = Should be in ClientTrack' with values like: NJOR OR RSIG")
        logger.warning("  ")
        logger.warning("  For now, INCLUDING ALL RECORDS (no funding filtering)")
        return df, pd.DataFrame(), []
    
    # Build funding rules lookup from equivalencies (only 23 rows - fast)
    # Map: project_name_normalized -> {matters, required, required_sources_list}
    funding_rules = {}
    for _, row in equivalencies_df.iterrows():
        project_name = row.get('ETO proj enrollment name')
        if pd.isna(project_name):
            continue
        project_name_normalized = str(project_name).strip().lower()
        required_sources = row.get('Required_Funding_Sources')
        # Pre-parse required sources list once per project (not per record)
        if pd.notna(required_sources):
            raw = [s.strip() for s in str(required_sources).upper().replace(' OR ', '|').split('|')]
            sources_list = list(raw)
            for src in raw:
                sources_list.extend([a.strip() for a in re.findall(r'\(([^)]+)\)', src)])
            sources_list = list(set(sources_list))
        else:
            sources_list = []
        funding_rules[project_name_normalized] = {
            'matters': row.get('Funding_Source_Matters'),
            'required': required_sources,
            'sources_list': sources_list
        }

    # -----------------------------------------------------------------------
    # VECTORISED PROCESSING — avoids iterrows() over 24k+ records
    # -----------------------------------------------------------------------
    # Normalise project name on the whole DataFrame at once
    proj_norm = df['Project_Name'].astype(str).str.strip().str.lower()
    proj_norm = proj_norm.where(df['Project_Name'].notna(), other=None)

    # Derive per-row rule attributes via map (O(n) dict lookup, no Python loop)
    funding_matters_series = proj_norm.map(
        lambda p: funding_rules[p]['matters'] if p and p in funding_rules else None
    )
    required_sources_series = proj_norm.map(
        lambda p: funding_rules[p]['required'] if p and p in funding_rules else None
    )
    sources_list_series = proj_norm.map(
        lambda p: funding_rules[p]['sources_list'] if p and p in funding_rules else None
    )

    # Classify each row into one of five buckets using boolean masks
    missing_project   = df['Project_Name'].isna()
    not_in_equiv      = ~missing_project & proj_norm.map(lambda p: p not in funding_rules if p else True)
    matters_null      = ~missing_project & ~not_in_equiv & funding_matters_series.isna()
    matters_no        = ~missing_project & ~not_in_equiv & ~matters_null & (
                            funding_matters_series.astype(str).str.strip().str.lower() == 'no')
    matters_yes       = ~missing_project & ~not_in_equiv & ~matters_null & (
                            funding_matters_series.astype(str).str.strip().str.lower() == 'yes')
    matters_invalid   = ~missing_project & ~not_in_equiv & ~matters_null & ~matters_no & ~matters_yes

    # For the "yes" bucket, check funding sources vectorised
    funding_src  = df['Funding_Source'].astype(str).str.upper().str.strip() if has_funding else pd.Series('', index=df.index)
    sec_funding  = df['Secondary_Funding_Stream'].astype(str).str.upper().str.strip() if has_secondary_funding else pd.Series('', index=df.index)

    def _has_required(idx_val):
        """Return True if row at idx_val passes the funding source check."""
        sl = sources_list_series.at[idx_val]
        if not sl:
            return False  # no required sources defined → treat as fail
        fs  = funding_src.at[idx_val]
        sfs = sec_funding.at[idx_val]
        return any(req in fs or req in sfs for req in sl)

    # Build include mask
    include_mask = pd.Series(False, index=df.index)
    include_mask[matters_no]  = True
    # For yes rows: check funding source
    yes_indices = df.index[matters_yes]
    include_mask[yes_indices] = [_has_required(i) for i in yes_indices]

    # Build exclusion reasons (only for excluded rows)
    exclusion_reasons = {}
    for idx in df.index[missing_project]:
        exclusion_reasons[idx] = "Missing project name"
    for idx in df.index[not_in_equiv]:
        exclusion_reasons[idx] = "Project not in equivalencies table"
    for idx in df.index[matters_null]:
        exclusion_reasons[idx] = "Funding Source matters? not specified in equivalencies"
    for idx in df.index[matters_invalid]:
        fm = funding_matters_series.at[idx]
        exclusion_reasons[idx] = f"Invalid 'Funding Source matters?' value: {fm}"
    for idx in yes_indices:
        if not include_mask.at[idx]:
            rs = required_sources_series.at[idx]
            if pd.isna(rs):
                exclusion_reasons[idx] = "Required funding sources not specified"
            else:
                exclusion_reasons[idx] = f"Funding source does not match required: {rs}"

    # Collect errors for rows with config problems (matters_null, matters_invalid,
    # yes-but-no-required-sources) — these need manual attention in the equivalencies table
    errors = []
    for idx in df.index[matters_null]:
        record = df.loc[idx]
        project_name = record.get('Project_Name')
        errors.append({
            'Error_Type': 'Missing Funding Rule',
            'Error_Severity': 'High',
            'Client_ID': record.get('Client_ID'),
            'Participant_Site_Identifier': record.get('Participant_Site_Identifier'),
            'Client_Name': get_client_name(record),
            'ETO_Project_Name': project_name,
            'ETO_Response_ID': record.get('Response_ID'),
            'ETO_Start_Date': record.get('Project_Start_Date'),
            'ETO_End_Date': record.get('Project_End_Date'),
            'CT_Program_Name': None, 'CT_EnrollID': None,
            'CT_Enroll_Date': None, 'CT_Exit_Date': None,
            'Error_Description': f"Project '{project_name}' is in equivalencies table but 'Funding Source matters?' column is blank. Must be 'Yes' or 'No'.",
            'Suggested_Resolution': "Update equivalencies table: Set 'Funding Source matters?' to Yes or No for this project",
            'Related_Records': f"Response ID: {record.get('Response_ID')}"
        })

    for idx in yes_indices:
        if not include_mask.at[idx] and pd.isna(required_sources_series.at[idx]):
            record = df.loc[idx]
            project_name = record.get('Project_Name')
            errors.append({
                'Error_Type': 'Missing Required Funding',
                'Error_Severity': 'High',
                'Client_ID': record.get('Client_ID'),
                'Participant_Site_Identifier': record.get('Participant_Site_Identifier'),
                'Client_Name': get_client_name(record),
                'ETO_Project_Name': project_name,
                'ETO_Response_ID': record.get('Response_ID'),
                'ETO_Start_Date': record.get('Project_Start_Date'),
                'ETO_End_Date': record.get('Project_End_Date'),
                'CT_Program_Name': None, 'CT_EnrollID': None,
                'CT_Enroll_Date': None, 'CT_Exit_Date': None,
                'Error_Description': f"Project '{project_name}' requires funding check but 'Funding Source = Should be in ClientTrack' column is blank.",
                'Suggested_Resolution': "Update equivalencies table: Specify required funding sources (e.g., 'NJOR OR RSIG')",
                'Related_Records': f"Response ID: {record.get('Response_ID')}"
            })

    for idx in df.index[matters_invalid]:
        record = df.loc[idx]
        project_name = record.get('Project_Name')
        fm = funding_matters_series.at[idx]
        errors.append({
            'Error_Type': 'Invalid Funding Rule',
            'Error_Severity': 'High',
            'Client_ID': record.get('Client_ID'),
            'Participant_Site_Identifier': record.get('Participant_Site_Identifier'),
            'Client_Name': get_client_name(record),
            'ETO_Project_Name': project_name,
            'ETO_Response_ID': record.get('Response_ID'),
            'ETO_Start_Date': record.get('Project_Start_Date'),
            'ETO_End_Date': record.get('Project_End_Date'),
            'CT_Program_Name': None, 'CT_EnrollID': None,
            'CT_Enroll_Date': None, 'CT_Exit_Date': None,
            'Error_Description': f"Project '{project_name}' has invalid 'Funding Source matters?' value: '{fm}'. Must be 'Yes' or 'No'.",
            'Suggested_Resolution': "Update equivalencies table: Set 'Funding Source matters?' to Yes or No",
            'Related_Records': f"Response ID: {record.get('Response_ID')}"
        })

    df_included = df[include_mask].copy()
    df_excluded = df[~include_mask].copy()

    # Add exclusion reason to excluded records
    if len(df_excluded) > 0:
        df_excluded['Exclusion_Reason'] = df_excluded.index.map(exclusion_reasons)

    logger.info(f"  Funding filter: {initial_count:,} → {len(df_included):,} included, {len(df_excluded):,} excluded")
    if errors:
        logger.warning(f"  ⚠️  {len(errors)} errors flagged (missing or invalid funding rules)")

    return df_included, df_excluded, errors



def combine_eto_files(eto_dfs: Dict[str, pd.DataFrame], logger: Logger) -> pd.DataFrame:
    """
    Combine multiple ETO files into a single DataFrame.
    
    Args:
        eto_dfs: Dictionary of DataFrames from different ETO sources
        logger: Logger instance
    
    Returns:
        Combined DataFrame
    """
    logger.info("Combining ETO files...")
    
    combined_list = []
    
    # Track project enrollments by file for summary
    project_summary_by_file = []
    
    for source_name, df in eto_dfs.items():
        df = df.copy()
        
        # DIAGNOSTIC: Show actual column names in the file
        logger.info(f"\n  === {source_name.upper()} ===")
        col_names_preview = ', '.join([str(col) for col in df.columns[:10]])
        if len(df.columns) > 10:
            col_names_preview += '...'
        logger.info(f"  Column names in file: {col_names_preview}")
        
        # DIAGNOSTIC: Log which date columns exist in this file
        date_columns_found = []
        for col in df.columns:
            col_lower = str(col).lower().strip()
            if 'date' in col_lower and ('project' in col_lower or 'program' in col_lower or 'start' in col_lower or 'end' in col_lower):
                date_columns_found.append(col)
        logger.info(f"  Date columns found: {', '.join(date_columns_found) if date_columns_found else 'NONE'}")
        
        # DIAGNOSTIC: Log if Project Name column exists and count projects
        project_name_cols = [col for col in df.columns if 'project' in str(col).lower() and 'name' in str(col).lower()]
        logger.info(f"  Project Name columns: {', '.join(project_name_cols) if project_name_cols else 'NONE'}")
        
        # Count project enrollments by project name
        if project_name_cols:
            # Use the first matching project name column
            project_col = project_name_cols[0]
            project_counts = df[project_col].value_counts()
            
            logger.info(f"  Total enrollments: {len(df):,}")
            logger.info(f"  Unique projects: {len(project_counts)}")
            logger.info(f"  --- PROJECT BREAKDOWN (ALL PROJECTS) ---")
            
            # Show ALL projects, not just top 20
            for idx, (project_name, count) in enumerate(project_counts.items(), 1):
                logger.info(f"    {idx}. {project_name}: {count:,} enrollments")
                project_summary_by_file.append({
                    'Source_File': source_name,
                    'Project_Name': project_name,
                    'Enrollment_Count': count
                })
        else:
            logger.info(f"  ⚠️  WARNING: No Project Name column found!")
            logger.info(f"  Total enrollments: {len(df):,}")
        
        # IMPORTANT: Remove "Program Start Date" and "Program End Date" columns
        # These are different from "Project Start Date" / "Project End Date"
        # and can cause confusion in Adult Ed files
        columns_to_drop = []
        for col in df.columns:
            col_lower = str(col).lower().strip()
            if col_lower in ['program start date', 'program end date']:
                columns_to_drop.append(col)
        
        if columns_to_drop:
            df = df.drop(columns=columns_to_drop)
            logger.info(f"  Removed {len(columns_to_drop)} Program date columns")
        
        df['_source_file'] = source_name
        combined_list.append(df)
    
    combined = pd.concat(combined_list, ignore_index=True, sort=False)
    logger.info(f"\n=== TOTAL COMBINED ===")
    logger.info(f"Total combined ETO records: {len(combined):,}")
    
    # Store the project summary for later use in diagnostics
    combined.attrs['project_summary_by_file'] = project_summary_by_file
    
    return combined



# ============================================================================
# BUSINESS LOGIC FUNCTIONS
# ============================================================================

def map_eto_to_ct_program(eto_project_name: str, equivalencies_df: pd.DataFrame) -> Tuple[Optional[List[str]], bool, Optional[str], Optional[str], Optional[str]]:
    """
    Map ETO project name to CT program name(s) using equivalencies table.
    Case-insensitive and ignores leading/trailing spaces.
    
    Handles OR situations: "Program A OR Program B" gets split into multiple options.
    
    Args:
        eto_project_name: Name of ETO project
        equivalencies_df: DataFrame with mapping table
    
    Returns:
        Tuple of (
            list of CT program names,
            has_multiple_programs,
            error_message,
            family_or_individual ('Family' or 'Individual' or None),
            head_of_enrollment ('Principal Applicant' or 'Individual' or None)
        )
    """
    if pd.isna(eto_project_name):
        return None, False, "ETO project name is null", None, None
    
    # Normalize the input project name (strip spaces, lowercase for comparison)
    eto_name_normalized = str(eto_project_name).strip().lower()
    
    # Look for case-insensitive match in equivalencies (strip and lowercase both sides)
    match = equivalencies_df[
        equivalencies_df['ETO proj enrollment name'].astype(str).str.strip().str.lower() == eto_name_normalized
    ]
    
    if match.empty:
        return None, False, f"Project name '{eto_project_name}' not found in equivalencies table", None, None
    
    # Get the matched row
    matched_row = match.iloc[0]
    
    # Get Family or Individual setting
    family_or_individual = matched_row.get('Family_Or_Individual')
    if pd.notna(family_or_individual):
        family_or_individual = str(family_or_individual).strip()
    else:
        family_or_individual = None
    
    # Get Head of Enrollment setting
    head_of_enrollment = matched_row.get('Head_Of_Enrollment')
    if pd.notna(head_of_enrollment):
        head_of_enrollment = str(head_of_enrollment).strip()
    else:
        head_of_enrollment = None
    
    # Collect all CT program names (primary, secondary, third)
    ct_programs = []
    
    # Primary CT program (always required)
    if 'CT Prog enrollment name' in matched_row.index:
        primary_ct = matched_row['CT Prog enrollment name']
        if pd.notna(primary_ct) and str(primary_ct).strip():
            primary_ct_str = str(primary_ct).strip()
            
            # Check if this contains OR - split into separate programs
            if ' OR ' in primary_ct_str.upper():
                # Split on " OR " (case-insensitive)
                or_parts = [p.strip() for p in primary_ct_str.replace(' or ', ' OR ').split(' OR ')]
                ct_programs.extend(or_parts)
            else:
                ct_programs.append(primary_ct_str)
    
    # Secondary CT enrollment (optional)
    if 'Secondary CT Enrollment' in matched_row.index:
        secondary_ct = matched_row['Secondary CT Enrollment']
        if pd.notna(secondary_ct) and str(secondary_ct).strip():
            secondary_ct_str = str(secondary_ct).strip()
            
            # Check for OR here too
            if ' OR ' in secondary_ct_str.upper():
                or_parts = [p.strip() for p in secondary_ct_str.replace(' or ', ' OR ').split(' OR ')]
                ct_programs.extend(or_parts)
            else:
                ct_programs.append(secondary_ct_str)
    
    # Third CT enrollment (optional)
    if 'Third CT Enrollment' in matched_row.index:
        third_ct = matched_row['Third CT Enrollment']
        if pd.notna(third_ct) and str(third_ct).strip():
            third_ct_str = str(third_ct).strip()
            
            # Check for OR here too
            if ' OR ' in third_ct_str.upper():
                or_parts = [p.strip() for p in third_ct_str.replace(' or ', ' OR ').split(' OR ')]
                ct_programs.extend(or_parts)
            else:
                ct_programs.append(third_ct_str)
    
    if not ct_programs:
        return None, False, f"No valid CT program name found for ETO project '{eto_project_name}'", family_or_individual, head_of_enrollment
    
    # Check if there are multiple programs (requires different handling)
    has_multiple = len(ct_programs) > 1
    
    return ct_programs, has_multiple, None, family_or_individual, head_of_enrollment



def calculate_date_gaps(dates: List[pd.Timestamp]) -> List[int]:
    """
    Calculate gaps in days between consecutive dates.
    
    Args:
        dates: List of dates (should be sorted)
    
    Returns:
        List of gaps in days
    """
    if len(dates) <= 1:
        return []
    
    gaps = []
    for i in range(1, len(dates)):
        if pd.notna(dates[i-1]) and pd.notna(dates[i]):
            gap = (dates[i] - dates[i-1]).days
            gaps.append(gap)
    
    return gaps


def consolidate_eto_enrollments(eto_group: pd.DataFrame) -> List[Dict]:
    """
    Consolidate multiple ETO enrollments based on 30-day gap rule.
    
    Args:
        eto_group: DataFrame of ETO enrollments for same client and CT program
    
    Returns:
        List of consolidated enrollment dictionaries
    """
    # Sort by start date
    eto_sorted = eto_group.sort_values('Project_Start_Date').copy()
    
    consolidated = []
    current_group = []
    
    for idx, row in eto_sorted.iterrows():
        if not current_group:
            # First enrollment
            current_group.append(row)
        else:
            # Check gap from last enrollment in current group
            last_row = current_group[-1]
            last_end = last_row['Project_End_Date']
            current_start = row['Project_Start_Date']
            
            # Calculate gap
            if pd.notna(last_end):
                gap = (current_start - last_end).days
            else:
                # Last enrollment has no end date (still open).
                # Treat as a large gap so the next enrollment is NOT absorbed
                # into this group — an open-ended record has unknown duration
                # and should not silently swallow later records.
                gap = ENROLLMENT_GAP_THRESHOLD + 1
            
            if gap <= ENROLLMENT_GAP_THRESHOLD:
                # Add to current group
                current_group.append(row)
            else:
                # Gap too large, save current group and start new one
                consolidated.append(current_group)
                current_group = [row]
    
    # Don't forget the last group
    if current_group:
        consolidated.append(current_group)
    
    # Convert groups to consolidated enrollment dicts
    result = []
    for group in consolidated:
        group_df = pd.DataFrame(group)
        
        # Calculate consolidated dates
        enroll_date = group_df['Project_Start_Date'].min()
        
        # Exit date is latest, but if any is null, result is null
        if group_df['Project_End_Date'].isna().any():
            exit_date = pd.NaT
        else:
            exit_date = group_df['Project_End_Date'].max()
        
        result.append({
            'enroll_date': enroll_date,
            'exit_date': exit_date,
            'eto_response_ids': group_df['Response_ID'].tolist(),
            'eto_project_names': group_df['Project_Name'].tolist(),
            'eto_start_dates': group_df['Project_Start_Date'].tolist(),
            'eto_end_dates': group_df['Project_End_Date'].tolist(),
            'eto_end_reasons': group_df.get('Project_End_Reason', pd.Series([None]*len(group_df))).tolist(),
            'eto_end_reasons_other': group_df.get('Project_End_Reason___Other', pd.Series([None]*len(group_df))).tolist(),
            'num_eto_enrollments': len(group_df)
        })
    
    return result


def find_overlapping_ct_enrollments(ct_enrollments: pd.DataFrame, 
                                   client_id: str,
                                   program_name: str,
                                   eto_start: pd.Timestamp, 
                                   eto_end: pd.Timestamp,
                                   ct_lookup: Dict = None) -> pd.DataFrame:
    """
    Find CT enrollments that overlap with given date range.
    
    Args:
        ct_enrollments: DataFrame of all CT enrollments
        client_id: Client ID to filter on
        program_name: CT Program name to filter on
        eto_start: ETO start date
        eto_end: ETO end date (can be NaT for ongoing)
        ct_lookup: Optional pre-grouped dict {(client_id, program): DataFrame}
    
    Returns:
        DataFrame of overlapping CT enrollments
    """
    # Use pre-grouped dict if available (fast path), otherwise scan DataFrame
    if ct_lookup is not None:
        ct_subset = ct_lookup.get((client_id, program_name), pd.DataFrame())
        if not ct_subset.empty:
            ct_subset = ct_subset.copy()
    else:
        ct_subset = ct_enrollments[
            (ct_enrollments['Client_ID'] == client_id) & 
            (ct_enrollments['Program'] == program_name)
        ].copy()
    
    if ct_subset.empty:
        return ct_subset
    
    # Check for overlap
    # Two date ranges overlap if: start1 <= end2 AND start2 <= end1
    # Handle NaT (null) as ongoing/infinite
    
    overlaps = []
    for idx, ct_row in ct_subset.iterrows():
        ct_start = ct_row['Enroll_Date']
        ct_end = ct_row['Exit_Date']
        
        # Convert NaT to far future for comparison
        eto_end_compare = eto_end if pd.notna(eto_end) else pd.Timestamp('2099-12-31')
        ct_end_compare = ct_end if pd.notna(ct_end) else pd.Timestamp('2099-12-31')
        
        # Check overlap
        if eto_start <= ct_end_compare and ct_start <= eto_end_compare:
            overlaps.append(idx)
    
    return ct_subset.loc[overlaps]


# ============================================================================
# MAIN PROCESSING FUNCTIONS
# ============================================================================

def process_enrollments(eto_combined: pd.DataFrame,
                       ct_enrollments: pd.DataFrame,
                       ct_enrollments_all: pd.DataFrame,
                       key_df: pd.DataFrame,
                       equivalencies_df: pd.DataFrame,
                       exit_reason_mapping_df: pd.DataFrame,
                       family_structure: Dict,
                       logger: Logger) -> Dict:
    """
    Main enrollment processing router - splits processing between Individual and Family enrollments.
    
    Args:
        eto_combined: Combined ETO enrollments
        ct_enrollments: ClientTrack enrollments (filtered to FY26)
        ct_enrollments_all: All ClientTrack enrollments (unfiltered, for overlap detection)
        key_df: Participant ID to Client ID mapping
        equivalencies_df: ETO to CT program equivalencies
        exit_reason_mapping_df: Exit reason mappings
        family_structure: Family structure dictionary from Phase 1
        logger: Logger instance
    
    Returns:
        Dictionary with results from both Individual and Family processing
    """
    logger.info("Processing ETO enrollments...")
    
    # STEP 1: Add Client_ID to all enrollments (needed for both Individual and Family)
    key_lookup = dict(zip(key_df['Participant_Site_Identifier'], key_df['Client_ID']))
    eto_combined['Client_ID'] = eto_combined['Participant_Site_Identifier'].map(key_lookup)
    
    # STEP 2: Map ETO projects to CT programs (this adds _family_or_individual and _head_of_enrollment flags)
    logger.info("Mapping ETO projects to CT programs...")
    eto_mapped, mapping_errors, unmapped_detail, project_stats = map_all_eto_to_ct(
        eto_combined,
        equivalencies_df,
        logger
    )
    
    if eto_mapped is None or len(eto_mapped) == 0:
        logger.warning("No ETO enrollments could be mapped to CT programs")
        return {
            'to_add': [],
            'to_close': [],
            'errors': mapping_errors,
            'qa_details': [],
            'diagnostics': {'project_mapping_stats': project_stats}
        }
    
    # STEP 3: Now route to Individual vs Family processing (flags exist now!)
    logger.info("Routing enrollments to Individual vs Family processing...")
    
    individual_enrollments = eto_mapped[
        (eto_mapped['_family_or_individual'].astype(str).str.strip().str.lower() == 'individual') |
        (eto_mapped['_family_or_individual'].isna())
    ].copy()
    
    family_enrollments = eto_mapped[
        eto_mapped['_family_or_individual'].astype(str).str.strip().str.lower() == 'family'
    ].copy()
    
    logger.info(f"  Individual enrollments: {len(individual_enrollments):,}")
    logger.info(f"  Family enrollments: {len(family_enrollments):,}")
    
    # STEP 4: Process Individual enrollments (current behavior)
    if len(individual_enrollments) > 0:
        logger.info("Processing Individual enrollments...")
        individual_results = process_enrollments_individual(
            individual_enrollments,
            ct_enrollments,
            ct_enrollments_all,
            key_df,
            equivalencies_df,
            exit_reason_mapping_df,
            mapping_errors,  # Pass mapping errors
            project_stats,   # Pass project stats
            unmapped_detail, # Pass unmapped detail
            logger
        )
    else:
        logger.info("No Individual enrollments to process")
        individual_results = {
            'to_add': [],
            'to_close': [],
            'errors': mapping_errors,
            'qa_details': [],
            'diagnostics': {'project_mapping_stats': project_stats, 'unmapped_projects_detail': unmapped_detail}
        }
    
    # STEP 5: Process Family enrollments
    if len(family_enrollments) > 0:
        logger.info("Processing Family enrollments...")
        family_results = process_enrollments_family(
            family_enrollments,
            ct_enrollments,
            ct_enrollments_all,
            key_df,
            equivalencies_df,
            exit_reason_mapping_df,
            family_structure,
            mapping_errors,  # Pass mapping errors (though Family had none initially)
            project_stats,
            unmapped_detail,
            logger
        )
    else:
        logger.info("No Family enrollments to process")
        family_results = {
            'to_add': [],
            'to_close': [],
            'errors': [],
            'qa_details': [],
            'diagnostics': {},
            'mixed_closeout': []  # New for Phase 3
        }
    
    # STEP 6: Combine results
    raw_to_close = individual_results['to_close'] + family_results['to_close']

    # Deduplicate to_close by EnrollID — if the same CT enrollment was flagged
    # for closure by multiple consolidated ETO periods, keep the record with the
    # latest New_Exit_Date so the most up-to-date close date wins.
    seen_enroll_ids = {}
    for record in raw_to_close:
        enroll_id = record.get('EnrollID')
        if enroll_id is None:
            continue
        if enroll_id not in seen_enroll_ids:
            seen_enroll_ids[enroll_id] = record
        else:
            existing_date = seen_enroll_ids[enroll_id].get('New_Exit_Date')
            new_date = record.get('New_Exit_Date')
            if pd.notna(new_date) and (pd.isna(existing_date) or new_date > existing_date):
                seen_enroll_ids[enroll_id] = record

    deduped_to_close = list(seen_enroll_ids.values())
    n_dupes = len(raw_to_close) - len(deduped_to_close)

    raw_to_add = individual_results['to_add'] + family_results['to_add']

    # Deduplicate to_add by (Client_ID, CT_Program_Name, Enroll_Date, FamilyAcct).
    # Including FamilyAcct in the key prevents family adds from being collapsed into
    # individual adds when the PA has the same program+date in both processing streams.
    seen_add_keys = {}
    for record in raw_to_add:
        key = (
            record.get('Client_ID'),
            record.get('CT_Program_Name'),
            str(record.get('Enroll_Date')),
            str(record.get('FamilyAcct') or '')  # '' and None both normalize to ''
        )
        if key not in seen_add_keys:
            seen_add_keys[key] = record

    deduped_to_add = list(seen_add_keys.values())
    n_add_dupes = len(raw_to_add) - len(deduped_to_add)

    combined_results = {
        'to_add': deduped_to_add,
        'to_close': deduped_to_close,
        'errors': individual_results['errors'] + family_results['errors'],
        'qa_details': individual_results['qa_details'] + family_results['qa_details'],
        'skipped_pre_fy26': individual_results.get('skipped_pre_fy26', []) + family_results.get('skipped_pre_fy26', []),
        'mixed_closeout': family_results.get('mixed_closeout', []),
        'diagnostics': {
            **individual_results.get('diagnostics', {}),
            'family_diagnostics': family_results.get('diagnostics', {})
        }
    }

    msg = f"Combined results: {len(combined_results['to_add'])} adds"
    if n_add_dupes > 0:
        msg += f" ({n_add_dupes} duplicate add actions removed)"
    msg += f", {len(combined_results['to_close'])} closes"
    if n_dupes > 0:
        msg += f" ({n_dupes} duplicate close actions removed)"
    msg += f", {len(combined_results['errors'])} errors"
    logger.info(msg)
    
    return combined_results


def map_all_eto_to_ct(eto_valid: pd.DataFrame, equivalencies_df: pd.DataFrame, logger: Logger) -> Tuple[pd.DataFrame, List[Dict], List[Dict], Dict]:
    """
    Map all ETO enrollments to CT programs.
    Extracted from process_enrollments so it can happen before routing.
    
    Returns:
        Tuple of (mapped_df, errors_list, unmapped_detail, project_stats)
    """
    expanded_rows = []
    mapping_errors_list = []
    unmapped_projects_detail = []
    project_mapping_stats = {}
    
    for idx, row in eto_valid.iterrows():
        project_name = row['Project_Name']
        ct_programs, has_multiple, error, family_or_individual, head_of_enrollment = map_eto_to_ct_program(project_name, equivalencies_df)
        
        # Track statistics
        if project_name not in project_mapping_stats:
            project_mapping_stats[project_name] = {
                'count': 0,
                'mapped': 0,
                'unmapped': 0,
                'ct_programs': [],
                'sample_response_ids': []
            }
        
        project_mapping_stats[project_name]['count'] += 1
        if len(project_mapping_stats[project_name]['sample_response_ids']) < 3:
            project_mapping_stats[project_name]['sample_response_ids'].append(row.get('Response_ID'))
        
        if error:
            # Mapping error
            project_mapping_stats[project_name]['unmapped'] += 1
            
            row_dict = row.to_dict()
            row_dict['CT_Program_Name'] = None
            row_dict['_has_multiple_programs'] = False
            row_dict['_mapping_error'] = error
            row_dict['_family_or_individual'] = None
            row_dict['_head_of_enrollment'] = None
            mapping_errors_list.append(row_dict)
            
            unmapped_projects_detail.append({
                'ETO_Project_Name': project_name,
                'Response_ID': row.get('Response_ID'),
                'Client_ID': row.get('Client_ID'),
                'Participant_Site_Identifier': row.get('Participant_Site_Identifier'),
                'Project_Start_Date': row.get('Project_Start_Date'),
                'Project_End_Date': row.get('Project_End_Date'),
                'Funding_Source': row.get('Funding_Source'),
                'Secondary_Funding_Stream': row.get('Secondary_Funding_Stream'),
                'Reason': error,
                'Source_File': row.get('_source_file')
            })
            
        elif ct_programs:
            # Successfully mapped
            project_mapping_stats[project_name]['mapped'] += 1
            project_mapping_stats[project_name]['ct_programs'] = list(set(project_mapping_stats[project_name]['ct_programs'] + ct_programs))
            
            for ct_program in ct_programs:
                row_dict = row.to_dict()
                row_dict['CT_Program_Name'] = ct_program
                row_dict['_has_multiple_programs'] = has_multiple
                row_dict['_mapping_error'] = None
                row_dict['_family_or_individual'] = family_or_individual
                row_dict['_head_of_enrollment'] = head_of_enrollment
                expanded_rows.append(row_dict)
    
    # Create DataFrame
    if expanded_rows:
        eto_mapped = pd.DataFrame(expanded_rows)
        logger.info(f"Mapped to {len(eto_mapped):,} ETO-to-CT enrollment records (from {len(eto_valid):,} ETO enrollments)")
        if any(row['_has_multiple_programs'] for row in expanded_rows):
            multi_count = len([r for r in expanded_rows if r['_has_multiple_programs']])
            logger.info(f"  Note: {multi_count} records are part of multi-program mappings")
    else:
        eto_mapped = pd.DataFrame()
    
    if mapping_errors_list:
        logger.warning(f"Found {len(mapping_errors_list)} ETO enrollments with unmapped project names")
    
    return eto_mapped, mapping_errors_list, unmapped_projects_detail, project_mapping_stats


def process_enrollments_individual(eto_combined: pd.DataFrame,
                       ct_enrollments: pd.DataFrame,
                       ct_enrollments_all: pd.DataFrame,
                       key_df: pd.DataFrame,
                       equivalencies_df: pd.DataFrame,
                       exit_reason_mapping_df: pd.DataFrame,
                       mapping_errors: List[Dict],
                       project_stats: Dict,
                       unmapped_detail: List[Dict],
                       logger: Logger) -> Dict:
    """
    Main processing function to reconcile ETO and CT enrollments (Individual programs only).
    
    Args:
        eto_combined: Combined ETO data (already mapped to CT programs)
        ct_enrollments: CT enrollments filtered to FY26
        ct_enrollments_all: All CT enrollments (unfiltered) for checking previous enrollments
        key_df: Participant to Client ID mapping
        equivalencies_df: ETO to CT program mappings
        exit_reason_mapping_df: Exit reason mappings
        mapping_errors: Errors from mapping step
        project_stats: Project mapping statistics
        unmapped_detail: Details on unmapped projects
        logger: Logger instance
    
    Returns:
        Dictionary containing all output DataFrames including diagnostics
    """
    logger.section("PROCESSING INDIVIDUAL ENROLLMENTS")
    
    results = {
        'to_add': [],
        'to_close': [],
        'errors': mapping_errors,  # Start with mapping errors
        'qa_details': [],
        'skipped_pre_fy26': [],  # Enrollments skipped because they fall entirely before FY26
        'diagnostics': {
            'project_mapping_stats': project_stats,
            'unmapped_projects_detail': unmapped_detail
        }
    }
    
    # Client_ID already added in router, but eto_combined already has it
    # Data is already mapped - rename for clarity
    eto_mapped = eto_combined.copy()
    
    # Flag clients not in key
    clients_not_in_key = eto_mapped[eto_mapped['Client_ID'].isna()]['Participant_Site_Identifier'].unique()
    if len(clients_not_in_key) > 0:
        logger.warning(f"Found {len(clients_not_in_key)} ETO participants not in Key file")
        for participant_id in clients_not_in_key:
            records = eto_mapped[eto_mapped['Participant_Site_Identifier'] == participant_id]
            for idx, row in records.iterrows():
                # Only flag if this specific ETO enrollment overlaps FY26.
                # A pre-FY26 enrollment for an unmapped participant is historical noise
                # — no CT action would be taken anyway, so no point surfacing the error.
                start = row.get('Project_Start_Date')
                end = row.get('Project_End_Date')
                if not enrollment_overlaps_fy26(start, end):
                    continue
                results['errors'].append({
                    'Error_Type': 'Client Not in Key',
                    'Error_Severity': 'High',
                    'Client_ID': None,
                    'Participant_Site_Identifier': participant_id,
                    'Client_Name': get_client_name(row),
                    'ETO_Project_Name': row.get('Project_Name'),
                    'ETO_Response_ID': row.get('Response_ID'),
                    'ETO_Start_Date': start,
                    'ETO_End_Date': end,
                    'CT_Program_Name': row.get('CT_Program_Name'),
                    'CT_EnrollID': None,
                    'CT_Enroll_Date': None,
                    'CT_Exit_Date': None,
                    'Error_Description': f"Participant Site Identifier '{participant_id}' not found in Key file",
                    'Suggested_Resolution': 'Add client to Key file or verify Participant Site Identifier',
                    'Related_Records': None
                })
    
    # Only process records with valid Client_ID
    eto_mapped = eto_mapped[eto_mapped['Client_ID'].notna()].copy()
    logger.info(f"Processing {len(eto_mapped):,} Individual enrollments with valid Client IDs")
    
    # VALIDATION: Check for invalid date ranges
    logger.info("Validating ETO enrollment dates...")
    invalid_date_records = eto_mapped[
        (eto_mapped['Project_End_Date'].notna()) & 
        (eto_mapped['Project_End_Date'] < eto_mapped['Project_Start_Date'])
    ]
    
    if len(invalid_date_records) > 0:
        logger.warning(f"  Found {len(invalid_date_records):,} ETO records with invalid date ranges (end before start)")
        
        for idx, row in invalid_date_records.iterrows():
            results['errors'].append({
                'Error_Type': 'Invalid ETO Date Range',
                'Error_Severity': 'High',
                'Client_ID': row.get('Client_ID'),
                'Participant_Site_Identifier': row.get('Participant_Site_Identifier'),
                'Client_Name': get_client_name(row),
                'ETO_Project_Name': row.get('Project_Name'),
                'ETO_Response_ID': row.get('Response_ID'),
                'ETO_Start_Date': row.get('Project_Start_Date'),
                'ETO_End_Date': row.get('Project_End_Date'),
                'CT_Program_Name': row.get('CT_Program_Name'),
                'CT_EnrollID': None,
                'CT_Enroll_Date': None,
                'CT_Exit_Date': None,
                'Error_Description': f"Project End Date ({row.get('Project_End_Date')}) is before Project Start Date ({row.get('Project_Start_Date')}). This is invalid data.",
                'Suggested_Resolution': 'Correct the Project Start Date and/or Project End Date in ETO',
                'Related_Records': f"Response ID: {row.get('Response_ID')}"
            })
        
        # Remove invalid records from processing
        eto_mapped = eto_mapped[
            ~((eto_mapped['Project_End_Date'].notna()) & 
              (eto_mapped['Project_End_Date'] < eto_mapped['Project_Start_Date']))
        ].copy()
        logger.info(f"  Removed {len(invalid_date_records):,} invalid records. Continuing with {len(eto_mapped):,} valid records.")
    
    # Data already mapped - skip to processing
    if len(eto_mapped) == 0:
        logger.warning("No Individual enrollments to process after validation")
        return results
    
    logger.info(f"Processing {len(eto_mapped):,} Individual ETO-to-CT enrollment mappings")
    
    # Pre-group ct_enrollments_all by (Client_ID, Program) for fast O(1) lookups inside the loop
    logger.info("Pre-grouping CT enrollments for fast lookup...")
    ct_lookup_all: Dict = {}
    for (cid, prog), grp in ct_enrollments_all.groupby(['Client_ID', 'Program']):
        ct_lookup_all[(cid, prog)] = grp
    logger.info(f"  Pre-grouped {len(ct_lookup_all):,} (Client_ID, Program) combinations")
    
    # Process all mapped enrollments
    eto_to_process = eto_mapped.copy()
    
    # Group by Client_ID and CT_Program_Name
    grouped = eto_to_process.groupby(['Client_ID', 'CT_Program_Name'])
    
    logger.info(f"Processing {len(grouped)} unique client-program combinations...")
    
    processed = 0
    for (client_id, ct_program), group in grouped:
        processed += 1
        if processed % 100 == 0:
            logger.info(f"  Processed {processed}/{len(grouped)} combinations...")
        
        # Get client name
        client_name = get_client_name(group.iloc[0])
        
        # Consolidate ETO enrollments based on 30-day gap rule
        consolidated = consolidate_eto_enrollments(group)
        
        # For each consolidated enrollment, check against CT
        for consol_idx, consol in enumerate(consolidated):
            eto_enroll_date = consol['enroll_date']
            eto_exit_date = consol['exit_date']

            # Guard: if enroll_date is NaT (all ETO start dates were blank), we cannot
            # produce a valid CT enrollment. Flag as an error and skip.
            if pd.isna(eto_enroll_date):
                results['errors'].append({
                    'Error_Type': 'Individual - Missing ETO Start Date',
                    'Error_Severity': 'High',
                    'Client_ID': client_id,
                    'Participant_Site_Identifier': group.iloc[0]['Participant_Site_Identifier'],
                    'Client_Name': client_name,
                    'CT_Program_Name': ct_program,
                    'ETO_Response_ID': ', '.join([str(x) for x in consol['eto_response_ids']]),
                    'ETO_Project_Name': ', '.join([str(x) for x in set(consol['eto_project_names'])]),
                    'Error_Description': 'All ETO Project_Start_Date values for this consolidated group are blank. Cannot determine enrollment start date.',
                    'Suggested_Resolution': 'Correct the Project_Start_Date in ETO for these response IDs.'
                })
                continue
            
            # VALIDATION: Check for invalid date ranges (exit before start)
            if pd.notna(eto_exit_date) and eto_exit_date < eto_enroll_date:
                # Invalid ETO data - exit date is before start date
                qa_record = {
                    'Client_ID': client_id,
                    'Client_Name': client_name,
                    'CT_Program_Name': ct_program,
                    'ETO_Project_Names': ', '.join([str(x) for x in consol['eto_project_names']]),
                    'ETO_Response_IDs': ', '.join([str(x) for x in consol['eto_response_ids']]),
                    'ETO_Start_Dates': ', '.join([str(x) for x in consol['eto_start_dates']]),
                    'ETO_End_Dates': ', '.join([str(x) if pd.notna(x) else 'NULL' for x in consol['eto_end_dates']]),
                    'ETO_Enrollment_Count': consol['num_eto_enrollments'],
                    'Date_Gaps_Between_ETO': 'N/A',
                    'Calculated_CT_Enroll_Date': eto_enroll_date,
                    'Calculated_CT_Exit_Date': eto_exit_date,
                    'Action_Required': 'Error - Invalid ETO Dates',
                    'Date_Overlap_Check': 'Fail',
                    'Business_Rule_Applied': 'Invalid date range validation',
                    'Notes': f'ETO exit date ({eto_exit_date.date()}) is BEFORE start date ({eto_enroll_date.date()}). This is invalid data.',
                    'Existing_CT_EnrollID': None,
                    'Existing_CT_Enroll_Date': None,
                    'Existing_CT_Exit_Date': None
                }
                
                results['errors'].append({
                    'Error_Type': 'Invalid ETO Date Range',
                    'Error_Severity': 'High',
                    'Client_ID': client_id,
                    'Participant_Site_Identifier': group.iloc[0]['Participant_Site_Identifier'],
                    'Client_Name': client_name,
                    'ETO_Project_Name': ', '.join([str(x) for x in set(consol['eto_project_names'])]),
                    'ETO_Response_ID': ', '.join([str(x) for x in consol['eto_response_ids']]),
                    'ETO_Start_Date': eto_enroll_date,
                    'ETO_End_Date': eto_exit_date,
                    'CT_Program_Name': ct_program,
                    'CT_EnrollID': None,
                    'CT_Enroll_Date': None,
                    'CT_Exit_Date': None,
                    'Error_Description': f'ETO end date ({eto_exit_date.date()}) is before start date ({eto_enroll_date.date()}). This indicates corrupted data in ETO.',
                    'Suggested_Resolution': 'Correct the Project Start Date and/or Project End Date in ETO',
                    'Related_Records': f"ETO Response IDs: {', '.join([str(x) for x in consol['eto_response_ids']])}"
                })
                
                results['qa_details'].append(qa_record)
                continue  # Skip processing this invalid enrollment
            
            # Find overlapping CT enrollments
            # Use unfiltered CT data to catch enrollments from previous fiscal years
            ct_overlapping = find_overlapping_ct_enrollments(
                ct_enrollments_all, client_id, ct_program, eto_enroll_date, eto_exit_date,
                ct_lookup=ct_lookup_all
            )
            
            # Also check for CT enrollments that ended just before ETO starts (sequential)
            # This handles cases where CT closed early and we need to create a continuation
            # Use unfiltered CT data to find enrollments from previous fiscal years
            _ct_client_prog = ct_lookup_all.get((client_id, ct_program), pd.DataFrame())
            ct_sequential = _ct_client_prog[
                _ct_client_prog['Exit_Date'].notna() &
                (_ct_client_prog['Exit_Date'] < eto_enroll_date)
            ].copy() if not _ct_client_prog.empty else pd.DataFrame()
            
            # Initialize qa_record with all identity fields now so every downstream
            # branch (sequential check, overlap check, normal path) has a valid dict.
            # Date_Gaps_Between_ETO is recalculated below and updated in-place.
            qa_record = {
                'Client_ID': client_id,
                'Client_Name': client_name,
                'CT_Program_Name': ct_program,
                'ETO_Project_Names': ', '.join([str(x) for x in consol['eto_project_names']]),
                'ETO_Response_IDs': ', '.join([str(x) for x in consol['eto_response_ids']]),
                'ETO_Start_Dates': ', '.join([str(x) for x in consol['eto_start_dates']]),
                'ETO_End_Dates': ', '.join([str(x) if pd.notna(x) else 'NULL' for x in consol['eto_end_dates']]),
                'ETO_Enrollment_Count': consol['num_eto_enrollments'],
                'Date_Gaps_Between_ETO': 'N/A',
                'Calculated_CT_Enroll_Date': eto_enroll_date,
                'Calculated_CT_Exit_Date': eto_exit_date if pd.notna(eto_exit_date) else None,
                'Action_Required': None,
                'Date_Overlap_Check': None,
                'Business_Rule_Applied': None,
                'Notes': None,
                'Existing_CT_EnrollID': None,
                'Existing_CT_Enroll_Date': None,
                'Existing_CT_Exit_Date': None,
            }

            if len(ct_overlapping) == 0 and len(ct_sequential) > 0:
                # Find the latest closed CT enrollment
                latest_ct = ct_sequential.sort_values('Exit_Date', ascending=False).iloc[0]
                latest_ct_exit = latest_ct['Exit_Date']
                
                # Check if this CT enrollment should logically continue with the ETO data
                # Calculate gap between CT exit and ETO start
                gap_days = (eto_enroll_date - latest_ct_exit).days
                
                # Only treat as sequential if gap is small (≤30 days) to suggest true continuity
                # For larger gaps, treat as separate enrollments
                if gap_days <= 30 and pd.notna(eto_exit_date):
                    # Small gap, ETO closed — create continuation enrollment starting day after CT exit
                    new_enroll_date = latest_ct_exit + pd.Timedelta(days=1)
                    
                    # Only add if enrollment overlaps with FY26
                    if enrollment_overlaps_fy26(new_enroll_date, eto_exit_date):
                        # Create enrollment starting day after CT exit (continuity)
                        qa_record['Action_Required'] = 'Add (continuation after closed enrollment)'
                        qa_record['Existing_CT_EnrollID'] = latest_ct['EnrollID']
                        qa_record['Existing_CT_Enroll_Date'] = latest_ct['Enroll_Date']
                        qa_record['Existing_CT_Exit_Date'] = latest_ct_exit
                        qa_record['Date_Overlap_Check'] = 'Sequential - small gap (≤30 days)'
                        qa_record['Business_Rule_Applied'] = 'Create continuation enrollment after closed CT'
                        qa_record['Notes'] = f'CT closed on {latest_ct_exit.date()}, ETO starts {eto_enroll_date.date()} (gap: {gap_days} days). Small gap suggests continuity. Creating from {new_enroll_date.date()}'
                        
                        # Check if the new enrollment would overlap with any existing CT enrollments
                        new_enrollment_overlaps = find_overlapping_ct_enrollments(
                            ct_enrollments_all, client_id, ct_program,
                            new_enroll_date, eto_exit_date,
                            ct_lookup=ct_lookup_all
                        )
                        
                        if len(new_enrollment_overlaps) > 0:
                            # New enrollment would overlap - create error instead of add
                            qa_record['Action_Required'] = 'Error - New Enrollment Would Overlap'
                            qa_record['Date_Overlap_Check'] = 'Fail - Overlap Detected'
                            qa_record['Business_Rule_Applied'] = 'Prevent overlapping enrollments'
                            qa_record['Notes'] = f'Cannot create new enrollment from {new_enroll_date.date()} - would overlap with existing CT enrollment(s)'
                            
                            results['errors'].append({
                                'Error_Type': 'Individual - New Enrollment Would Overlap',
                                'Error_Severity': 'High',
                                'Client_ID': client_id,
                                'Participant_Site_Identifier': group.iloc[0]['Participant_Site_Identifier'],
                                'Client_Name': client_name,
                                'CT_Program_Name': ct_program,
                                'ETO_Start_Date': eto_enroll_date,
                                'ETO_End_Date': eto_exit_date,
                                'Proposed_New_Enroll_Date': new_enroll_date,
                                'Proposed_New_Exit_Date': eto_exit_date,
                                'Conflicting_CT_EnrollID': ', '.join([str(x) for x in new_enrollment_overlaps['EnrollID'].tolist()]),
                                'Conflicting_CT_Enroll_Date': ', '.join([str(x) for x in new_enrollment_overlaps['Enroll_Date'].tolist()]),
                                'Conflicting_CT_Exit_Date': ', '.join([str(x) if pd.notna(x) else 'NULL' for x in new_enrollment_overlaps['Exit_Date'].tolist()]),
                                'Error_Description': f'Proposed new enrollment would overlap with {len(new_enrollment_overlaps)} existing CT enrollment(s)',
                                'Suggested_Resolution': 'Manually review and consolidate CT enrollments, or adjust/close conflicting enrollment before adding new one'
                            })
                        else:
                            # Safe to add - no overlaps
                            # Determine exit reason if this enrollment has an exit date
                            if pd.notna(eto_exit_date):
                                exit_reason_data = determine_ct_exit_reason(
                                    eto_projects=consol['eto_project_names'],
                                    eto_end_dates=consol['eto_end_dates'],
                                    eto_end_reasons=consol.get('eto_end_reasons', []),
                                    eto_end_reasons_other=consol.get('eto_end_reasons_other', []),
                                    ct_program_name=ct_program,
                                    exit_reason_mapping_df=exit_reason_mapping_df,
                                    is_special_rule=False
                                )
                            else:
                                exit_reason_data = {
                                    'Exit_Reason': '',
                                    'Close_Out_Calculation': '',
                                    'Project_End_Reason___Other': ''
                                }
                            
                            results['to_add'].append({
                                'Action': 'Add Individual Enrollment',
                                'Client_ID': client_id,
                                'Participant_Site_Identifier': group.iloc[0]['Participant_Site_Identifier'],
                                'Client_Name': client_name,
                                'Alien_Number': group.iloc[0].get('Alien_Number'),
                                'FamilyAcct': '',
                                'CT_Program_Name': ct_program,
                                'Enroll_Date': new_enroll_date,
                                'Exit_Date': eto_exit_date,
                                'Exit_Reason': exit_reason_data['Exit_Reason'],
                                'ETO_Project_End_Reason': exit_reason_data.get('ETO_Project_End_Reason'),
                                'Project_End_Reason___Other': exit_reason_data['Project_End_Reason___Other'],
                                'Close_Out_Calculation': exit_reason_data['Close_Out_Calculation'],
                                'Head_of_Enrollment': 'Individual',
                                'Source': 'Individual ETO Consolidation',
                                'Source_ETO_Project_Name': ', '.join([str(x) for x in set(consol['eto_project_names'])]) + f' (Continuation after CT closed {latest_ct_exit.date()}, gap: {gap_days} days)',
                                'Source_ETO_Response_IDs': ', '.join([str(x) for x in consol['eto_response_ids']]),
                                'Earliest_ETO_Start_Date': min(consol['eto_start_dates']),
                                'Latest_ETO_End_Date': eto_exit_date,
                                'Number_of_ETO_Enrollments_Consolidated': consol['num_eto_enrollments'],
                                'Calculation_Notes': f'Continuation enrollment created starting day after previous CT exit ({latest_ct_exit.date()}) due to small gap ({gap_days} days). ETO data: {eto_enroll_date.date()} to {eto_exit_date.date()}. Consolidated from {consol["num_eto_enrollments"]} ETO enrollments.'
                            })
                    else:
                        # Enrollment entirely before FY26 - skip
                        qa_record['Action_Required'] = 'None (Before FY26)'
                        qa_record['Existing_CT_EnrollID'] = latest_ct['EnrollID']
                        qa_record['Existing_CT_Enroll_Date'] = latest_ct['Enroll_Date']
                        qa_record['Existing_CT_Exit_Date'] = latest_ct_exit
                        qa_record['Date_Overlap_Check'] = 'N/A - Before FY26'
                        qa_record['Business_Rule_Applied'] = 'Skip - enrollment entirely before FY26'
                        qa_record['Notes'] = f'CT closed on {latest_ct_exit.date()}, ETO starts {eto_enroll_date.date()} (gap: {gap_days} days). Proposed continuation from {new_enroll_date.date()} to {eto_exit_date.date()} falls entirely before FY26. Skipped.'
                        results['skipped_pre_fy26'].append({
                            'Type': 'Individual',
                            'Skip_Reason': 'Before FY26 - Small Gap Continuation',
                            'Client_ID': client_id,
                            'Client_Name': client_name,
                            'Participant_Site_Identifier': group.iloc[0]['Participant_Site_Identifier'],
                            'CT_Program_Name': ct_program,
                            'ETO_Project_Name': ', '.join([str(x) for x in set(consol['eto_project_names'])]),
                            'ETO_Response_IDs': ', '.join([str(x) for x in consol['eto_response_ids']]),
                            'ETO_Enroll_Date': eto_enroll_date,
                            'ETO_Exit_Date': eto_exit_date if pd.notna(eto_exit_date) else None,
                            'Proposed_Enroll_Date': new_enroll_date,
                            'Proposed_Exit_Date': eto_exit_date if pd.notna(eto_exit_date) else None,
                            'Prior_CT_EnrollID': latest_ct['EnrollID'],
                            'Prior_CT_Exit_Date': latest_ct_exit,
                            'Gap_Days': gap_days,
                            'FY26_Start': FY26_START,
                            'FY26_End': FY26_END,
                            'Notes': f'CT closed on {latest_ct_exit.date()}, proposed continuation from {new_enroll_date.date()} to {eto_exit_date.date()} falls entirely before FY26 ({FY26_START.date()}). Gap was {gap_days} days (≤30). Too late to update.'
                        })
                    
                    # Skip the normal "no overlap" processing below
                    results['qa_details'].append(qa_record)
                    continue
                elif gap_days <= 30 and pd.isna(eto_exit_date):
                    # Small gap, ETO still open — create continuation enrollment with no exit date
                    new_enroll_date = latest_ct_exit + pd.Timedelta(days=1)
                    if enrollment_overlaps_fy26(new_enroll_date, pd.NaT):
                        new_enrollment_overlaps = find_overlapping_ct_enrollments(
                            ct_enrollments_all, client_id, ct_program,
                            new_enroll_date, pd.NaT,
                            ct_lookup=ct_lookup_all
                        )
                        if len(new_enrollment_overlaps) > 0:
                            qa_record['Action_Required'] = 'Error - New Enrollment Would Overlap'
                            qa_record['Date_Overlap_Check'] = 'Fail - Overlap Detected'
                            qa_record['Business_Rule_Applied'] = 'Prevent overlapping enrollments'
                            qa_record['Notes'] = f'Cannot create continuation from {new_enroll_date.date()} - would overlap with existing CT enrollment(s)'
                            results['errors'].append({
                                'Error_Type': 'Individual - New Enrollment Would Overlap',
                                'Error_Severity': 'High',
                                'Client_ID': client_id,
                                'Participant_Site_Identifier': group.iloc[0]['Participant_Site_Identifier'],
                                'Client_Name': client_name,
                                'CT_Program_Name': ct_program,
                                'ETO_Start_Date': eto_enroll_date,
                                'ETO_End_Date': None,
                                'Proposed_New_Enroll_Date': new_enroll_date,
                                'Proposed_New_Exit_Date': None,
                                'Conflicting_CT_EnrollID': ', '.join([str(x) for x in new_enrollment_overlaps['EnrollID'].tolist()]),
                                'Conflicting_CT_Enroll_Date': ', '.join([str(x) for x in new_enrollment_overlaps['Enroll_Date'].tolist()]),
                                'Conflicting_CT_Exit_Date': ', '.join([str(x) if pd.notna(x) else 'NULL' for x in new_enrollment_overlaps['Exit_Date'].tolist()]),
                                'Error_Description': 'Proposed open continuation enrollment would overlap with existing CT enrollment(s)',
                                'Suggested_Resolution': 'Manually review CT enrollments for this client'
                            })
                        else:
                            qa_record['Action_Required'] = 'Add (open continuation after closed enrollment)'
                            qa_record['Existing_CT_EnrollID'] = latest_ct['EnrollID']
                            qa_record['Existing_CT_Enroll_Date'] = latest_ct['Enroll_Date']
                            qa_record['Existing_CT_Exit_Date'] = latest_ct_exit
                            qa_record['Date_Overlap_Check'] = 'Sequential - small gap (≤30 days), ETO open'
                            qa_record['Business_Rule_Applied'] = 'Create open continuation enrollment after closed CT'
                            qa_record['Notes'] = f'CT closed on {latest_ct_exit.date()}, ETO open (gap: {gap_days} days). Creating open enrollment from {new_enroll_date.date()}.'
                            results['to_add'].append({
                                'Action': 'Add Individual Enrollment',
                                'Client_ID': client_id,
                                'Participant_Site_Identifier': group.iloc[0]['Participant_Site_Identifier'],
                                'Client_Name': client_name,
                                'Alien_Number': group.iloc[0].get('Alien_Number'),
                                'FamilyAcct': '',
                                'CT_Program_Name': ct_program,
                                'Enroll_Date': new_enroll_date,
                                'Exit_Date': None,
                                'Exit_Reason': '',
                                'ETO_Project_End_Reason': None,
                                'Project_End_Reason___Other': '',
                                'Close_Out_Calculation': '',
                                'Head_of_Enrollment': 'Individual',
                                'Source': 'Individual ETO Consolidation',
                                'Source_ETO_Project_Name': ', '.join([str(x) for x in set(consol['eto_project_names'])]),
                                'Source_ETO_Response_IDs': ', '.join([str(x) for x in consol['eto_response_ids']]),
                                'Earliest_ETO_Start_Date': min(consol['eto_start_dates']),
                                'Latest_ETO_End_Date': None,
                                'Number_of_ETO_Enrollments_Consolidated': consol['num_eto_enrollments'],
                                'Calculation_Notes': f'Open continuation enrollment from {new_enroll_date.date()} (day after CT exit {latest_ct_exit.date()}). ETO still open. Gap was {gap_days} days.'
                            })
                    results['qa_details'].append(qa_record)
                    continue
                elif gap_days > 30 and pd.notna(eto_exit_date):
                    # Large gap - create enrollment only for ETO-covered period (don't fill gap)
                    # Use ETO start date (don't fill the gap)
                    new_enroll_date = eto_enroll_date
                    
                    # Only add if enrollment overlaps with FY26
                    if enrollment_overlaps_fy26(new_enroll_date, eto_exit_date):
                        qa_record['Action_Required'] = 'Add (new enrollment after gap)'
                        qa_record['Existing_CT_EnrollID'] = latest_ct['EnrollID']
                        qa_record['Existing_CT_Enroll_Date'] = latest_ct['Enroll_Date']
                        qa_record['Existing_CT_Exit_Date'] = latest_ct_exit
                        qa_record['Date_Overlap_Check'] = 'Sequential - large gap (>30 days)'
                        qa_record['Business_Rule_Applied'] = 'Create enrollment for ETO period only (do not fill gap)'
                        qa_record['Notes'] = f'CT closed on {latest_ct_exit.date()}, ETO starts {eto_enroll_date.date()} (gap: {gap_days} days). Large gap - creating enrollment only for ETO-covered period.'
                        
                        # Check if the new enrollment would overlap with any existing CT enrollments
                        new_enrollment_overlaps = find_overlapping_ct_enrollments(
                            ct_enrollments_all, client_id, ct_program,
                            new_enroll_date, eto_exit_date,
                            ct_lookup=ct_lookup_all
                        )
                        
                        if len(new_enrollment_overlaps) > 0:
                            # New enrollment would overlap - create error instead
                            qa_record['Action_Required'] = 'Error - New Enrollment Would Overlap'
                            qa_record['Date_Overlap_Check'] = 'Fail - Overlap Detected'
                            qa_record['Business_Rule_Applied'] = 'Prevent overlapping enrollments'
                            qa_record['Notes'] = f'Cannot create new enrollment from {new_enroll_date.date()} - would overlap with existing CT enrollment(s)'
                            
                            results['errors'].append({
                                'Error_Type': 'Individual - New Enrollment Would Overlap',
                                'Error_Severity': 'High',
                                'Client_ID': client_id,
                                'Participant_Site_Identifier': group.iloc[0]['Participant_Site_Identifier'],
                                'Client_Name': client_name,
                                'CT_Program_Name': ct_program,
                                'ETO_Start_Date': eto_enroll_date,
                                'ETO_End_Date': eto_exit_date,
                                'Proposed_New_Enroll_Date': new_enroll_date,
                                'Proposed_New_Exit_Date': eto_exit_date,
                                'Conflicting_CT_EnrollID': ', '.join([str(x) for x in new_enrollment_overlaps['EnrollID'].tolist()]),
                                'Conflicting_CT_Enroll_Date': ', '.join([str(x) for x in new_enrollment_overlaps['Enroll_Date'].tolist()]),
                                'Conflicting_CT_Exit_Date': ', '.join([str(x) if pd.notna(x) else 'NULL' for x in new_enrollment_overlaps['Exit_Date'].tolist()]),
                                'Error_Description': f'Proposed new enrollment (large gap case) would overlap with {len(new_enrollment_overlaps)} existing CT enrollment(s)',
                                'Suggested_Resolution': 'Manually review and consolidate CT enrollments, or adjust/close conflicting enrollment before adding new one'
                            })
                        else:
                            # Safe to add - no overlaps
                            # Determine exit reason if this enrollment has an exit date
                            if pd.notna(eto_exit_date):
                                exit_reason_data = determine_ct_exit_reason(
                                    eto_projects=consol['eto_project_names'],
                                    eto_end_dates=consol['eto_end_dates'],
                                    eto_end_reasons=consol.get('eto_end_reasons', []),
                                    eto_end_reasons_other=consol.get('eto_end_reasons_other', []),
                                    ct_program_name=ct_program,
                                    exit_reason_mapping_df=exit_reason_mapping_df,
                                    is_special_rule=False
                                )
                            else:
                                exit_reason_data = {
                                    'Exit_Reason': '',
                                    'Close_Out_Calculation': '',
                                    'Project_End_Reason___Other': ''
                                }
                            results['to_add'].append({
                                'Action': 'Add Individual Enrollment',
                                'Client_ID': client_id,
                                'Participant_Site_Identifier': group.iloc[0]['Participant_Site_Identifier'],
                                'Client_Name': client_name,
                                'Alien_Number': group.iloc[0].get('Alien_Number'),
                                'FamilyAcct': '',
                                'CT_Program_Name': ct_program,
                                'Enroll_Date': new_enroll_date,
                                'Exit_Date': eto_exit_date,
                                'Exit_Reason': exit_reason_data['Exit_Reason'],
                                'ETO_Project_End_Reason': exit_reason_data.get('ETO_Project_End_Reason'),
                                'Project_End_Reason___Other': exit_reason_data['Project_End_Reason___Other'],
                                'Close_Out_Calculation': exit_reason_data['Close_Out_Calculation'],
                                'Head_of_Enrollment': 'Individual',
                                'Source': 'Individual ETO Consolidation',
                                'Source_ETO_Project_Name': ', '.join([str(x) for x in set(consol['eto_project_names'])]) + f' (After CT closed {latest_ct_exit.date()}, gap: {gap_days} days)',
                                'Source_ETO_Response_IDs': ', '.join([str(x) for x in consol['eto_response_ids']]),
                                'Earliest_ETO_Start_Date': min(consol['eto_start_dates']),
                                'Latest_ETO_End_Date': eto_exit_date,
                                'Number_of_ETO_Enrollments_Consolidated': consol['num_eto_enrollments'],
                                'Calculation_Notes': f'New enrollment for ETO-covered period only. Previous CT closed {latest_ct_exit.date()}, gap of {gap_days} days to ETO start. Not filling gap - no ETO data for that period. ETO data: {eto_enroll_date.date()} to {eto_exit_date.date()}. Consolidated from {consol["num_eto_enrollments"]} ETO enrollments.'
                            })
                    else:
                        # Enrollment entirely before FY26 - skip
                        qa_record['Action_Required'] = 'None (Before FY26)'
                        qa_record['Existing_CT_EnrollID'] = latest_ct['EnrollID']
                        qa_record['Existing_CT_Enroll_Date'] = latest_ct['Enroll_Date']
                        qa_record['Existing_CT_Exit_Date'] = latest_ct_exit
                        qa_record['Date_Overlap_Check'] = 'N/A - Before FY26'
                        qa_record['Business_Rule_Applied'] = 'Skip - enrollment entirely before FY26'
                        qa_record['Notes'] = f'Enrollment would be {new_enroll_date.date()} to {eto_exit_date.date()}, entirely before FY26. Too late to update.'
                        results['skipped_pre_fy26'].append({
                            'Type': 'Individual',
                            'Skip_Reason': 'Before FY26 - Large Gap New Enrollment',
                            'Client_ID': client_id,
                            'Client_Name': client_name,
                            'Participant_Site_Identifier': group.iloc[0]['Participant_Site_Identifier'],
                            'CT_Program_Name': ct_program,
                            'ETO_Project_Name': ', '.join([str(x) for x in set(consol['eto_project_names'])]),
                            'ETO_Response_IDs': ', '.join([str(x) for x in consol['eto_response_ids']]),
                            'ETO_Enroll_Date': eto_enroll_date,
                            'ETO_Exit_Date': eto_exit_date if pd.notna(eto_exit_date) else None,
                            'Proposed_Enroll_Date': new_enroll_date,
                            'Proposed_Exit_Date': eto_exit_date if pd.notna(eto_exit_date) else None,
                            'Prior_CT_EnrollID': latest_ct['EnrollID'],
                            'Prior_CT_Exit_Date': latest_ct_exit,
                            'Gap_Days': gap_days,
                            'FY26_Start': FY26_START,
                            'FY26_End': FY26_END,
                            'Notes': f'CT closed on {latest_ct_exit.date()}, proposed new enrollment from {new_enroll_date.date()} to {eto_exit_date.date()} falls entirely before FY26 ({FY26_START.date()}). Gap was {gap_days} days (>30). Too late to update.'
                        })
                    
                    # Skip the normal "no overlap" processing below
                    results['qa_details'].append(qa_record)
                    continue
            
            
            # Calculate gaps between ETO enrollments and update qa_record
            eto_end_dates_sorted = sorted([x for x in consol['eto_end_dates'] if pd.notna(x)])
            eto_start_dates_sorted = sorted(consol['eto_start_dates'])

            date_gaps = []
            if len(eto_end_dates_sorted) > 0 and len(eto_start_dates_sorted) > 1:
                for i in range(len(eto_end_dates_sorted)):
                    if i + 1 < len(eto_start_dates_sorted):
                        gap = (eto_start_dates_sorted[i + 1] - eto_end_dates_sorted[i]).days
                        date_gaps.append(gap)

            qa_record['Date_Gaps_Between_ETO'] = ', '.join([str(g) for g in date_gaps]) if date_gaps else 'N/A'

            if len(ct_overlapping) == 0:
                # No CT enrollment exists - check if we should add it
                # Only add if the consolidated enrollment overlaps with FY26
                is_in_fy26 = (
                    (eto_enroll_date <= FY26_END) and 
                    ((pd.isna(eto_exit_date)) or (eto_exit_date >= FY26_START))
                )
                
                if is_in_fy26:
                    # Add to ClientTrack
                    qa_record['Action_Required'] = 'Add'
                    qa_record['Existing_CT_EnrollID'] = None
                    qa_record['Existing_CT_Enroll_Date'] = None
                    qa_record['Existing_CT_Exit_Date'] = None
                    qa_record['Date_Overlap_Check'] = 'N/A - No CT enrollment exists'
                    qa_record['Business_Rule_Applied'] = 'Add new CT enrollment (FY26)'
                    
                    # Determine gap information for notes
                    if len(consolidated) > 1:
                        if consol_idx == 0:
                            qa_record['Notes'] = f'Consolidated from {consol["num_eto_enrollments"]} ETO enrollment(s). Part of {len(consolidated)} separate CT enrollments due to >30 day gaps.'
                        else:
                            prev_consol = consolidated[consol_idx - 1]
                            if pd.notna(prev_consol['exit_date']):
                                gap_days = (eto_enroll_date - prev_consol['exit_date']).days
                                qa_record['Notes'] = f'Consolidated from {consol["num_eto_enrollments"]} ETO enrollment(s). Gap of {gap_days} days from previous enrollment.'
                            else:
                                qa_record['Notes'] = f'Consolidated from {consol["num_eto_enrollments"]} ETO enrollment(s). Previous enrollment still open.'
                    else:
                        qa_record['Notes'] = f'Consolidated from {consol["num_eto_enrollments"]} ETO enrollment(s)'
                    
                    # Determine exit reason if this enrollment has an exit date
                    if pd.notna(eto_exit_date):
                        exit_reason_data = determine_ct_exit_reason(
                            eto_projects=consol['eto_project_names'],
                            eto_end_dates=consol['eto_end_dates'],
                            eto_end_reasons=consol.get('eto_end_reasons', []),
                            eto_end_reasons_other=consol.get('eto_end_reasons_other', []),
                            ct_program_name=ct_program,
                            exit_reason_mapping_df=exit_reason_mapping_df,
                            is_special_rule=False
                        )
                    else:
                        exit_reason_data = {
                            'Exit_Reason': '',
                            'Close_Out_Calculation': '',
                            'Project_End_Reason___Other': ''
                        }
                    results['to_add'].append({
                        'Action': 'Add Individual Enrollment',
                        'Client_ID': client_id,
                        'Participant_Site_Identifier': group.iloc[0]['Participant_Site_Identifier'],
                        'Client_Name': client_name,
                        'Alien_Number': group.iloc[0].get('Alien_Number'),
                        'FamilyAcct': '',  # Empty string instead of None for clarity in Excel
                        'CT_Program_Name': ct_program,
                        'Enroll_Date': eto_enroll_date,
                        'Exit_Date': eto_exit_date if pd.notna(eto_exit_date) else None,
                        'Exit_Reason': exit_reason_data['Exit_Reason'],
                        'ETO_Project_End_Reason': exit_reason_data.get('ETO_Project_End_Reason'),
                        'Project_End_Reason___Other': exit_reason_data['Project_End_Reason___Other'],
                        'Close_Out_Calculation': exit_reason_data['Close_Out_Calculation'],
                        'Head_of_Enrollment': 'Individual',
                        'Source': 'Individual ETO Consolidation',
                        'Source_ETO_Project_Name': ', '.join([str(x) for x in set(consol['eto_project_names'])]),
                        'Source_ETO_Response_IDs': ', '.join([str(x) for x in consol['eto_response_ids']]),
                        'Earliest_ETO_Start_Date': min(consol['eto_start_dates']),
                        'Latest_ETO_End_Date': max([x for x in consol['eto_end_dates'] if pd.notna(x)], default=None),
                        'Number_of_ETO_Enrollments_Consolidated': consol['num_eto_enrollments'],
                        'Calculation_Notes': f'Consolidated from {consol["num_eto_enrollments"]} ETO enrollments with gaps ≤30 days'
                    })
                else:
                    # Outside FY26 - don't add, but note it
                    qa_record['Action_Required'] = 'None (Outside FY26)'
                    qa_record['Existing_CT_EnrollID'] = None
                    qa_record['Existing_CT_Enroll_Date'] = None
                    qa_record['Existing_CT_Exit_Date'] = None
                    qa_record['Date_Overlap_Check'] = 'N/A - Outside FY26'
                    qa_record['Business_Rule_Applied'] = 'Do not add - enrollment outside FY26 date range'
                    qa_record['Notes'] = f'ETO enrollment from {eto_enroll_date.date()} to {eto_exit_date.date() if pd.notna(eto_exit_date) else "ongoing"} - outside FY26 period'
                    results['skipped_pre_fy26'].append({
                        'Type': 'Individual',
                        'Skip_Reason': 'Outside FY26 - No CT Exists',
                        'Client_ID': client_id,
                        'Client_Name': client_name,
                        'Participant_Site_Identifier': group.iloc[0]['Participant_Site_Identifier'],
                        'CT_Program_Name': ct_program,
                        'ETO_Project_Name': ', '.join([str(x) for x in set(consol['eto_project_names'])]),
                        'ETO_Response_IDs': ', '.join([str(x) for x in consol['eto_response_ids']]),
                        'ETO_Enroll_Date': eto_enroll_date,
                        'ETO_Exit_Date': eto_exit_date if pd.notna(eto_exit_date) else None,
                        'Proposed_Enroll_Date': eto_enroll_date,
                        'Proposed_Exit_Date': eto_exit_date if pd.notna(eto_exit_date) else None,
                        'FY26_Start': FY26_START,
                        'FY26_End': FY26_END,
                        'Notes': f'ETO enrollment from {eto_enroll_date.date()} to {eto_exit_date.date() if pd.notna(eto_exit_date) else "ongoing"} does not overlap FY26 ({FY26_START.date()} – {FY26_END.date()}). No CT enrollment exists.'
                    })
                
            elif len(ct_overlapping) == 1:
                # Exactly one CT enrollment overlaps - check if it needs updating
                ct_row = ct_overlapping.iloc[0]
                ct_enroll_date = ct_row['Enroll_Date']
                ct_exit_date = ct_row['Exit_Date']
                
                qa_record['Existing_CT_EnrollID'] = ct_row['EnrollID']
                qa_record['Existing_CT_Enroll_Date'] = ct_enroll_date
                qa_record['Existing_CT_Exit_Date'] = ct_exit_date if pd.notna(ct_exit_date) else None
                
                # Check if dates are correct
                needs_closure = False
                needs_start_adjustment = False
                update_reason = []
                
                # Check start date (should be on or before earliest ETO start)
                if ct_enroll_date.date() > eto_enroll_date.date():
                    needs_start_adjustment = True
                    update_reason.append(f'CT start date ({ct_enroll_date.date()}) is after ETO start date ({eto_enroll_date.date()})')
                
                # Check exit date
                if pd.notna(eto_exit_date):
                    # ETO has exit date
                    if pd.isna(ct_exit_date):
                        # CT is still open, needs to be closed
                        needs_closure = True
                        update_reason.append(f'CT enrollment is open but should be closed on {eto_exit_date.date()}')
                    elif ct_exit_date.date() != eto_exit_date.date():
                        # CT has wrong exit date (compare date only, ignore time)
                        # Check if CT is closed before ETO ends - if so, create new enrollment instead of updating
                        if ct_exit_date.date() < eto_exit_date.date():
                            # CT closed too early - can't reopen due to data validation limitations
                            new_enroll_date = ct_exit_date + pd.Timedelta(days=1)

                            # Guard: if new_enroll_date >= eto_exit_date, the enrollment
                            # would be zero or negative duration — CT won't accept it.
                            # Only flag as an error if the 1-day difference straddles the
                            # FY26 boundary (one date pre-FY26, the other in FY26), since
                            # that's the only case where the discrepancy is actually meaningful.
                            # Otherwise silently skip — it's just rounding noise.
                            if new_enroll_date.date() >= eto_exit_date.date():
                                crosses_fy26 = (ct_exit_date < FY26_START) != (eto_exit_date < FY26_START)
                                if crosses_fy26:
                                    qa_record['Action_Required'] = 'Error - Zero Duration Enrollment'
                                    qa_record['Date_Overlap_Check'] = 'Fail - Zero or negative duration'
                                    qa_record['Business_Rule_Applied'] = 'Prevent zero-duration enrollment'
                                    qa_record['Notes'] = f'CT closed on {ct_exit_date.date()}, ETO ends on {eto_exit_date.date()}. 1-day difference crosses FY26 boundary — manual review required.'
                                    results['errors'].append({
                                        'Error_Type': 'Individual - Zero Duration Enrollment',
                                        'Error_Severity': 'Medium',
                                        'Client_ID': client_id,
                                        'Participant_Site_Identifier': group.iloc[0]['Participant_Site_Identifier'],
                                        'Client_Name': client_name,
                                        'CT_Program_Name': ct_program,
                                        'CT_EnrollID': ct_row['EnrollID'],
                                        'CT_Exit_Date': ct_exit_date,
                                        'ETO_Exit_Date': eto_exit_date,
                                        'Proposed_Enroll_Date': new_enroll_date,
                                        'Error_Description': f'CT closed on {ct_exit_date.date()}, ETO ended {eto_exit_date.date()} — 1-day difference crosses FY26 boundary. Cannot auto-create zero-duration enrollment.',
                                        'Suggested_Resolution': 'Manually review — determine whether CT or ETO close date is correct across the FY26 boundary.'
                                    })
                                    results['qa_details'].append(qa_record)
                                else:
                                    qa_record['Action_Required'] = 'None (Zero Duration - Within Same FY)'
                                    qa_record['Date_Overlap_Check'] = 'Skip - zero duration, no FY boundary impact'
                                    qa_record['Business_Rule_Applied'] = 'Silent skip - 1-day difference does not cross FY26 boundary'
                                    qa_record['Notes'] = f'CT closed on {ct_exit_date.date()}, ETO ends on {eto_exit_date.date()}. 1-day difference within same fiscal period — no action needed.'
                                    results['qa_details'].append(qa_record)
                                continue
                            
                            # Only add if new enrollment overlaps with FY26
                            if enrollment_overlaps_fy26(new_enroll_date, eto_exit_date):
                                # Create new enrollment starting day after CT exit
                                qa_record['Action_Required'] = 'Add (after closed enrollment)'
                                qa_record['Date_Overlap_Check'] = 'CT closed early'
                                qa_record['Business_Rule_Applied'] = 'Create new enrollment after closed CT (data validation limitation)'
                                qa_record['Notes'] = f'CT closed on {ct_exit_date.date()} but ETO continues to {eto_exit_date.date()}. Creating new enrollment from {new_enroll_date.date()}'
                                
                                # Determine exit reason
                                
                                # Check if the new enrollment would overlap with any existing CT enrollments
                                new_enrollment_overlaps = find_overlapping_ct_enrollments(
                                    ct_enrollments_all, client_id, ct_program,
                                    new_enroll_date, eto_exit_date,
                                    ct_lookup=ct_lookup_all
                                )
                                
                                if len(new_enrollment_overlaps) > 0:
                                    # New enrollment would overlap - create error instead
                                    qa_record['Action_Required'] = 'Error - New Enrollment Would Overlap'
                                    qa_record['Date_Overlap_Check'] = 'Fail - Overlap Detected'
                                    qa_record['Business_Rule_Applied'] = 'Prevent overlapping enrollments'
                                    qa_record['Notes'] = f'Cannot create new enrollment from {new_enroll_date.date()} - would overlap with existing CT enrollment(s)'
                                    
                                    results['errors'].append({
                                        'Error_Type': 'Individual - New Enrollment Would Overlap',
                                        'Error_Severity': 'High',
                                        'Client_ID': client_id,
                                        'Participant_Site_Identifier': group.iloc[0]['Participant_Site_Identifier'],
                                        'Client_Name': client_name,
                                        'CT_Program_Name': ct_program,
                                        'ETO_Start_Date': eto_enroll_date,
                                        'ETO_End_Date': eto_exit_date,
                                        'Proposed_New_Enroll_Date': new_enroll_date,
                                        'Proposed_New_Exit_Date': eto_exit_date,
                                        'Conflicting_CT_EnrollID': ', '.join([str(x) for x in new_enrollment_overlaps['EnrollID'].tolist()]),
                                        'Conflicting_CT_Enroll_Date': ', '.join([str(x) for x in new_enrollment_overlaps['Enroll_Date'].tolist()]),
                                        'Conflicting_CT_Exit_Date': ', '.join([str(x) if pd.notna(x) else 'NULL' for x in new_enrollment_overlaps['Exit_Date'].tolist()]),
                                        'Error_Description': f'Proposed new enrollment (CT closed early case) would overlap with {len(new_enrollment_overlaps)} existing CT enrollment(s)',
                                        'Suggested_Resolution': 'Manually review and consolidate CT enrollments, or adjust/close conflicting enrollment before adding new one'
                                    })
                                else:
                                    # Safe to add - no overlaps
                                    # Determine exit reason if this enrollment has an exit date
                                    if pd.notna(eto_exit_date):
                                        exit_reason_data = determine_ct_exit_reason(
                                            eto_projects=consol['eto_project_names'],
                                            eto_end_dates=consol['eto_end_dates'],
                                            eto_end_reasons=consol.get('eto_end_reasons', []),
                                            eto_end_reasons_other=consol.get('eto_end_reasons_other', []),
                                            ct_program_name=ct_program,
                                            exit_reason_mapping_df=exit_reason_mapping_df,
                                            is_special_rule=False
                                        )
                                    else:
                                        exit_reason_data = {
                                            'Exit_Reason': '',
                                            'Close_Out_Calculation': '',
                                            'Project_End_Reason___Other': ''
                                        }
                                    
                                    results['to_add'].append({
                                    'Action': 'Add Individual Enrollment',
                                    'Client_ID': client_id,
                                    'Participant_Site_Identifier': group.iloc[0]['Participant_Site_Identifier'],
                                    'Client_Name': client_name,
                                    'Alien_Number': group.iloc[0].get('Alien_Number'),
                                    'FamilyAcct': '',
                                    'CT_Program_Name': ct_program,
                                    'Enroll_Date': new_enroll_date,
                                    'Exit_Date': eto_exit_date,
                                    'Exit_Reason': exit_reason_data['Exit_Reason'],
                                    'ETO_Project_End_Reason': exit_reason_data.get('ETO_Project_End_Reason'),
                                    'Project_End_Reason___Other': exit_reason_data['Project_End_Reason___Other'],
                                    'Close_Out_Calculation': exit_reason_data['Close_Out_Calculation'],
                                    'Head_of_Enrollment': 'Individual',
                                    'Source': 'Individual ETO Consolidation',
                                    'Source_ETO_Project_Name': ', '.join([str(x) for x in set(consol['eto_project_names'])]) + f' (CT previously closed on {ct_exit_date.date()})',
                                    'Source_ETO_Response_IDs': ', '.join([str(x) for x in consol['eto_response_ids']]),
                                    'Earliest_ETO_Start_Date': min(consol['eto_start_dates']),
                                    'Latest_ETO_End_Date': eto_exit_date,
                                    'Number_of_ETO_Enrollments_Consolidated': consol['num_eto_enrollments'],
                                    'Calculation_Notes': f'New enrollment created starting day after previous CT exit ({ct_exit_date.date()}) due to data validation limitations. ETO data: {eto_enroll_date.date()} to {eto_exit_date.date()}. Consolidated from {consol["num_eto_enrollments"]} ETO enrollments.'
                                })
                            else:
                                # Enrollment entirely before FY26 - skip
                                qa_record['Action_Required'] = 'None (Before FY26)'
                                qa_record['Date_Overlap_Check'] = 'N/A - Before FY26'
                                qa_record['Business_Rule_Applied'] = 'Skip - enrollment entirely before FY26'
                                qa_record['Notes'] = f'CT closed on {ct_exit_date.date()}, ETO continues to {eto_exit_date.date()}. New enrollment would be {new_enroll_date.date()} to {eto_exit_date.date()}, entirely before FY26. Too late to update.'
                                results['skipped_pre_fy26'].append({
                                    'Type': 'Individual',
                                    'Skip_Reason': 'Before FY26 - Single CT Closed Early',
                                    'Client_ID': client_id,
                                    'Client_Name': client_name,
                                    'Participant_Site_Identifier': group.iloc[0]['Participant_Site_Identifier'],
                                    'CT_Program_Name': ct_program,
                                    'ETO_Project_Name': ', '.join([str(x) for x in set(consol['eto_project_names'])]),
                                    'ETO_Response_IDs': ', '.join([str(x) for x in consol['eto_response_ids']]),
                                    'ETO_Enroll_Date': eto_enroll_date,
                                    'ETO_Exit_Date': eto_exit_date if pd.notna(eto_exit_date) else None,
                                    'Proposed_Enroll_Date': new_enroll_date,
                                    'Proposed_Exit_Date': eto_exit_date if pd.notna(eto_exit_date) else None,
                                    'Prior_CT_EnrollID': ct_row['EnrollID'],
                                    'Prior_CT_Exit_Date': ct_exit_date,
                                    'FY26_Start': FY26_START,
                                    'FY26_End': FY26_END,
                                    'Notes': f'CT (EnrollID {ct_row["EnrollID"]}) closed on {ct_exit_date.date()}, ETO continues to {eto_exit_date.date()}. Proposed new enrollment {new_enroll_date.date()} to {eto_exit_date.date()} falls entirely before FY26 ({FY26_START.date()}). Too late to update.'
                                })
                        else:
                            # CT exit date is after ETO exit date - normal closure update
                            needs_closure = True
                            update_reason.append(f'CT exit date ({ct_exit_date.date()}) should be {eto_exit_date.date()}')
                else:
                    # ETO is still open
                    if pd.notna(ct_exit_date):
                        # CT is closed but should be open - this is an error condition
                        update_reason.append(f'CT enrollment is closed on {ct_exit_date.date()} but ETO is still open')
                        needs_start_adjustment = True  # Flag for manual review
                
                # Generate appropriate actions
                if needs_closure and not needs_start_adjustment:
                    # Simple case: just need to close the enrollment
                    qa_record['Action_Required'] = 'Close'
                    qa_record['Date_Overlap_Check'] = 'Pass (needs closure)'
                    qa_record['Business_Rule_Applied'] = 'Close CT enrollment with ETO exit date'
                    qa_record['Notes'] = f'ETO enrollment(s) ended on {eto_exit_date.date()}'
                    
                    # Determine CT Exit Reason from ETO data
                    exit_reason_data = determine_ct_exit_reason(
                        eto_projects=consol['eto_project_names'],
                        eto_end_dates=consol['eto_end_dates'],
                        eto_end_reasons=consol.get('eto_end_reasons', []),
                        eto_end_reasons_other=consol.get('eto_end_reasons_other', []),
                        ct_program_name=ct_program,
                        exit_reason_mapping_df=exit_reason_mapping_df,
                        is_special_rule=False
                    )
                    
                    results['to_close'].append({
                        'EnrollID': ct_row['EnrollID'],
                        'Client_ID': client_id,
                        'Client_Name': client_name,
                        'Participant_Site_Identifier': group.iloc[0].get('Participant_Site_Identifier'),
                        'Alien_Number': ct_row.get('Alien_Number'),
                        'CT_Program_Name': ct_program,
                        'Current_Enroll_Date': ct_enroll_date,
                        'Current_Exit_Date': ct_exit_date if pd.notna(ct_exit_date) else None,
                        'New_Exit_Date': eto_exit_date,
                        'Exit_Reason': exit_reason_data['Exit_Reason'],
                        'ETO_Project_End_Reason': exit_reason_data.get('ETO_Project_End_Reason'),
                        'Project_End_Reason___Other': exit_reason_data['Project_End_Reason___Other'],
                        'Close_Out_Calculation': exit_reason_data['Close_Out_Calculation'],
                        'Source_ETO_Project_Name': ', '.join([str(x) for x in set(consol['eto_project_names'])]),
                        'Source_ETO_Response_IDs': ', '.join([str(x) for x in consol['eto_response_ids']]),
                        'Latest_ETO_End_Date': eto_exit_date,
                        'Calculation_Notes': f'Based on latest ETO exit date from {consol["num_eto_enrollments"]} consolidated enrollment(s)'
                    })
                    
                elif needs_start_adjustment or (needs_closure and needs_start_adjustment):
                    # Complex case: needs manual review — but only if at least one of the
                    # ETO or CT enrollments touches FY26. If both are entirely pre-FY26,
                    # the misalignment has no impact on the current reconciliation window.
                    eto_touches_fy26 = enrollment_overlaps_fy26(eto_enroll_date, eto_exit_date)
                    ct_touches_fy26 = enrollment_overlaps_fy26(ct_enroll_date, ct_exit_date)

                    if eto_touches_fy26 or ct_touches_fy26:
                        qa_record['Action_Required'] = 'Error - Date Mismatch'
                        qa_record['Date_Overlap_Check'] = 'Fail'
                        qa_record['Business_Rule_Applied'] = 'Date alignment check'
                        qa_record['Notes'] = '; '.join(update_reason)

                        results['errors'].append({
                            'Error_Type': 'Date Alignment Issues',
                            'Error_Severity': 'Medium',
                            'Client_ID': client_id,
                            'Participant_Site_Identifier': group.iloc[0]['Participant_Site_Identifier'],
                            'Client_Name': client_name,
                            'ETO_Project_Name': ', '.join([str(x) for x in set(consol['eto_project_names'])]),
                            'ETO_Response_ID': ', '.join([str(x) for x in consol['eto_response_ids']]),
                            'ETO_Start_Date': eto_enroll_date,
                            'ETO_End_Date': eto_exit_date,
                            'CT_Program_Name': ct_program,
                            'CT_EnrollID': ct_row['EnrollID'],
                            'CT_Enroll_Date': ct_enroll_date,
                            'CT_Exit_Date': ct_exit_date,
                            'Error_Description': '; '.join(update_reason),
                            'Suggested_Resolution': 'Manually review and update CT enrollment dates in ClientTrack',
                            'Related_Records': f"ETO Response IDs: {', '.join([str(x) for x in consol['eto_response_ids']])}"
                        })
                    else:
                        # Both ETO and CT are entirely pre-FY26 — no FY26 impact, skip silently
                        qa_record['Action_Required'] = 'None (Date Mismatch - Pre-FY26 Only)'
                        qa_record['Date_Overlap_Check'] = 'Skip - no FY26 impact'
                        qa_record['Business_Rule_Applied'] = 'Silent skip - date mismatch entirely pre-FY26'
                        qa_record['Notes'] = f'Date mismatch exists but both ETO and CT are entirely pre-FY26. No action needed. ({"; ".join(update_reason)})'
                else:
                    # Dates are aligned correctly
                    qa_record['Action_Required'] = 'None'
                    qa_record['Date_Overlap_Check'] = 'Pass'
                    qa_record['Business_Rule_Applied'] = 'Dates aligned correctly'
                    qa_record['Notes'] = 'CT enrollment matches ETO requirements'
                    
            else:
                # Multiple CT enrollments overlap
                all_closed = ct_overlapping['Exit_Date'].notna().all()
                open_enrollments = ct_overlapping[ct_overlapping['Exit_Date'].isna()]
                closed_enrollments = ct_overlapping[ct_overlapping['Exit_Date'].notna()]

                ct_ids_str = ', '.join([str(x) for x in ct_overlapping['EnrollID'].tolist()])
                ct_starts_str = ', '.join([str(x) for x in ct_overlapping['Enroll_Date'].tolist()])
                ct_exits_str = ', '.join([str(x) if pd.notna(x) else 'NULL' for x in ct_overlapping['Exit_Date'].tolist()])

                qa_record['Existing_CT_EnrollID'] = ct_ids_str
                qa_record['Existing_CT_Enroll_Date'] = ct_starts_str
                qa_record['Existing_CT_Exit_Date'] = ct_exits_str

                if all_closed:
                    # ── All CT enrollments are already closed ──────────────────
                    if pd.isna(eto_exit_date):
                        # ETO is still open — CT closed but ETO ongoing.
                        # No automated action; dates are reconcilable manually.
                        qa_record['Action_Required'] = 'None'
                        qa_record['Date_Overlap_Check'] = 'Pass'
                        qa_record['Business_Rule_Applied'] = 'All CT closed, ETO still open — no action'
                        qa_record['Notes'] = f'All {len(ct_overlapping)} CT enrollments are closed but ETO is still open. No automated action taken.'
                    else:
                        latest_ct_exit = closed_enrollments['Exit_Date'].max()
                        if latest_ct_exit.date() < eto_exit_date.date():
                            # All CT closed before ETO ends — create new enrollment
                            new_enroll_date = latest_ct_exit + pd.Timedelta(days=1)

                            # Guard: prevent zero-duration enrollment — only flag if the
                            # 1-day difference crosses the FY26 boundary. Otherwise silent skip.
                            if new_enroll_date.date() >= eto_exit_date.date():
                                crosses_fy26 = (latest_ct_exit < FY26_START) != (eto_exit_date < FY26_START)
                                if crosses_fy26:
                                    qa_record['Action_Required'] = 'Error - Zero Duration Enrollment'
                                    qa_record['Date_Overlap_Check'] = 'Fail - Zero or negative duration'
                                    qa_record['Business_Rule_Applied'] = 'Prevent zero-duration enrollment'
                                    qa_record['Notes'] = f'Latest CT exit {latest_ct_exit.date()}, ETO ends {eto_exit_date.date()}. 1-day difference crosses FY26 boundary — manual review required.'
                                    results['errors'].append({
                                        'Error_Type': 'Individual - Zero Duration Enrollment',
                                        'Error_Severity': 'Medium',
                                        'Client_ID': client_id,
                                        'Participant_Site_Identifier': group.iloc[0]['Participant_Site_Identifier'],
                                        'Client_Name': client_name,
                                        'CT_Program_Name': ct_program,
                                        'CT_EnrollID': ct_ids_str,
                                        'CT_Exit_Date': latest_ct_exit,
                                        'ETO_Exit_Date': eto_exit_date,
                                        'Proposed_Enroll_Date': new_enroll_date,
                                        'Error_Description': f'Latest CT exit {latest_ct_exit.date()}, ETO ended {eto_exit_date.date()} — 1-day difference crosses FY26 boundary. Cannot auto-create zero-duration enrollment.',
                                        'Suggested_Resolution': 'Manually review — determine whether CT or ETO close date is correct across the FY26 boundary.'
                                    })
                                    results['qa_details'].append(qa_record)
                                else:
                                    qa_record['Action_Required'] = 'None (Zero Duration - Within Same FY)'
                                    qa_record['Date_Overlap_Check'] = 'Skip - zero duration, no FY boundary impact'
                                    qa_record['Business_Rule_Applied'] = 'Silent skip - 1-day difference does not cross FY26 boundary'
                                    qa_record['Notes'] = f'Latest CT exit {latest_ct_exit.date()}, ETO ends {eto_exit_date.date()}. 1-day difference within same fiscal period — no action needed.'
                                    results['qa_details'].append(qa_record)
                                continue
                            if enrollment_overlaps_fy26(new_enroll_date, eto_exit_date):
                                qa_record['Action_Required'] = 'Add (after multiple closed enrollments)'
                                qa_record['Date_Overlap_Check'] = 'All CT closed early'
                                qa_record['Business_Rule_Applied'] = 'Create new enrollment after latest closed CT'
                                qa_record['Notes'] = f'All {len(ct_overlapping)} CT enrollments closed. Latest exit: {latest_ct_exit.date()}. ETO continues to {eto_exit_date.date()}.'

                                new_enrollment_overlaps = find_overlapping_ct_enrollments(
                                    ct_enrollments_all, client_id, ct_program,
                                    new_enroll_date, eto_exit_date,
                                    ct_lookup=ct_lookup_all
                                )
                                if len(new_enrollment_overlaps) > 0:
                                    qa_record['Action_Required'] = 'Error - New Enrollment Would Overlap'
                                    qa_record['Date_Overlap_Check'] = 'Fail - Overlap Detected'
                                    qa_record['Business_Rule_Applied'] = 'Prevent overlapping enrollments'
                                    qa_record['Notes'] = f'Cannot create new enrollment from {new_enroll_date.date()} - would overlap with existing CT enrollment(s)'
                                    results['errors'].append({
                                        'Error_Type': 'Individual - New Enrollment Would Overlap',
                                        'Error_Severity': 'High',
                                        'Client_ID': client_id,
                                        'Participant_Site_Identifier': group.iloc[0]['Participant_Site_Identifier'],
                                        'Client_Name': client_name,
                                        'CT_Program_Name': ct_program,
                                        'ETO_Start_Date': eto_enroll_date,
                                        'ETO_End_Date': eto_exit_date,
                                        'Proposed_New_Enroll_Date': new_enroll_date,
                                        'Proposed_New_Exit_Date': eto_exit_date,
                                        'Conflicting_CT_EnrollID': ', '.join([str(x) for x in new_enrollment_overlaps['EnrollID'].tolist()]),
                                        'Conflicting_CT_Enroll_Date': ', '.join([str(x) for x in new_enrollment_overlaps['Enroll_Date'].tolist()]),
                                        'Conflicting_CT_Exit_Date': ', '.join([str(x) if pd.notna(x) else 'NULL' for x in new_enrollment_overlaps['Exit_Date'].tolist()]),
                                        'Error_Description': f'Proposed new enrollment (multiple CT closed case) would overlap with {len(new_enrollment_overlaps)} existing CT enrollment(s)',
                                        'Suggested_Resolution': 'Manually review and consolidate CT enrollments'
                                    })
                                else:
                                    exit_reason_data = determine_ct_exit_reason(
                                        eto_projects=consol['eto_project_names'],
                                        eto_end_dates=consol['eto_end_dates'],
                                        eto_end_reasons=consol.get('eto_end_reasons', []),
                                        eto_end_reasons_other=consol.get('eto_end_reasons_other', []),
                                        ct_program_name=ct_program,
                                        exit_reason_mapping_df=exit_reason_mapping_df,
                                        is_special_rule=False
                                    )
                                    results['to_add'].append({
                                        'Action': 'Add Individual Enrollment',
                                        'Client_ID': client_id,
                                        'Participant_Site_Identifier': group.iloc[0]['Participant_Site_Identifier'],
                                        'Client_Name': client_name,
                                        'Alien_Number': group.iloc[0].get('Alien_Number'),
                                        'FamilyAcct': '',
                                        'CT_Program_Name': ct_program,
                                        'Enroll_Date': new_enroll_date,
                                        'Exit_Date': eto_exit_date,
                                        'Exit_Reason': exit_reason_data['Exit_Reason'],
                                        'ETO_Project_End_Reason': exit_reason_data.get('ETO_Project_End_Reason'),
                                        'Project_End_Reason___Other': exit_reason_data['Project_End_Reason___Other'],
                                        'Close_Out_Calculation': exit_reason_data['Close_Out_Calculation'],
                                        'Head_of_Enrollment': 'Individual',
                                        'Source': 'Individual ETO Consolidation',
                                        'Source_ETO_Project_Name': ', '.join([str(x) for x in set(consol['eto_project_names'])]) + f' (Multiple CT previously closed, latest: {latest_ct_exit.date()})',
                                        'Source_ETO_Response_IDs': ', '.join([str(x) for x in consol['eto_response_ids']]),
                                        'Earliest_ETO_Start_Date': min(consol['eto_start_dates']),
                                        'Latest_ETO_End_Date': eto_exit_date,
                                        'Number_of_ETO_Enrollments_Consolidated': consol['num_eto_enrollments'],
                                        'Calculation_Notes': f'New enrollment created starting day after latest CT exit ({latest_ct_exit.date()}). {len(ct_overlapping)} previous CT enrollments closed. ETO data: {eto_enroll_date.date()} to {eto_exit_date.date()}.'
                                    })
                            else:
                                # Before FY26 — skip
                                qa_record['Action_Required'] = 'None (Before FY26)'
                                qa_record['Date_Overlap_Check'] = 'N/A - Before FY26'
                                qa_record['Business_Rule_Applied'] = 'Skip - enrollment entirely before FY26'
                                qa_record['Notes'] = f'All {len(ct_overlapping)} CT enrollments closed. Latest exit: {latest_ct_exit.date()}. New enrollment would be {new_enroll_date.date()} to {eto_exit_date.date()}, entirely before FY26. Too late to update.'
                                results['skipped_pre_fy26'].append({
                                    'Type': 'Individual',
                                    'Skip_Reason': 'Before FY26 - Multiple CTs All Closed Early',
                                    'Client_ID': client_id,
                                    'Client_Name': client_name,
                                    'Participant_Site_Identifier': group.iloc[0]['Participant_Site_Identifier'],
                                    'CT_Program_Name': ct_program,
                                    'ETO_Project_Name': ', '.join([str(x) for x in set(consol['eto_project_names'])]),
                                    'ETO_Response_IDs': ', '.join([str(x) for x in consol['eto_response_ids']]),
                                    'ETO_Enroll_Date': eto_enroll_date,
                                    'ETO_Exit_Date': eto_exit_date if pd.notna(eto_exit_date) else None,
                                    'Proposed_Enroll_Date': new_enroll_date,
                                    'Proposed_Exit_Date': eto_exit_date if pd.notna(eto_exit_date) else None,
                                    'Prior_CT_EnrollID': ct_ids_str,
                                    'Prior_CT_Exit_Date': latest_ct_exit,
                                    'FY26_Start': FY26_START, 'FY26_End': FY26_END,
                                    'Notes': f'All {len(ct_overlapping)} CT enrollments closed; latest exit {latest_ct_exit.date()}. Proposed new enrollment {new_enroll_date.date()} to {eto_exit_date.date()} falls entirely before FY26 ({FY26_START.date()}). Too late to update.'
                                })
                        else:
                            # All CT exits on or after ETO exit — dates are fine
                            qa_record['Action_Required'] = 'None'
                            qa_record['Date_Overlap_Check'] = 'Pass'
                            qa_record['Business_Rule_Applied'] = 'All CT closed on or after ETO exit — no action needed'
                            qa_record['Notes'] = f'All {len(ct_overlapping)} CT enrollments closed. Latest exit: {latest_ct_exit.date()}, ETO exit: {eto_exit_date.date()}.'

                elif len(open_enrollments) == 1:
                    # ── Exactly one CT enrollment is open ─────────────────────
                    # This is the common case: one old closed record + one current open one.
                    # Close the open one if ETO has an exit date; flag as error if ETO still open.
                    open_ct_row = open_enrollments.iloc[0]

                    if pd.notna(eto_exit_date):
                        # Close the single open enrollment
                        exit_reason_data = determine_ct_exit_reason(
                            eto_projects=consol['eto_project_names'],
                            eto_end_dates=consol['eto_end_dates'],
                            eto_end_reasons=consol.get('eto_end_reasons', []),
                            eto_end_reasons_other=consol.get('eto_end_reasons_other', []),
                            ct_program_name=ct_program,
                            exit_reason_mapping_df=exit_reason_mapping_df,
                            is_special_rule=False
                        )
                        qa_record['Action_Required'] = 'Close (single open among multiple overlapping)'
                        qa_record['Date_Overlap_Check'] = 'Pass - closing single open enrollment'
                        qa_record['Business_Rule_Applied'] = 'Close the one open CT enrollment; closed ones need no action'
                        qa_record['Notes'] = (
                            f'{len(closed_enrollments)} CT enrollment(s) already closed. '
                            f'Closing open CT enrollment (EnrollID {open_ct_row["EnrollID"]}) '
                            f'with ETO exit date {eto_exit_date.date()}.'
                        )
                        results['to_close'].append({
                            'EnrollID': open_ct_row['EnrollID'],
                            'Client_ID': client_id,
                            'Client_Name': client_name,
                            'Participant_Site_Identifier': group.iloc[0].get('Participant_Site_Identifier'),
                            'Alien_Number': open_ct_row.get('Alien_Number'),
                            'CT_Program_Name': ct_program,
                            'Current_Enroll_Date': open_ct_row['Enroll_Date'],
                            'Current_Exit_Date': None,
                            'New_Exit_Date': eto_exit_date,
                            'Exit_Reason': exit_reason_data['Exit_Reason'],
                            'ETO_Project_End_Reason': exit_reason_data.get('ETO_Project_End_Reason'),
                            'Project_End_Reason___Other': exit_reason_data['Project_End_Reason___Other'],
                            'Close_Out_Calculation': exit_reason_data['Close_Out_Calculation'],
                            'Source_ETO_Project_Name': ', '.join([str(x) for x in set(consol['eto_project_names'])]),
                            'Source_ETO_Response_IDs': ', '.join([str(x) for x in consol['eto_response_ids']]),
                            'Latest_ETO_End_Date': eto_exit_date,
                            'Calculation_Notes': f'Closed single open CT enrollment among {len(ct_overlapping)} overlapping records. Based on latest ETO exit date from {consol["num_eto_enrollments"]} consolidated enrollment(s).'
                        })
                    else:
                        # ETO still open, CT still open — correct state, no action
                        qa_record['Action_Required'] = 'None'
                        qa_record['Date_Overlap_Check'] = 'Pass'
                        qa_record['Business_Rule_Applied'] = 'Single open CT enrollment, ETO also open — no action needed'
                        qa_record['Notes'] = f'{len(closed_enrollments)} CT enrollment(s) closed, 1 open. ETO also open. No action needed.'

                else:
                    # ── 2+ CT enrollments are open simultaneously — genuine error ──
                    qa_record['Action_Required'] = 'Error - Multiple CT Overlaps'
                    qa_record['Date_Overlap_Check'] = 'Fail'
                    qa_record['Business_Rule_Applied'] = 'Multiple simultaneous open CT enrollments detected'
                    qa_record['Notes'] = f'Found {len(open_enrollments)} open CT enrollments simultaneously — manual review required'
                    results['errors'].append({
                        'Error_Type': 'Multiple CT Overlaps',
                        'Error_Severity': 'High',
                        'Client_ID': client_id,
                        'Participant_Site_Identifier': group.iloc[0]['Participant_Site_Identifier'],
                        'Client_Name': client_name,
                        'ETO_Project_Name': ', '.join([str(x) for x in set(consol['eto_project_names'])]),
                        'ETO_Response_ID': ', '.join([str(x) for x in consol['eto_response_ids']]),
                        'ETO_Start_Date': eto_enroll_date,
                        'ETO_End_Date': eto_exit_date,
                        'CT_Program_Name': ct_program,
                        'CT_EnrollID': ct_ids_str,
                        'CT_Enroll_Date': ct_starts_str,
                        'CT_Exit_Date': ct_exits_str,
                        'Error_Description': f'{len(open_enrollments)} CT enrollments are simultaneously open — this should not happen',
                        'Suggested_Resolution': 'Manually review and close all but the most recent open CT enrollment in ClientTrack',
                        'Related_Records': f"Open CT EnrollIDs: {', '.join([str(x) for x in open_enrollments['EnrollID'].tolist()])}"
                    })
            
            results['qa_details'].append(qa_record)
    
    logger.info(f"Completed processing {processed} client-program combinations")
    logger.info(f"  Enrollments to add: {len(results['to_add'])}")
    logger.info(f"  Enrollments to close: {len(results['to_close'])}")
    logger.info(f"  Errors flagged: {len(results['errors'])}")
    
    # DIAGNOSTIC: Already stored in results initialization
    # results['diagnostics']['unmapped_projects_detail'] = unmapped_projects_detail
    # results['diagnostics']['project_mapping_stats'] = project_mapping_stats
    
    logger.info(f"\nDiagnostic info collected:")
    logger.info(f"  Unique ETO projects processed: {len(results['diagnostics']['project_mapping_stats'])}")
    logger.info(f"  Projects successfully mapped: {len([p for p, s in results['diagnostics']['project_mapping_stats'].items() if s['mapped'] > 0])}")
    logger.info(f"  Projects with no mapping: {len([p for p, s in results['diagnostics']['project_mapping_stats'].items() if s['unmapped'] > 0])}")
    
    return results


def process_enrollments_family(eto_combined: pd.DataFrame,
                       ct_enrollments: pd.DataFrame,
                       ct_enrollments_all: pd.DataFrame,
                       key_df: pd.DataFrame,
                       equivalencies_df: pd.DataFrame,
                       exit_reason_mapping_df: pd.DataFrame,
                       family_structure: Dict,
                       mapping_errors: List[Dict],
                       project_stats: Dict,
                       unmapped_detail: List[Dict],
                       logger: Logger) -> Dict:
    """
    Process Family program enrollments - consolidates family member enrollments.
    
    Creates enrollments for Principal Applicant only (representing whole family).
    Only closes if ALL family members' ETO enrollments are closed.
    """
    logger.section("PROCESSING FAMILY ENROLLMENTS")
    
    results = {
        'to_add': [],
        'to_close': [],
        'errors': [],
        'qa_details': [],
        'skipped_pre_fy26': [],  # Enrollments skipped because they fall entirely before FY26
        'mixed_closeout': [],  # Families with mixed close status
        'diagnostics': {
            'project_mapping_stats': project_stats,
            'unmapped_projects_detail': unmapped_detail
        }
    }
    
    # Data already mapped - just use it
    eto_mapped = eto_combined.copy()

    # Build a Client_ID → PSI reverse lookup for use in mixed closeout reporting.
    # Members with no ETO rows in the current group can still be identified by PSI
    # via the key file (one PSI per client; take first if multiple exist).
    cid_to_psi = (
        key_df.dropna(subset=['Participant_Site_Identifier', 'Client_ID'])
        .drop_duplicates(subset=['Client_ID'])
        .set_index('Client_ID')['Participant_Site_Identifier']
        .to_dict()
    ) if key_df is not None else {}

    logger.info(f"Processing {len(eto_mapped):,} Family enrollment records")
    
    # Group by FamilyAcct + CT_Program_Name
    # First, add FamilyAcct to each enrollment
    eto_mapped['FamilyAcct'] = eto_mapped['Client_ID'].map(
        lambda cid: family_structure['client_to_family'].get(cid)
    )

    # Warn about any clients routed to family processing but missing from the
    # family structure (i.e. not in the ALL CT Participants file). groupby() silently
    # drops NaN keys, so without this check they vanish with no error or log entry.
    missing_family_clients = eto_mapped[eto_mapped['FamilyAcct'].isna()]['Client_ID'].unique()
    if len(missing_family_clients) > 0:
        logger.warning(f"  {len(missing_family_clients):,} client(s) routed to family processing have no family mapping — they will be skipped:")
        for cid in missing_family_clients[:10]:
            logger.warning(f"    Client_ID: {cid}")
        if len(missing_family_clients) > 10:
            logger.warning(f"    ... and {len(missing_family_clients) - 10} more")
        for cid in missing_family_clients:
            # Pull all ETO rows for this client to provide identifying context.
            # cid may be NaN (no key file match), so use pd.isna-aware filter.
            if pd.isna(cid):
                cid_rows = eto_mapped[eto_mapped['Client_ID'].isna()]
            else:
                cid_rows = eto_mapped[eto_mapped['Client_ID'] == cid]

            sample = cid_rows.iloc[0] if len(cid_rows) > 0 else None
            client_name = get_client_name(sample) if sample is not None else None
            psi = sample.get('Participant_Site_Identifier') if sample is not None else None
            project_names = ', '.join([str(p) for p in cid_rows['Project_Name'].dropna().unique()[:5]]) if len(cid_rows) > 0 else None
            response_ids = ', '.join([str(r) for r in cid_rows['Response_ID'].dropna().unique()[:5]]) if len(cid_rows) > 0 else None
            ct_programs = ', '.join([str(p) for p in cid_rows['CT_Program_Name'].dropna().unique()[:5]]) if len(cid_rows) > 0 else None

            results['errors'].append({
                'Error_Type': 'Family - Client Not In Family Structure',
                'Error_Severity': 'High',
                'Client_ID': cid,
                'Participant_Site_Identifier': psi,
                'Client_Name': client_name,
                'ETO_Project_Name': project_names,
                'ETO_Response_ID': response_ids,
                'CT_Program_Name': ct_programs,
                'Error_Description': f'Client {cid} was routed to family processing but has no FamilyAcct mapping. They were not found in the ALL CT Participants file.',
                'Suggested_Resolution': 'Refresh the ALL CT Participants export to include this client, or check if their FamilyAcct is set in ClientTrack.'
            })
        eto_mapped = eto_mapped[eto_mapped['FamilyAcct'].notna()].copy()

    # Group and process
    grouped = eto_mapped.groupby(['FamilyAcct', 'CT_Program_Name'])
    
    logger.info(f"Processing {len(grouped)} unique family-program combinations...")
    
    processed = 0
    for (family_acct, ct_program), group in grouped:
        processed += 1
        if processed % 50 == 0:
            logger.info(f"  Processed {processed}/{len(grouped)} family-program combinations...")
        
        # Validate family structure
        if is_individual_enrollment(family_acct):
            # Skip individuals (shouldn't happen, but safety check)
            continue
        
        # Get family details
        if family_acct not in family_structure['family_details']:
            results['errors'].append({
                'Error_Type': 'Family - Not Found in Structure',
                'Error_Severity': 'High',
                'FamilyAcct': family_acct,
                'CT_Program_Name': ct_program,
                'Error_Description': f'Family {family_acct} not found in family structure',
                'Suggested_Resolution': 'Check family structure build process'
            })
            continue
        
        family_details = family_structure['family_details'][family_acct]
        pa_client_id = family_details.get('pa_client_id')
        
        # Check for PA errors (already flagged in Phase 1, but check again)
        if not pa_client_id:
            results['errors'].append({
                'Error_Type': 'Family - No Principal Applicant',
                'Error_Severity': 'High',
                'FamilyAcct': family_acct,
                'Family_Member_Count': family_details['member_count'],
                'Family_Members': ', '.join([str(m) for m in family_details['members']]),
                'CT_Program_Name': ct_program,
                'Error_Description': f'Cannot create enrollment - no Principal Applicant in family {family_acct}',
                'Suggested_Resolution': 'Designate a Principal Applicant in ClientTrack'
            })
            continue
        
        # Check Head of Enrollment configuration
        head_setting = group.iloc[0].get('_head_of_enrollment')
        if head_setting and str(head_setting).strip().lower() == 'individual':
            results['errors'].append({
                'Error_Type': 'Family - Configuration Error',
                'Error_Severity': 'High',
                'FamilyAcct': family_acct,
                'CT_Program_Name': ct_program,
                'Error_Description': f'Head of Enrollment = "Individual" but Program Type = "Family". This is a configuration error.',
                'Suggested_Resolution': 'Fix equivalencies table: set Head of Enrollment to "Principal Applicant" for Family programs'
            })
            continue
        
        # Consolidate dates across family members.
        # consolidated_end must be None (open) if ANY member still has an open ETO
        # enrollment — dropna().max() would otherwise return the latest CLOSED date,
        # incorrectly treating an open family as closed in the add path.
        start_dates = group['Project_Start_Date'].dropna()
        has_open_member = group['Project_End_Date'].isna().any()

        consolidated_start = start_dates.min() if len(start_dates) > 0 else None
        if has_open_member:
            consolidated_end = None  # at least one member still open → enrollment is open
        else:
            end_dates = group['Project_End_Date'].dropna()
            consolidated_end = end_dates.max() if len(end_dates) > 0 else None
        
        # Check 60-month eligibility only for family members who actually have
        # ETO enrollments in this program. Members who aren't in the current group
        # have no enrollment here, so their eligibility is irrelevant and shouldn't
        # generate an error.
        enrolled_member_ids = set(group['Client_ID'].dropna().unique())
        check_date = consolidated_start if pd.notna(consolidated_start) else pd.Timestamp.now()
        eligibility_status = calculate_60_month_limit_for_family(
            family_acct, family_structure, check_date,
            limit_to_members=enrolled_member_ids
        )
        
        # Flag if any members have null eligibility
        if eligibility_status['null_eligibility_members']:
            results['errors'].append({
                'Error_Type': 'Family - Null Date of ORR Eligibility',
                'Error_Severity': 'High',
                'FamilyAcct': family_acct,
                'CT_Program_Name': ct_program,
                'Clients_With_Null_Eligibility': ', '.join([str(c) for c in eligibility_status['null_eligibility_members']]),
                'Error_Description': f'Cannot process - {len(eligibility_status["null_eligibility_members"])} family member(s) missing Date of ORR Eligibility',
                'Suggested_Resolution': 'Update Date of ORR Eligibility in ClientTrack for all family members'
            })
            continue
        
        # Flag if PA is over 60-month limit
        if pa_client_id in eligibility_status['over_limit_members']:
            pa_info = eligibility_status['member_details'][pa_client_id]
            results['errors'].append({
                'Error_Type': 'Family - PA Over 60-Month Limit',
                'Error_Severity': 'High',
                'FamilyAcct': family_acct,
                'PA_Client_ID': pa_client_id,
                'CT_Program_Name': ct_program,
                'PA_60_Month_Limit_Date': pa_info['limit_date'],
                'Days_Over_Limit': pa_info['days_over'],
                'Error_Description': f'Cannot create enrollment - Principal Applicant exceeded 60-month ORR eligibility limit',
                'Suggested_Resolution': 'PA is not eligible for this program'
            })
            continue
        
        # Warn if some (but not PA) are over limit
        if eligibility_status['over_limit_members'] and pa_client_id not in eligibility_status['over_limit_members']:
            over_limit_names = [eligibility_status['member_details'][m]['name'] for m in eligibility_status['over_limit_members']]
            results['errors'].append({
                'Error_Type': 'Family - Some Members Over 60-Month Limit',
                'Error_Severity': 'Medium',
                'FamilyAcct': family_acct,
                'PA_Client_ID': pa_client_id,
                'CT_Program_Name': ct_program,
                'Members_Over_Limit': ', '.join(over_limit_names),
                'Error_Description': f'{len(eligibility_status["over_limit_members"])} family member(s) over 60-month limit. They should not be included in enrollment.',
                'Suggested_Resolution': 'Manually create enrollment in CT and only include eligible family members'
            })
            # Don't continue - still process, but flagged
        
        # Guard: consolidated_start must exist before we can do any CT overlap check
        # or generate an add. Can't compare dates if start is None.
        if consolidated_start is None or pd.isna(consolidated_start):
            results['errors'].append({
                'Error_Type': 'Family - Missing Start Date',
                'Error_Severity': 'High',
                'FamilyAcct': family_acct,
                'PA_Client_ID': pa_client_id,
                'CT_Program_Name': ct_program,
                'Error_Description': 'Cannot process — no valid Project_Start_Date found across any family member ETO records for this program.',
                'Suggested_Resolution': 'Check ETO data for this family and program — all start dates may be blank or invalid.'
            })
            continue

        # Pre-compute PA's ETO records and PSI once — used in both add and close paths.
        pa_eto_records = group[group['Client_ID'] == pa_client_id]
        pa_psi = pa_eto_records.iloc[0].get('Participant_Site_Identifier') if len(pa_eto_records) > 0 else None
        if not pa_psi or pd.isna(pa_psi):
            pa_psi = cid_to_psi.get(pa_client_id)

        # Flag used when all_have_enrollment is True but only pre-FY26 CT exists —
        # the add path below needs to run even though the close path also ran.
        needs_fy26_add = False

        # Check CT enrollment status for each family member
        family_member_ids = family_details['members']
        ct_check = check_family_ct_enrollment_status(
            family_member_ids, ct_program, ct_enrollments, ct_enrollments_all,
            consolidated_start, consolidated_end, logger
        )
        
        # Determine action based on CT status.
        # IMPORTANT: CT family enrollments are held by the PA only — non-PA members never
        # have their own CT record. all_have_enrollment (all members have CT) is therefore
        # always False for real families. We check whether the PA specifically has a CT
        # enrollment overlapping ETO dates instead.
        pa_has_ct_enrollment = pa_client_id in ct_check['members_with']

        if pa_has_ct_enrollment:
            # All family members already enrolled - check if should be closed.
            # Only close if ALL family members have closed/ended ETO enrollments.
            # Use explicit len() check first to avoid the empty-DataFrame .any() == False
            # edge case (same bug fixed in the mixed_closeout section below).
            all_members_closed_in_eto = all(
                # Member has no funded ETO records in this program → treat as not active (not blocking close)
                len(group[group['Client_ID'] == member]) == 0 or
                # Member has records and ALL of them are closed
                pd.notna(group[group['Client_ID'] == member]['Project_End_Date']).any()
                for member in family_member_ids
            )
            
            if all_members_closed_in_eto and pd.notna(consolidated_end):
                # All family members show closed in ETO - close PA's CT enrollment
                # Find PA's CT enrollment
                pa_ct_enrollments = ct_enrollments_all[
                    (ct_enrollments_all['Client_ID'] == pa_client_id) &
                    (ct_enrollments_all['Program'] == ct_program)
                ]
                
                if len(pa_ct_enrollments) > 0:
                    # Fix 5: Only close/update open PA enrollments, or closed ones that
                    # have a materially different exit date. Pre-FY26 closed enrollments
                    # whose date simply differs from consolidated_end are noise — skip them.
                    # The to_close deduplication downstream handles any remaining duplicates.
                    open_pa_enrollments = pa_ct_enrollments[pa_ct_enrollments['Exit_Date'].isna()]
                    closed_pa_enrollments = pa_ct_enrollments[pa_ct_enrollments['Exit_Date'].notna()]

                    # Always close any open PA CT enrollment
                    enrollments_to_process = open_pa_enrollments.copy()

                    # Also include closed ones where the date materially differs AND
                    # at least one of the dates is in FY26 (pre-FY26 corrections are noise)
                    for _, closed_row in closed_pa_enrollments.iterrows():
                        ct_exit = closed_row['Exit_Date']
                        if consolidated_end.date() != ct_exit.date():
                            # Only flag if at least one date touches FY26
                            if ct_exit >= FY26_START or consolidated_end >= FY26_START:
                                enrollments_to_process = pd.concat(
                                    [enrollments_to_process, closed_row.to_frame().T], ignore_index=True
                                )

                    # Close the PA enrollment with the consolidated end date
                    eto_project_names = group['Project_Name'].dropna().unique()
                    source_project_names = ', '.join([str(p) for p in eto_project_names[:5]])
                    for _, pa_enrollment in enrollments_to_process.iterrows():
                        ct_exit_date = pa_enrollment['Exit_Date']
                        
                        # Only close if not already closed or if consolidated end is different (compare dates only)
                        needs_family_closure = False
                        if pd.isna(ct_exit_date):
                            # CT is open, needs to be closed
                            needs_family_closure = True
                        elif consolidated_end.date() != ct_exit_date.date():
                            # CT has different exit date, needs to be updated
                            needs_family_closure = True
                        
                        if needs_family_closure:
                            exit_reason_data = determine_ct_exit_reason(
                                eto_projects=group['Project_Name'].dropna().tolist(),
                                eto_end_dates=group['Project_End_Date'].dropna().tolist(),
                                eto_end_reasons=group['Project_End_Reason'].dropna().tolist() if 'Project_End_Reason' in group.columns else [],
                                eto_end_reasons_other=group['Project_End_Reason___Other'].dropna().tolist() if 'Project_End_Reason___Other' in group.columns else [],
                                ct_program_name=ct_program,
                                exit_reason_mapping_df=exit_reason_mapping_df,
                                is_special_rule=False
                            )
                            
                            results['to_close'].append({
                                'EnrollID': pa_enrollment['EnrollID'],
                                'Client_ID': pa_client_id,
                                'Client_Name': family_details['pa_info']['Name'] if family_details['pa_info'] else '',
                                'Participant_Site_Identifier': pa_psi,
                                'Alien_Number': pa_enrollment.get('Alien_Number'),
                                'CT_Program_Name': ct_program,
                                'Current_Enroll_Date': pa_enrollment.get('Enroll_Date'),
                                'Current_Exit_Date': ct_exit_date,
                                'New_Exit_Date': consolidated_end,
                                'Exit_Reason': exit_reason_data['Exit_Reason'],
                                'ETO_Project_End_Reason': exit_reason_data.get('ETO_Project_End_Reason'),
                                'Project_End_Reason___Other': exit_reason_data['Project_End_Reason___Other'],
                                'Close_Out_Calculation': exit_reason_data['Close_Out_Calculation'],
                                'Source_ETO_Project_Name': source_project_names if source_project_names else 'Multiple family member projects',
                                'Source_ETO_Response_IDs': ', '.join([str(rid) for rid in group['Response_ID'].dropna().unique()[:5]]),
                                'Latest_ETO_End_Date': consolidated_end,
                                'Calculation_Notes': f'Family closure: All {len(family_member_ids)} members closed in ETO. Consolidated end date: {consolidated_end.date()}',
                                'Action': 'Close Family Enrollment',
                                'FamilyAcct': family_acct,
                                'Family_Member_Count': len(family_member_ids),
                                'Reason': 'All family members closed in ETO',
                                'Source': 'Family ETO Consolidation'
                            })
                else:
                    # PA should have enrollment but doesn't - flag as QA
                    results['qa_details'].append({
                        'QA_Type': 'Family - PA Missing Expected Enrollment',
                        'FamilyAcct': family_acct,
                        'PA_Client_ID': pa_client_id,
                        'CT_Program_Name': ct_program,
                        'Note': 'All members enrolled but PA enrollment not found'
                    })
            
            elif not all_members_closed_in_eto:
                # Some members still have open ETO enrollments - mixed closeout.
                # Carefully distinguish three states per member:
                #   1. Has ETO rows with null Project_End_Date  → genuinely open
                #   2. Has ETO rows all with non-null Project_End_Date → closed
                #   3. Has NO ETO rows in this program at all   → no ETO record
                #      (empty DataFrame .any() returns False, which would wrongly
                #       classify these as "open" without this explicit check)
                members_with_open = []
                members_with_closed = []
                members_with_no_eto = []
                for member in family_member_ids:
                    member_rows = group[group['Client_ID'] == member]
                    if len(member_rows) == 0:
                        members_with_no_eto.append(member)
                    elif pd.notna(member_rows['Project_End_Date']).any():
                        members_with_closed.append(member)
                    else:
                        members_with_open.append(member)

                def _psi(cid):
                    """Return PSI for a Client_ID, preferring the ETO group row, falling back to key file."""
                    group_rows = group[group['Client_ID'] == cid]
                    if len(group_rows) > 0:
                        psi = group_rows.iloc[0].get('Participant_Site_Identifier')
                        if pd.notna(psi):
                            return str(psi)
                    return str(cid_to_psi.get(cid, ''))

                # Only flag as mixed closeout if there is genuine heterogeneity —
                # i.e. at least one member is closed while others are still open.
                # If all members are open (or have no ETO record), this is just a
                # normally open family enrollment and does not belong on this tab.
                if len(members_with_closed) > 0:
                    results['mixed_closeout'].append({
                        'FamilyAcct': family_acct,
                        'CT_Program_Name': ct_program,
                        'PA_Client_ID': pa_client_id,
                        'Family_Member_Count': len(family_member_ids),
                        'Members_With_Open_ETO': ', '.join([str(m) for m in members_with_open]),
                        'Members_With_Open_ETO_PSI': ', '.join([_psi(m) for m in members_with_open]),
                        'Members_With_Closed_ETO': ', '.join([str(m) for m in members_with_closed]),
                        'Members_With_Closed_ETO_PSI': ', '.join([_psi(m) for m in members_with_closed]),
                        'Members_With_No_ETO': ', '.join([str(m) for m in members_with_no_eto]),
                        'Members_With_No_ETO_PSI': ', '.join([_psi(m) for m in members_with_no_eto]),
                        'Note': 'Cannot close - some family members still have open ETO enrollments',
                        'Suggested_Action': 'Wait until all family members close ETO enrollments before closing CT'
                    })
            
            else:
                # All CT enrollment dates align with ETO.
                # But also check: does the family have a CT enrollment that touches FY26?
                # If not, the existing CT is pre-FY26 history and a new FY26 enrollment
                # still needs to be created — handled by the add logic below.
                if len(ct_check['members_with_fy26']) == 0 and enrollment_overlaps_fy26(consolidated_start, consolidated_end):
                    # Pre-FY26 CT only — treat as needing a new FY26 add
                    needs_fy26_add = True
                else:
                    # Already enrolled and up to date - just log for QA
                    results['qa_details'].append({
                        'QA_Type': 'Family - All Members Already Enrolled',
                        'FamilyAcct': family_acct,
                        'CT_Program_Name': ct_program,
                        'PA_Client_ID': pa_client_id,
                        'Family_Member_Count': len(family_member_ids),
                        'Consolidated_Start': consolidated_start,
                        'Consolidated_End': consolidated_end,
                        'Note': 'All family members already have this enrollment'
                    })
                    continue
        
        # Skip to next iteration if PA has CT enrollment and no FY26 add is needed.
        if pa_has_ct_enrollment and not needs_fy26_add:
            continue

        if ct_check['none_have_enrollment'] or needs_fy26_add:
            # None have it - create for PA
            # Get unique project names from all family members' ETO enrollments
            eto_project_names = group['Project_Name'].dropna().unique()
            source_project_names = ', '.join([str(p) for p in eto_project_names[:5]])  # Limit to first 5
            
            # Calculate consolidated dates and counts
            eto_start_dates = group['Project_Start_Date'].dropna()
            eto_end_dates = group['Project_End_Date'].dropna()
            earliest_start = eto_start_dates.min() if len(eto_start_dates) > 0 else consolidated_start
            latest_end = eto_end_dates.max() if len(eto_end_dates) > 0 else consolidated_end
            num_eto_enrollments = len(group)
            
            # Only add if the consolidated enrollment overlaps with FY26
            if not enrollment_overlaps_fy26(consolidated_start, consolidated_end):
                results['skipped_pre_fy26'].append({
                    'Type': 'Family',
                    'Skip_Reason': 'Outside FY26 - No CT Exists',
                    'FamilyAcct': family_acct,
                    'PA_Client_ID': pa_client_id,
                    'PA_Client_Name': family_details['pa_info']['Name'] if family_details['pa_info'] else '',
                    'CT_Program_Name': ct_program,
                    'ETO_Project_Name': source_project_names,
                    'ETO_Response_IDs': ', '.join([str(r) for r in group['Response_ID'].dropna().unique()[:5]]),
                    'Consolidated_Start': consolidated_start,
                    'Consolidated_End': consolidated_end if pd.notna(consolidated_end) else None,
                    'Family_Member_Count': len(family_member_ids),
                    'Earliest_ETO_Start': earliest_start,
                    'Latest_ETO_End': latest_end,
                    'FY26_Start': FY26_START,
                    'FY26_End': FY26_END,
                    'Notes': f'Family consolidated enrollment from {consolidated_start.date()} to {consolidated_end.date() if pd.notna(consolidated_end) else "ongoing"} does not overlap FY26 ({FY26_START.date()} – {FY26_END.date()}). No CT enrollment exists. {num_eto_enrollments} ETO enrollment(s) across {len(family_member_ids)} family member(s).'
                })
                continue  # Skip to next family-program group
            
            # Get Alien Number for PA - check ETO records first, then full CT history
            # (pa_eto_records and pa_psi already computed above for this loop iteration)
            alien_number = pa_eto_records.iloc[0].get('Alien_Number') if len(pa_eto_records) > 0 else None
            
            # If not in ETO (or blank), look up from full CT enrollment history (all programs, all years)
            if not alien_number or pd.isna(alien_number):
                pa_ct_all = ct_enrollments_all[ct_enrollments_all['Client_ID'] == pa_client_id]
                if len(pa_ct_all) > 0:
                    alien_col = pa_ct_all['Alien_Number'].dropna()
                    alien_number = alien_col.iloc[0] if len(alien_col) > 0 else None
            
            # Last resort: check FY26-filtered CT for this specific program
            if not alien_number or pd.isna(alien_number):
                pa_ct_filtered = ct_enrollments[ct_enrollments['Client_ID'] == pa_client_id]
                alien_col = pa_ct_filtered['Alien_Number'].dropna()
                alien_number = alien_col.iloc[0] if len(alien_col) > 0 else None

            # Check for existing CT overlap before adding — same guard as individual path.
            # Uses ct_enrollments_all so pre-FY26 open enrollments are also caught.
            existing_overlaps = find_overlapping_ct_enrollments(
                ct_enrollments_all, pa_client_id, ct_program,
                consolidated_start, consolidated_end if pd.notna(consolidated_end) else pd.NaT,
                ct_lookup=None  # no pre-built lookup for family path; dataset is small enough
            )
            if len(existing_overlaps) > 0:
                results['errors'].append({
                    'Error_Type': 'Family - New Enrollment Would Overlap',
                    'Error_Severity': 'High',
                    'FamilyAcct': family_acct,
                    'PA_Client_ID': pa_client_id,
                    'CT_Program_Name': ct_program,
                    'Proposed_Enroll_Date': consolidated_start,
                    'Proposed_Exit_Date': consolidated_end if pd.notna(consolidated_end) else None,
                    'Conflicting_CT_EnrollID': ', '.join([str(x) for x in existing_overlaps['EnrollID'].tolist()]),
                    'Conflicting_CT_Enroll_Date': ', '.join([str(x) for x in existing_overlaps['Enroll_Date'].tolist()]),
                    'Conflicting_CT_Exit_Date': ', '.join([str(x) if pd.notna(x) else 'NULL' for x in existing_overlaps['Exit_Date'].tolist()]),
                    'Error_Description': f'Proposed family enrollment would overlap with {len(existing_overlaps)} existing CT enrollment(s) for the PA.',
                    'Suggested_Resolution': 'Manually review existing CT enrollments for this PA and resolve overlap before adding.'
                })
                continue

            # Map exit reason for closed family adds, same as individual path.
            if pd.notna(consolidated_end):
                exit_reason_data = determine_ct_exit_reason(
                    eto_projects=group['Project_Name'].dropna().tolist(),
                    eto_end_dates=group['Project_End_Date'].dropna().tolist(),
                    eto_end_reasons=group['Project_End_Reason'].dropna().tolist() if 'Project_End_Reason' in group.columns else [],
                    eto_end_reasons_other=group['Project_End_Reason___Other'].dropna().tolist() if 'Project_End_Reason___Other' in group.columns else [],
                    ct_program_name=ct_program,
                    exit_reason_mapping_df=exit_reason_mapping_df,
                    is_special_rule=False
                )
            else:
                exit_reason_data = {
                    'Exit_Reason': '',
                    'Close_Out_Calculation': '',
                    'Project_End_Reason___Other': ''
                }

            results['to_add'].append({
                'Action': 'Add Family Enrollment',
                'Client_ID': pa_client_id,
                'Client_Name': family_details['pa_info']['Name'] if family_details['pa_info'] else '',
                'Participant_Site_Identifier': pa_psi,
                'Alien_Number': alien_number,
                'CT_Program_Name': ct_program,
                'Enroll_Date': consolidated_start,
                'Exit_Date': consolidated_end if pd.notna(consolidated_end) else None,
                'Exit_Reason': exit_reason_data['Exit_Reason'],
                'Project_End_Reason___Other': exit_reason_data['Project_End_Reason___Other'],
                'Close_Out_Calculation': exit_reason_data['Close_Out_Calculation'],
                'FamilyAcct': family_acct,
                'Family_Member_Count': len(family_member_ids),
                'Head_of_Enrollment': 'Principal Applicant',
                'Source': 'Family ETO Consolidation',
                'Source_ETO_Project_Name': source_project_names,
                'Source_ETO_Response_IDs': ', '.join([str(r) for r in group['Response_ID'].dropna().unique()[:5]]),
                'Earliest_ETO_Start_Date': earliest_start,
                'Latest_ETO_End_Date': latest_end,
                'Number_of_ETO_Enrollments_Consolidated': num_eto_enrollments,
                'Calculation_Notes': f'Family enrollment: {len(family_member_ids)} members. Consolidated from {num_eto_enrollments} ETO enrollments across family members.'
            })
        
        elif pa_client_id in ct_check['members_with_fy26']:
            # PA already has overlapping enrollment - needs manual family expansion
            results['errors'].append({
                'Error_Type': 'Family - PA Has Overlapping Enrollment',
                'Error_Severity': 'Medium',
                'FamilyAcct': family_acct,
                'PA_Client_ID': pa_client_id,
                'CT_Program_Name': ct_program,
                'Consolidated_Start': consolidated_start,
                'Consolidated_End': consolidated_end,
                'Error_Description': 'PA already has this enrollment. Other family members need to be added to it manually.',
                'Suggested_Resolution': 'Manually expand PA enrollment in CT to include all family members'
            })
        
        else:
            # Mixed state - some have it, some don't.
            # Only raise this error if the overlapping CT enrollments actually touch FY26.
            # If all overlapping CT enrollments are pre-FY26 closed records, this is just
            # historical noise and not actionable for the current reconciliation window.
            if len(ct_check['members_with_fy26']) > 0:
                results['errors'].append({
                    'Error_Type': 'Family - Mixed Enrollment State',
                    'Error_Severity': 'High',
                    'FamilyAcct': family_acct,
                    'PA_Client_ID': pa_client_id,
                    'CT_Program_Name': ct_program,
                    'Members_With_Enrollment': ', '.join([str(m) for m in ct_check['members_with']]),
                    'Members_Without_Enrollment': ', '.join([str(m) for m in ct_check['members_without']]),
                    'Error_Description': 'Some family members have this enrollment, others don\'t',
                    'Suggested_Resolution': 'Manually review and ensure all family members are in the same enrollment'
                })
    
    logger.info(f"Completed processing {processed} family-program combinations")
    logger.info(f"  Family enrollments to add: {len(results['to_add'])}")
    logger.info(f"  Family enrollments to close: {len(results['to_close'])}")  # TODO: Implement close logic
    logger.info(f"  Family errors flagged: {len(results['errors'])}")
    
    return results


def check_family_ct_enrollment_status(family_member_ids: List, ct_program: str,
                                     ct_enrollments: pd.DataFrame, ct_enrollments_all: pd.DataFrame,
                                     eto_start: pd.Timestamp, eto_end: pd.Timestamp,
                                     logger: Logger) -> Dict:
    """
    Check CT enrollment status for all family members.
    
    Returns dict with:
    - all_have_enrollment: bool
    - none_have_enrollment: bool
    - pa_has_overlapping: bool (if PA has it but dates wrong)
    - members_with: list of client_ids with enrollment
    - members_without: list of client_ids without enrollment
    """
    members_with = []
    members_with_fy26 = []
    members_without = []
    members_without_fy26 = []
    pa_has_overlapping = False
    
    # Check each family member
    for member_id in family_member_ids:
        member_enrollments = ct_enrollments_all[
            (ct_enrollments_all['Client_ID'] == member_id) &
            (ct_enrollments_all['Program'] == ct_program)
        ]
        
        if len(member_enrollments) > 0:
            # Check if any enrollment overlaps with ETO dates.
            # We track two separate lists:
            #   has_overlap     — overlaps ETO dates (used for all_have_enrollment / close path)
            #   has_fy26_overlap — overlaps ETO dates AND touches FY26 (used for error conditions)
            # We deliberately do NOT require FY26 relevance for the close path — a pre-FY26
            # open CT enrollment still needs closing, and a pre-FY26 closed enrollment may need
            # its date corrected to one that crosses into FY26.
            has_overlap = False
            has_fy26_overlap = False
            for _, ct_row in member_enrollments.iterrows():
                ct_start = ct_row['Enroll_Date']
                ct_end = ct_row['Exit_Date'] if pd.notna(ct_row['Exit_Date']) else pd.Timestamp('2099-12-31')

                eto_end_compare = eto_end if pd.notna(eto_end) else pd.Timestamp('2099-12-31')
                overlaps_eto = ct_start <= eto_end_compare and eto_start <= ct_end

                if overlaps_eto:
                    has_overlap = True
                    if ct_end >= FY26_START:
                        has_fy26_overlap = True
                    break
            
            if has_overlap:
                members_with.append(member_id)
                if has_fy26_overlap:
                    members_with_fy26.append(member_id)
                else:
                    # Overlaps ETO dates but not FY26 — pre-FY26 CT history only
                    members_without_fy26.append(member_id)
            else:
                members_without.append(member_id)
                members_without_fy26.append(member_id)
        else:
            members_without.append(member_id)
            members_without_fy26.append(member_id)
    
    # CT family enrollments are held by the PA only — non-PA members never have their own
    # CT enrollment record. all_have_enrollment (all members have CT) is therefore almost
    # always False for real families and MUST NOT be used as the close path condition.
    # The caller checks pa_client_id in members_with directly instead.
    #
    # none_have_enrollment uses members_with_fy26 so pre-FY26 closed CT history does NOT
    # block the creation of a new FY26 enrollment.
    return {
        'all_have_enrollment': len(members_without) == 0,  # kept for compat but not used for close path
        'none_have_enrollment': len(members_with_fy26) == 0,
        'pa_has_overlapping': None,  # Deprecated sentinel — callers check members_with directly
        'members_with': members_with,
        'members_with_fy26': members_with_fy26,
        'members_without': members_without,
        'members_without_fy26': members_without_fy26,
    }


def find_orphaned_ct_enrollments(ct_enrollments: pd.DataFrame,
                                eto_combined: pd.DataFrame,
                                equivalencies_df: pd.DataFrame,
                                logger: Logger,
                                eto_excluded: pd.DataFrame = None,
                                key_df: pd.DataFrame = None) -> Tuple[pd.DataFrame, Dict]:
    """
    Find CT enrollments that have no corresponding ETO enrollment.
    
    Args:
        ct_enrollments: DataFrame of CT enrollments
        eto_combined: DataFrame of combined ETO enrollments (post funding-filter)
        equivalencies_df: DataFrame with mapping table
        logger: Logger instance
        eto_excluded: DataFrame of ETO enrollments excluded by funding filter (optional)
        key_df: DataFrame mapping ETO Participant IDs to CT Client IDs (optional).
                Used to distinguish "client not in Key file" from "client in Key file
                but has no ETO enrollments in a mapped project".
    
    Returns:
        Tuple of (DataFrame of orphaned CT enrollments, diagnostic dictionary)
    """
    logger.section("FINDING ORPHANED CT ENROLLMENTS")
    
    orphaned = []
    diagnostics = {
        'by_program': {},
        'by_date_range': {'before_fy26': 0, 'in_fy26': 0, 'after_fy26': 0, 'unknown': 0},
        'by_status': {'open': 0, 'closed': 0},
        'by_reason': {
            'funding_excluded': 0,
            'not_in_key_file': 0,
            'in_key_no_eto_enrollments': 0,
            'eto_record_wrong_project': 0,
        }
    }
    funding_excluded_detail = []  # Rows for the QA tab

    # Build set of CT Client IDs present in the Key file (for no_eto_record sub-classification).
    # Client_IDs are already normalized to plain integer strings by standardize_column_names,
    # so a simple str() comparison is sufficient here.
    key_client_ids = set()
    if key_df is not None and 'Client_ID' in key_df.columns:
        key_client_ids = set(key_df['Client_ID'].dropna().astype(str).unique())
    
    # Pre-build sets and lookups for fast lookup (done once, not inside the loop)
    eto_combined_clients = set(eto_combined['Client_ID'].dropna().unique()) if len(eto_combined) > 0 else set()
    # PSI -> Client_ID bridge (deduplicated)
    psi_bridge = eto_combined[['Participant_Site_Identifier', 'Client_ID']].dropna().drop_duplicates() if len(eto_combined) > 0 else pd.DataFrame(columns=['Participant_Site_Identifier', 'Client_ID'])
    # Client_ID -> list of PSIs (for fast reverse lookup)
    cid_to_psis = psi_bridge.groupby('Client_ID')['Participant_Site_Identifier'].apply(set).to_dict()
    # eto_excluded comes from the funding filter which runs before the Key file join,
    # so it has Participant_Site_Identifier but not Client_ID yet. Use whichever is available.
    if eto_excluded is not None and len(eto_excluded) > 0:
        if 'Client_ID' in eto_excluded.columns:
            eto_excluded_clients = set(eto_excluded['Client_ID'].dropna().unique())
        elif 'Participant_Site_Identifier' in eto_excluded.columns:
            # Map Participant_Site_Identifier -> Client_ID via eto_combined if possible
            psi_to_cid = eto_combined[['Participant_Site_Identifier', 'Client_ID']].dropna().drop_duplicates()
            excluded_psi = set(eto_excluded['Participant_Site_Identifier'].dropna().unique())
            mapped = psi_to_cid[psi_to_cid['Participant_Site_Identifier'].isin(excluded_psi)]
            eto_excluded_clients = set(mapped['Client_ID'].dropna().unique())
        else:
            eto_excluded_clients = set()
    else:
        eto_excluded_clients = set()
    
    # Get list of CT programs that should have ETO equivalents
    # Check all three columns: primary, secondary, and third
    ct_programs_in_mapping = set()
    
    if 'CT Prog enrollment name' in equivalencies_df.columns:
        ct_programs_in_mapping.update(equivalencies_df['CT Prog enrollment name'].dropna().unique())
    
    if 'Secondary CT Enrollment' in equivalencies_df.columns:
        ct_programs_in_mapping.update(equivalencies_df['Secondary CT Enrollment'].dropna().unique())
    
    if 'Third CT Enrollment' in equivalencies_df.columns:
        ct_programs_in_mapping.update(equivalencies_df['Third CT Enrollment'].dropna().unique())
    
    ct_programs_in_mapping = list(ct_programs_in_mapping)
    
    # Filter CT enrollments to only those in mapping
    ct_mapped = ct_enrollments[ct_enrollments['Program'].isin(ct_programs_in_mapping)].copy()
    logger.info(f"Checking {len(ct_mapped):,} CT enrollments in mapped programs")
    
    # For each CT enrollment, check if there's a corresponding ETO enrollment
    for idx, ct_row in ct_mapped.iterrows():
        client_id = ct_row['Client_ID']
        ct_program = ct_row['Program']
        ct_start = ct_row['Enroll_Date']
        ct_end = ct_row['Exit_Date']
        
        # Get ETO project names that map to this CT program
        # Check all three columns (case-insensitive, trim spaces)
        eto_projects = set()
        ct_program_normalized = str(ct_program).strip().lower()
        
        # Primary column
        primary_matches = equivalencies_df[
            equivalencies_df['CT Prog enrollment name'].astype(str).str.strip().str.lower() == ct_program_normalized
        ]
        if not primary_matches.empty:
            eto_projects.update(primary_matches['ETO proj enrollment name'].dropna().tolist())
        
        # Secondary column
        if 'Secondary CT Enrollment' in equivalencies_df.columns:
            secondary_matches = equivalencies_df[
                equivalencies_df['Secondary CT Enrollment'].astype(str).str.strip().str.lower() == ct_program_normalized
            ]
            if not secondary_matches.empty:
                eto_projects.update(secondary_matches['ETO proj enrollment name'].dropna().tolist())
        
        # Third column
        if 'Third CT Enrollment' in equivalencies_df.columns:
            third_matches = equivalencies_df[
                equivalencies_df['Third CT Enrollment'].astype(str).str.strip().str.lower() == ct_program_normalized
            ]
            if not third_matches.empty:
                eto_projects.update(third_matches['ETO proj enrollment name'].dropna().tolist())
        
        eto_projects = list(eto_projects)
        
        # Find ETO enrollments for this client with these project names (case-insensitive)
        if eto_projects:
            eto_projects_normalized = [str(p).strip().lower() for p in eto_projects]
            eto_match = eto_combined[
                (eto_combined['Client_ID'] == client_id) &
                (eto_combined['Project_Name'].astype(str).str.strip().str.lower().isin(eto_projects_normalized))
            ]
        else:
            eto_match = pd.DataFrame()  # No projects to match
        
        if eto_match.empty:
            # No ETO enrollment found - determine most likely reason.
            # First, check if the client has an excluded ETO record specifically for the
            # project(s) that map to THIS CT program. A client-level check (eto_excluded_clients)
            # is too broad: a client may have an excluded record for a completely different
            # project, which would incorrectly classify this CT enrollment as funding-excluded.
            client_psis = cid_to_psis.get(client_id, set())
            eto_projects_normalized_set = set(str(p).strip().lower() for p in eto_projects)
            if eto_excluded is not None and len(eto_excluded) > 0 and client_psis and eto_projects_normalized_set:
                excluded_eto = eto_excluded[
                    eto_excluded['Participant_Site_Identifier'].isin(client_psis) &
                    eto_excluded['Project_Name'].astype(str).str.strip().str.lower().isin(eto_projects_normalized_set)
                ]
            else:
                excluded_eto = pd.DataFrame()
            has_project_specific_exclusion = len(excluded_eto) > 0

            if has_project_specific_exclusion:
                reason = 'Funding-excluded: ETO record exists but did not meet funding requirements (e.g. not NJOR/RSIG)'
                reason_key = 'funding_excluded'
                # Build QA detail rows linking this CT enrollment to the excluded ETO records.
                # excluded_eto is already filtered to this client + project and is non-empty
                # (that's what has_project_specific_exclusion confirmed); just deduplicate.
                # Deduplicate: use Response_ID if available, otherwise fall back to PSI+Project+StartDate
                if 'Response_ID' in excluded_eto.columns and excluded_eto['Response_ID'].notna().any():
                    excluded_eto = excluded_eto.drop_duplicates(
                        subset=['Participant_Site_Identifier', 'Project_Name', 'Response_ID']
                    )
                else:
                    excluded_eto = excluded_eto.drop_duplicates(
                        subset=['Participant_Site_Identifier', 'Project_Name', 'Project_Start_Date']
                    )
                for _, eto_row in excluded_eto.iterrows():
                    funding_excluded_detail.append({
                        # CT side
                        'CT_EnrollID': ct_row['EnrollID'],
                        'CT_Client_ID': client_id,
                        'CT_Client_Name': ct_row.get('Name'),
                        'CT_Program_Name': ct_program,
                        'CT_Enroll_Date': ct_start,
                        'CT_Exit_Date': ct_end if pd.notna(ct_end) else None,
                        'CT_Still_Enrolled': 'Yes' if pd.isna(ct_end) else 'No',
                        # ETO side
                        'ETO_Participant_Site_Identifier': eto_row.get('Participant_Site_Identifier'),
                        'ETO_Response_ID': eto_row.get('Response_ID') if pd.notna(eto_row.get('Response_ID')) else f"{eto_row.get('Participant_Site_Identifier')}_{eto_row.get('Project_Name')}_{eto_row.get('Project_Start_Date')}",
                        'ETO_Project_Name': eto_row.get('Project_Name'),
                        'ETO_Project_Start_Date': eto_row.get('Project_Start_Date'),
                        'ETO_Project_End_Date': eto_row.get('Project_End_Date'),
                        'ETO_Funding_Source': eto_row.get('Funding_Source'),
                        'ETO_Secondary_Funding': eto_row.get('Secondary_Funding_Stream'),
                        'ETO_Exclusion_Reason': eto_row.get('Exclusion_Reason', 'Did not meet funding requirements'),
                        'Note': 'CT enrollment is orphaned because the matching ETO record was excluded by the funding filter. Review if CT program funding rule is correct.'
                    })
            elif client_id not in eto_combined_clients:
                # Sub-classify: is this client missing from the Key file entirely,
                # or are they in the Key file but just have no ETO enrollments in a mapped project?
                if key_client_ids and str(client_id) not in key_client_ids:
                    reason = 'Not in Key file: no ETO Participant ID linked to this CT Client ID — client may never have been in ETO'
                    reason_key = 'not_in_key_file'
                else:
                    reason = 'In Key file but no ETO enrollments: client has an ETO Participant ID but no enrollments in any mapped ETO project'
                    reason_key = 'in_key_no_eto_enrollments'
            else:
                reason = 'Wrong project: Client has ETO records but none matching the ETO projects that map to this CT program'
                reason_key = 'eto_record_wrong_project'
            
            orphaned.append({
                'EnrollID': ct_row['EnrollID'],
                'Client_ID': client_id,
                'Client_Name': ct_row.get('Name'),
                'Alien_Number': ct_row.get('Alien Number'),
                'CT_Program_Name': ct_program,
                'Enroll_Date': ct_start,
                'Exit_Date': ct_end if pd.notna(ct_end) else None,
                'Still_Enrolled': 'Yes' if pd.isna(ct_end) else 'No',
                'Days_Enrolled': ct_row.get('Number of Days Enrolled'),
                'Orphan_Reason': reason_key,
                'Issue': reason,
            })
            
            # DIAGNOSTIC: Track by reason
            diagnostics['by_reason'][reason_key] += 1
            
            # DIAGNOSTIC: Track by program
            if ct_program not in diagnostics['by_program']:
                diagnostics['by_program'][ct_program] = {
                    'count': 0, 'open': 0, 'closed': 0,
                    'funding_excluded': 0, 'not_in_key_file': 0,
                    'in_key_no_eto_enrollments': 0, 'eto_record_wrong_project': 0
                }
            diagnostics['by_program'][ct_program]['count'] += 1
            diagnostics['by_program'][ct_program][reason_key] += 1
            
            # DIAGNOSTIC: Track by status
            if pd.isna(ct_end):
                diagnostics['by_status']['open'] += 1
                diagnostics['by_program'][ct_program]['open'] += 1
            else:
                diagnostics['by_status']['closed'] += 1
                diagnostics['by_program'][ct_program]['closed'] += 1
            
            # DIAGNOSTIC: Track by date range
            if pd.notna(ct_start):
                if ct_start < FY26_START:
                    if pd.isna(ct_end) or ct_end >= FY26_START:
                        diagnostics['by_date_range']['in_fy26'] += 1
                    else:
                        diagnostics['by_date_range']['before_fy26'] += 1
                elif ct_start > FY26_END:
                    diagnostics['by_date_range']['after_fy26'] += 1
                else:
                    diagnostics['by_date_range']['in_fy26'] += 1
            else:
                diagnostics['by_date_range']['unknown'] += 1
    
    orphaned_df = pd.DataFrame(orphaned)
    
    total = len(orphaned_df)
    logger.info(f"Found {total:,} orphaned CT enrollments")
    
    logger.info("")
    logger.info("  --- ORPHANED ENROLLMENTS: STATUS ---")
    logger.info(f"  Open (still enrolled):  {diagnostics['by_status']['open']:>5,}")
    logger.info(f"  Closed:                 {diagnostics['by_status']['closed']:>5,}")
    
    logger.info("")
    logger.info("  --- ORPHANED ENROLLMENTS: REASON ---")
    logger.info(f"  Not in Key file:              {diagnostics['by_reason']['not_in_key_file']:>5,}  (no ETO Participant ID linked to this CT Client ID)")
    logger.info(f"  In Key, no ETO enrollments:   {diagnostics['by_reason']['in_key_no_eto_enrollments']:>5,}  (has ETO Participant ID but no enrollments in mapped projects)")
    logger.info(f"  ETO record, wrong project:    {diagnostics['by_reason']['eto_record_wrong_project']:>5,}  (has ETO records but none map to this CT program)")
    logger.info(f"  Funding-excluded:             {diagnostics['by_reason']['funding_excluded']:>5,}  (ETO record exists but excluded by funding filter)")
    
    logger.info("")
    logger.info("  --- ORPHANED ENROLLMENTS: BY PROGRAM ---")
    sorted_programs = sorted(diagnostics['by_program'].items(), key=lambda x: x[1]['count'], reverse=True)
    for program, stats in sorted_programs:
        open_pct = f"{stats['open']/stats['count']*100:.0f}% open" if stats['count'] > 0 else ''
        reasons = []
        if stats['not_in_key_file'] > 0:
            reasons.append(f"not in key: {stats['not_in_key_file']}")
        if stats['in_key_no_eto_enrollments'] > 0:
            reasons.append(f"in key/no ETO: {stats['in_key_no_eto_enrollments']}")
        if stats['eto_record_wrong_project'] > 0:
            reasons.append(f"wrong project: {stats['eto_record_wrong_project']}")
        if stats['funding_excluded'] > 0:
            reasons.append(f"funding-excluded: {stats['funding_excluded']}")
        reason_str = '  |  '.join(reasons)
        logger.info(f"  {program:<55} {stats['count']:>4,} total  ({open_pct})  {reason_str}")
    
    logger.info(f"  Funding-excluded QA detail rows built: {len(funding_excluded_detail):,}")
    
    return orphaned_df, diagnostics, funding_excluded_detail


# ============================================================================
# OUTPUT FUNCTIONS
# ============================================================================

def create_summary_report(eto_combined: pd.DataFrame,
                         eto_excluded: pd.DataFrame,
                         ct_enrollments: pd.DataFrame,
                         results: Dict,
                         orphaned_ct: pd.DataFrame,
                         files_loaded: Dict,
                         logger: Logger,
                         files_modified: Dict = None) -> Dict[str, pd.DataFrame]:
    """
    Create comprehensive summary report with multiple tabs.
    
    Returns:
        Dictionary of DataFrames for each tab
    """
    logger.section("CREATING SUMMARY REPORT")
    
    summary_tabs = {}
    
    # Tab 1 - Overall Summary
    fy26_count = eto_combined['_is_fy26'].sum() if '_is_fy26' in eto_combined.columns else len(eto_combined)
    
    overall_summary = {
        'Metric': [
            'Total ETO enrollments loaded (all funding sources)',
            'Total ETO enrollments meeting project funding requirements',
            'Total ETO enrollments excluded (did not meet funding requirements)',
            'Total ETO enrollments in FY26 (after funding filter)',
            'Total ETO enrollments outside FY26 (after funding filter, used for closing CT only)',
            'Total CT enrollments in FY26',
            'Total CT enrollments needing to be added (FY26 only)',
            'Total CT enrollments needing to be closed (any date)',
            'Total errors flagged',
            'Total orphaned CT enrollments',
            'Processing Date',
            'FY26 Date Range'
        ],
        'Value': [
            len(eto_combined) + len(eto_excluded),
            len(eto_combined),
            len(eto_excluded),
            fy26_count,
            len(eto_combined) - fy26_count,
            len(ct_enrollments),
            len(results['to_add']),
            len(results['to_close']),
            len(results['errors']),
            len(orphaned_ct),
            datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
            f"{FY26_START.strftime('%Y-%m-%d')} to {FY26_END.strftime('%Y-%m-%d')}"
        ]
    }
    summary_tabs['Overall Summary'] = pd.DataFrame(overall_summary)
    
    # Add files loaded info
    files_info = []
    for file_type, file_name in files_loaded.items():
        modified = (files_modified or {}).get(file_type, '')
        files_info.append({
            'File Type': file_type,
            'File Name': file_name,
            'Last Modified': modified
        })
    if files_info:
        summary_tabs['Files Loaded'] = pd.DataFrame(files_info)
    
    # Tab 2 - By Program
    if results['to_add'] or results['to_close'] or results['errors']:
        program_stats = []
        
        # Get all unique programs
        all_programs = set()
        if results['to_add']:
            all_programs.update(pd.DataFrame(results['to_add'])['CT_Program_Name'].unique())
        if results['errors']:
            errors_df = pd.DataFrame(results['errors'])
            all_programs.update(errors_df[errors_df['CT_Program_Name'].notna()]['CT_Program_Name'].unique())
        
        for program in sorted(all_programs):
            to_add_count = len([x for x in results['to_add'] if x['CT_Program_Name'] == program]) if results['to_add'] else 0
            to_close_count = len([x for x in results['to_close'] if x['CT_Program_Name'] == program]) if results['to_close'] else 0
            error_count = len([x for x in results['errors'] if x.get('CT_Program_Name') == program]) if results['errors'] else 0
            orphaned_count = len(orphaned_ct[orphaned_ct['CT_Program_Name'] == program]) if len(orphaned_ct) > 0 else 0
            
            program_stats.append({
                'CT_Program_Name': program,
                'Enrollments_To_Add': to_add_count,
                'Enrollments_To_Close': to_close_count,
                'Errors': error_count,
                'Orphaned_CT_Enrollments': orphaned_count
            })
        
        summary_tabs['By Program'] = pd.DataFrame(program_stats)
    
    # Tab 3 - By Error Type
    if results['errors']:
        errors_df = pd.DataFrame(results['errors'])
        error_type_counts = errors_df['Error_Type'].value_counts().reset_index()
        error_type_counts.columns = ['Error_Type', 'Count']
        error_type_counts['Percentage'] = (error_type_counts['Count'] / len(errors_df) * 100).round(2)
        summary_tabs['By Error Type'] = error_type_counts
    
    # Tab 4 - Data Quality Metrics
    dq_metrics = []
    
    # Clients in ETO but not in CT
    if 'Client_ID' in eto_combined.columns:
        eto_clients = set(eto_combined['Client_ID'].dropna().unique())
        ct_clients = set(ct_enrollments['Client_ID'].dropna().unique())
        dq_metrics.append({
            'Metric': 'Clients in ETO but not in CT',
            'Count': len(eto_clients - ct_clients)
        })
        dq_metrics.append({
            'Metric': 'Clients in CT but not in ETO',
            'Count': len(ct_clients - eto_clients)
        })
    
    # Duplicate Response IDs
    if 'Response_ID' in eto_combined.columns:
        duplicate_response_ids = eto_combined['Response_ID'].duplicated().sum()
        dq_metrics.append({
            'Metric': 'Duplicate ETO Response IDs',
            'Count': duplicate_response_ids
        })
    
    # Unmapped projects
    unmapped_count = len([x for x in results['errors'] if x['Error_Type'] == 'Project Name Not Mapped'])
    dq_metrics.append({
        'Metric': 'ETO Projects Not in Equivalencies',
        'Count': unmapped_count
    })
    
    # Invalid dates
    invalid_dates_count = len([x for x in results['errors'] if x['Error_Type'] == 'Invalid Dates'])
    dq_metrics.append({
        'Metric': 'Records with Invalid Dates',
        'Count': invalid_dates_count
    })
    
    if dq_metrics:
        summary_tabs['Data Quality Metrics'] = pd.DataFrame(dq_metrics)
    
    logger.info(f"Created summary report with {len(summary_tabs)} tabs")
    
    return summary_tabs


def create_diagnostic_sheets(results: Dict, orphaned_diagnostics: Dict, eto_combined: pd.DataFrame, logger: Logger) -> Dict[str, pd.DataFrame]:
    """
    Create diagnostic sheets for QA and troubleshooting.
    
    Returns:
        Dictionary of DataFrames for diagnostic sheets
    """
    logger.section("CREATING DIAGNOSTIC SHEETS")
    
    diagnostic_sheets = {}
    
    # 0. RAW FILE BREAKDOWN - Show exactly what was loaded from each file
    if hasattr(eto_combined, '_project_breakdown_by_file'):
        raw_breakdown_df = pd.DataFrame(eto_combined._project_breakdown_by_file)
        if not raw_breakdown_df.empty:
            # Add source file display names
            source_file_names = {
                'wfd': 'Workforce Development (WFD)',
                'safety_wellness': 'Safety & Wellness',
                'adult_ed': 'Adult Education',
                'youth': 'Youth Services',
                'fincap': 'Financial Capability'
            }
            raw_breakdown_df['Source_File_Display'] = raw_breakdown_df['Source_File'].map(source_file_names)
            
            # Reorder columns
            raw_breakdown_df = raw_breakdown_df[['Source_File_Display', 'Project_Name', 'Enrollment_Count']]
            raw_breakdown_df.columns = ['Source File', 'Project Name (as loaded)', 'Enrollments']
            
            # Sort by source file then count descending
            raw_breakdown_df = raw_breakdown_df.sort_values(['Source File', 'Enrollments'], ascending=[True, False])
            
            diagnostic_sheets['DIAG - Raw File Breakdown'] = raw_breakdown_df
            logger.info(f"  ✓ Raw File Breakdown: {len(raw_breakdown_df)} file-project combinations")
    
    # 0a. ETO Project Processing Summary (comprehensive overview)
    logger.info("Creating comprehensive ETO project processing summary...")
    
    # Count enrollments by project at each stage
    project_summary = []
    
    # Get all unique projects from the combined ETO data
    all_projects = eto_combined['Project_Name'].value_counts().to_dict()
    
    for project_name, total_count in all_projects.items():
        project_data = {
            'ETO_Project_Name': project_name,
            'Total_in_ETO': total_count,
            'With_Valid_Client_ID': 0,
            'In_FY26': 0,
            'With_NJOR_Funding': 0,
            'In_Equivalencies_Table': 'No',
            'Successfully_Mapped_to_CT': 0,
            'Failed_to_Map': 0,
            'Maps_To_CT_Programs': '',
            'Sample_Response_IDs': ''
        }
        
        # Count with valid Client_ID
        project_records = eto_combined[eto_combined['Project_Name'] == project_name]
        with_client = project_records[project_records['Client_ID'].notna()]
        project_data['With_Valid_Client_ID'] = len(with_client)
        
        # Count in FY26 (these would have been filtered already in eto_combined after filtering)
        # Since eto_combined is already filtered to FY26, all records are in FY26
        project_data['In_FY26'] = total_count
        
        # Count with NJOR funding
        if 'Funding_Source' in project_records.columns:
            njor_records = project_records[
                project_records['Funding_Source'].astype(str).str.upper().str.contains('NJOR', na=False) |
                (project_records.get('Secondary_Funding_Stream', pd.Series()).astype(str).str.upper().str.contains('NJOR', na=False))
            ]
            project_data['With_NJOR_Funding'] = len(njor_records)
        
        # Check if in equivalencies and get mapping info
        if results['diagnostics'].get('project_mapping_stats') and project_name in results['diagnostics']['project_mapping_stats']:
            stats = results['diagnostics']['project_mapping_stats'][project_name]
            project_data['In_Equivalencies_Table'] = 'Yes'
            project_data['Successfully_Mapped_to_CT'] = stats['mapped']
            project_data['Failed_to_Map'] = stats['unmapped']
            project_data['Maps_To_CT_Programs'] = ', '.join(stats['ct_programs']) if stats['ct_programs'] else 'ERROR'
            project_data['Sample_Response_IDs'] = ', '.join([str(x) for x in stats['sample_response_ids'][:3]])
        else:
            project_data['In_Equivalencies_Table'] = 'No'
            # Get sample Response IDs
            sample_ids = project_records['Response_ID'].head(3).tolist() if 'Response_ID' in project_records.columns else []
            project_data['Sample_Response_IDs'] = ', '.join([str(x) for x in sample_ids])
        
        # Add source file info
        if '_source_file' in project_records.columns:
            source_files = project_records['_source_file'].unique()
            project_data['Source_Files'] = ', '.join(source_files)
        
        project_summary.append(project_data)
    
    # Create DataFrame and add computed columns
    if not project_summary:
        # No projects to process - create empty DataFrame with expected structure
        logger.warning("  ⚠️  No ETO projects to analyze (eto_combined is empty)")
        project_summary_df = pd.DataFrame(columns=[
            'ETO_Project_Name', 'Total_in_ETO', 'With_Valid_Client_ID', 'In_FY26',
            'With_NJOR_Funding', 'In_Equivalencies_Table', 'Successfully_Mapped_to_CT',
            'Failed_to_Map', 'Maps_To_CT_Programs', 'Sample_Response_IDs', 'Source_Files',
            'Lost_No_Client_ID', 'Lost_No_NJOR', 'Processing_Status'
        ])
    else:
        project_summary_df = pd.DataFrame(project_summary)
        
        # Add computed columns
        project_summary_df['Lost_No_Client_ID'] = project_summary_df['Total_in_ETO'] - project_summary_df['With_Valid_Client_ID']
        project_summary_df['Lost_No_NJOR'] = project_summary_df['With_Valid_Client_ID'] - project_summary_df['With_NJOR_Funding']
        project_summary_df['Processing_Status'] = project_summary_df.apply(
            lambda x: 'Fully Processed' if x['Successfully_Mapped_to_CT'] > 0 and x['Failed_to_Map'] == 0
            else ('Partially Processed' if x['Successfully_Mapped_to_CT'] > 0
            else ('Not in Equivalencies' if x['In_Equivalencies_Table'] == 'No'
            else ('No NJOR Funding' if x['With_NJOR_Funding'] == 0
            else 'Other Issue'))),
            axis=1
        )
    
    # Reorder columns for better readability
    column_order = [
        'ETO_Project_Name',
        'Processing_Status',
        'Total_in_ETO',
        'With_Valid_Client_ID',
        'Lost_No_Client_ID',
        'With_NJOR_Funding',
        'Lost_No_NJOR',
        'In_Equivalencies_Table',
        'Successfully_Mapped_to_CT',
        'Failed_to_Map',
        'Maps_To_CT_Programs',
        'Sample_Response_IDs',
        'Source_Files'
    ]
    
    # Only include columns that exist
    column_order = [col for col in column_order if col in project_summary_df.columns]
    project_summary_df = project_summary_df[column_order]
    
    # Sort by total count descending
    project_summary_df = project_summary_df.sort_values('Total_in_ETO', ascending=False)
    
    diagnostic_sheets['DIAG - ETO Project Summary'] = project_summary_df
    logger.info(f"  ✓ ETO Project Processing Summary: {len(project_summary_df)} projects")
    
    # NEW: ETO Source File Breakdown
    logger.info("Creating ETO source file breakdown...")
    
    source_file_details = []
    
    # Define source file names for better display
    source_file_map = {
        'wfd': 'Workforce Development (WFD)',
        'safety_wellness': 'Safety & Wellness',
        'adult_ed': 'Adult Education',
        'youth': 'Youth Services',
        'fincap': 'Financial Capability'
    }
    
    if '_source_file' in eto_combined.columns:
        for source_key in ['wfd', 'safety_wellness', 'adult_ed', 'youth', 'fincap']:
            source_records = eto_combined[eto_combined['_source_file'] == source_key]
            
            if len(source_records) > 0:
                # Get project breakdown for this source
                projects_in_source = source_records['Project_Name'].value_counts()
                
                for project_name, count in projects_in_source.items():
                    project_data = {
                        'Source_File': source_file_map.get(source_key, source_key),
                        'Source_File_Key': source_key,
                        'ETO_Project_Name': project_name,
                        'Total_Enrollments': count,
                        'With_Valid_Client_ID': 0,
                        'With_NJOR_Funding': 0,
                        'In_Equivalencies': 'No',
                        'Successfully_Mapped_to_CT': 0,
                        'Maps_To_CT_Programs': '',
                        'Mapping_Status': 'Not Processed'
                    }
                    
                    # Count with valid Client ID
                    with_client = source_records[
                        (source_records['Project_Name'] == project_name) & 
                        (source_records['Client_ID'].notna())
                    ]
                    project_data['With_Valid_Client_ID'] = len(with_client)
                    
                    # Count with NJOR funding
                    njor_records = source_records[
                        (source_records['Project_Name'] == project_name) &
                        (source_records['Funding_Source'].astype(str).str.upper().str.contains('NJOR', na=False) |
                         source_records.get('Secondary_Funding_Stream', pd.Series()).astype(str).str.upper().str.contains('NJOR', na=False))
                    ]
                    project_data['With_NJOR_Funding'] = len(njor_records)
                    
                    # Get mapping info
                    if results['diagnostics'].get('project_mapping_stats') and project_name in results['diagnostics']['project_mapping_stats']:
                        stats = results['diagnostics']['project_mapping_stats'][project_name]
                        project_data['In_Equivalencies'] = 'Yes'
                        project_data['Successfully_Mapped_to_CT'] = stats['mapped']
                        project_data['Maps_To_CT_Programs'] = ', '.join(stats['ct_programs']) if stats['ct_programs'] else ''
                        
                        if stats['mapped'] > 0 and stats['unmapped'] == 0:
                            project_data['Mapping_Status'] = 'Fully Mapped'
                        elif stats['mapped'] > 0:
                            project_data['Mapping_Status'] = 'Partially Mapped'
                        else:
                            project_data['Mapping_Status'] = 'Failed to Map'
                    else:
                        project_data['Mapping_Status'] = 'Not in Equivalencies'
                    
                    source_file_details.append(project_data)
        
        if source_file_details:
            source_file_df = pd.DataFrame(source_file_details)
            
            # Add computed columns
            source_file_df['Lost_No_Client_ID'] = source_file_df['Total_Enrollments'] - source_file_df['With_Valid_Client_ID']
            source_file_df['Lost_No_NJOR'] = source_file_df['With_Valid_Client_ID'] - source_file_df['With_NJOR_Funding']
            source_file_df['Percent_Mapped'] = (source_file_df['Successfully_Mapped_to_CT'] / source_file_df['Total_Enrollments'] * 100).round(1)
            
            # Reorder columns
            column_order = [
                'Source_File',
                'ETO_Project_Name',
                'Total_Enrollments',
                'With_Valid_Client_ID',
                'Lost_No_Client_ID',
                'With_NJOR_Funding',
                'Lost_No_NJOR',
                'In_Equivalencies',
                'Successfully_Mapped_to_CT',
                'Percent_Mapped',
                'Mapping_Status',
                'Maps_To_CT_Programs'
            ]
            
            source_file_df = source_file_df[column_order]
            
            # Sort by source file, then by count descending
            source_file_df = source_file_df.sort_values(['Source_File', 'Total_Enrollments'], ascending=[True, False])
            
            diagnostic_sheets['DIAG - By Source File'] = source_file_df
            logger.info(f"  ✓ ETO Source File Breakdown: {len(source_file_df)} project-file combinations")
        
        # Also create a summary by source file
        source_summary = []
        for source_key in ['wfd', 'safety_wellness', 'adult_ed', 'youth', 'fincap']:
            source_records = eto_combined[eto_combined['_source_file'] == source_key]
            
            if len(source_records) > 0:
                unique_projects = source_records['Project_Name'].nunique()
                total_enrollments = len(source_records)
                with_client = len(source_records[source_records['Client_ID'].notna()])
                with_njor = len(source_records[
                    source_records['Funding_Source'].astype(str).str.upper().str.contains('NJOR', na=False) |
                    source_records.get('Secondary_Funding_Stream', pd.Series()).astype(str).str.upper().str.contains('NJOR', na=False)
                ])
                
                # Count successfully mapped (from the source file details we just created)
                mapped_from_source = sum([
                    d['Successfully_Mapped_to_CT'] 
                    for d in source_file_details 
                    if d['Source_File_Key'] == source_key
                ])
                
                source_summary.append({
                    'Source_File': source_file_map.get(source_key, source_key),
                    'Unique_Projects': unique_projects,
                    'Total_Enrollments': total_enrollments,
                    'With_Valid_Client_ID': with_client,
                    'Lost_No_Client_ID': total_enrollments - with_client,
                    'With_NJOR_Funding': with_njor,
                    'Lost_No_NJOR': with_client - with_njor,
                    'Successfully_Mapped_to_CT': mapped_from_source,
                    'Percent_Mapped': round(mapped_from_source / total_enrollments * 100, 1) if total_enrollments > 0 else 0
                })
        
        if source_summary:
            source_summary_df = pd.DataFrame(source_summary)
            
            # Add totals row
            totals = {
                'Source_File': 'TOTAL',
                'Unique_Projects': source_summary_df['Unique_Projects'].sum(),  # This will overcount shared projects
                'Total_Enrollments': source_summary_df['Total_Enrollments'].sum(),
                'With_Valid_Client_ID': source_summary_df['With_Valid_Client_ID'].sum(),
                'Lost_No_Client_ID': source_summary_df['Lost_No_Client_ID'].sum(),
                'With_NJOR_Funding': source_summary_df['With_NJOR_Funding'].sum(),
                'Lost_No_NJOR': source_summary_df['Lost_No_NJOR'].sum(),
                'Successfully_Mapped_to_CT': source_summary_df['Successfully_Mapped_to_CT'].sum(),
                'Percent_Mapped': round(source_summary_df['Successfully_Mapped_to_CT'].sum() / source_summary_df['Total_Enrollments'].sum() * 100, 1)
            }
            
            source_summary_df = pd.concat([source_summary_df, pd.DataFrame([totals])], ignore_index=True)
            
            diagnostic_sheets['DIAG - Source File Summary'] = source_summary_df
            logger.info(f"  ✓ ETO Source File Summary")
    
    # 1. Unmapped Projects Detail
    if results['diagnostics'].get('unmapped_projects_detail'):
        unmapped_df = pd.DataFrame(results['diagnostics']['unmapped_projects_detail'])
        unmapped_df = unmapped_df.sort_values(['ETO_Project_Name', 'Project_Start_Date'])
        diagnostic_sheets['DIAG - Unmapped Projects'] = unmapped_df
        logger.info(f"  ✓ Unmapped projects detail: {len(unmapped_df)} records")
    
    # 2. Project Mapping Summary
    if results['diagnostics'].get('project_mapping_stats'):
        mapping_stats = results['diagnostics']['project_mapping_stats']
        mapping_summary = []
        for project_name, stats in mapping_stats.items():
            mapping_summary.append({
                'ETO_Project_Name': project_name,
                'Total_Enrollments': stats['count'],
                'Successfully_Mapped': stats['mapped'],
                'Failed_to_Map': stats['unmapped'],
                'Maps_To_CT_Programs': ', '.join(stats['ct_programs']) if stats['ct_programs'] else 'NONE',
                'Number_of_CT_Programs': len(stats['ct_programs']),
                'Sample_Response_IDs': ', '.join([str(x) for x in stats['sample_response_ids'][:3]]),
                'Mapping_Status': 'Fully Mapped' if stats['unmapped'] == 0 else ('Partially Mapped' if stats['mapped'] > 0 else 'Not Mapped')
            })
        
        mapping_df = pd.DataFrame(mapping_summary)
        mapping_df = mapping_df.sort_values(['Mapping_Status', 'Total_Enrollments'], ascending=[True, False])
        diagnostic_sheets['DIAG - ETO Project Mapping'] = mapping_df
        logger.info(f"  ✓ Project mapping summary: {len(mapping_df)} unique projects")
    
    # 3. Orphaned CT by Program
    if orphaned_diagnostics.get('by_program'):
        orphaned_by_prog = []
        for program, stats in orphaned_diagnostics['by_program'].items():
            orphaned_by_prog.append({
                'CT_Program_Name': program,
                'Total_Orphaned': stats['count'],
                'Open_Enrollments': stats['open'],
                'Closed_Enrollments': stats['closed'],
                'Percent_Open': round(stats['open'] / stats['count'] * 100, 1) if stats['count'] > 0 else 0
            })
        
        orphaned_prog_df = pd.DataFrame(orphaned_by_prog)
        orphaned_prog_df = orphaned_prog_df.sort_values('Total_Orphaned', ascending=False)
        diagnostic_sheets['DIAG - Orphaned by Program'] = orphaned_prog_df
        logger.info(f"  ✓ Orphaned CT by program: {len(orphaned_prog_df)} programs")
    
    # 4. Orphaned CT by Date Range
    date_range_data = orphaned_diagnostics.get('by_date_range', {})
    if date_range_data:
        date_range_summary = pd.DataFrame([{
            'Date_Category': 'Before FY26 (closed before 10/1/2025)',
            'Count': date_range_data.get('before_fy26', 0),
            'Description': 'Enrollments that ended before FY26 started'
        }, {
            'Date_Category': 'In FY26 (overlapping FY26)',
            'Count': date_range_data.get('in_fy26', 0),
            'Description': 'Enrollments active during FY26 period'
        }, {
            'Date_Category': 'After FY26 (started after 9/30/2026)',
            'Count': date_range_data.get('after_fy26', 0),
            'Description': 'Enrollments starting after FY26 ended'
        }, {
            'Date_Category': 'Unknown (missing dates)',
            'Count': date_range_data.get('unknown', 0),
            'Description': 'Enrollments with missing date information'
        }])
        diagnostic_sheets['DIAG - Orphaned by Date'] = date_range_summary
        logger.info(f"  ✓ Orphaned CT by date range")
    
    # 5. Summary Diagnostic Dashboard
    total_orphaned = sum(orphaned_diagnostics.get('by_status', {}).values())
    dashboard = pd.DataFrame([
        {'Metric': 'Total Orphaned CT Enrollments', 'Value': total_orphaned, 'Category': 'Overview'},
        {'Metric': 'Orphaned - Still Open', 'Value': orphaned_diagnostics.get('by_status', {}).get('open', 0), 'Category': 'By Status'},
        {'Metric': 'Orphaned - Closed', 'Value': orphaned_diagnostics.get('by_status', {}).get('closed', 0), 'Category': 'By Status'},
        {'Metric': 'Orphaned in FY26 Date Range', 'Value': date_range_data.get('in_fy26', 0), 'Category': 'By Date Range'},
        {'Metric': 'Orphaned Before FY26', 'Value': date_range_data.get('before_fy26', 0), 'Category': 'By Date Range'},
        {'Metric': 'Percent Open', 'Value': f"{round(orphaned_diagnostics.get('by_status', {}).get('open', 0) / total_orphaned * 100, 1) if total_orphaned > 0 else 0}%", 'Category': 'Percentages'},
        {'Metric': 'Percent in FY26', 'Value': f"{round(date_range_data.get('in_fy26', 0) / total_orphaned * 100, 1) if total_orphaned > 0 else 0}%", 'Category': 'Percentages'},
        {'Metric': 'Unique ETO Projects Processed', 'Value': len(results['diagnostics'].get('project_mapping_stats', {})), 'Category': 'ETO Mapping'},
        {'Metric': 'ETO Projects Fully Mapped', 'Value': len([p for p, s in results['diagnostics'].get('project_mapping_stats', {}).items() if s['unmapped'] == 0]), 'Category': 'ETO Mapping'},
        {'Metric': 'ETO Projects Not Mapped', 'Value': len([p for p, s in results['diagnostics'].get('project_mapping_stats', {}).items() if s['mapped'] == 0]), 'Category': 'ETO Mapping'},
    ])
    diagnostic_sheets['DIAG - Summary Dashboard'] = dashboard
    logger.info(f"  ✓ Summary diagnostic dashboard")
    
    logger.info(f"Created {len(diagnostic_sheets)} diagnostic sheets")
    
    return diagnostic_sheets


def create_projected_caseload_analysis(eto_combined: pd.DataFrame,
                                       ct_enrollments: pd.DataFrame,
                                       results: Dict,
                                       logger: Logger) -> Dict[str, pd.DataFrame]:
    """
    Create caseload analysis: ETO enrollment summaries and a changes summary
    showing what actions the script is taking (adds, closes, errors).

    Returns:
        Dictionary of DataFrames for caseload analysis sheets
    """
    logger.section("CREATING CASELOAD ANALYSIS")
    
    caseload_sheets = {}
    
    # ========================================================================
    # 1. CT PROJECTED DATA (used by Changes Summary below)
    # ========================================================================
    logger.info("Building projected CT enrollment state for cross-system analysis...")
    
    # Start with current CT enrollments
    ct_projected = ct_enrollments.copy()
    ct_projected['_status'] = 'Existing'
    ct_projected['_action'] = 'No Change'
    
    # Apply closures - handle both EnrollID (Individual) and CT_EnrollID (Family)
    enrollids_to_close = {}
    for x in results['to_close']:
        enroll_id = x.get('EnrollID') or x.get('CT_EnrollID')
        if enroll_id:
            enrollids_to_close[enroll_id] = x['New_Exit_Date']
    
    for enroll_id, new_exit_date in enrollids_to_close.items():
        mask = ct_projected['EnrollID'] == enroll_id
        if mask.any():
            ct_projected.loc[mask, 'Exit_Date'] = new_exit_date
            ct_projected.loc[mask, '_action'] = 'Closed by Script'
    
    # Add new enrollments
    new_enrollments = []
    for idx, add_record in enumerate(results['to_add'], start=1):
        new_enrollments.append({
            'EnrollID': f'NEW_{idx}',
            'Client_ID': add_record['Client_ID'],
            'Name': add_record['Client_Name'],
            'Alien Number': add_record.get('Alien_Number'),
            'Program': add_record['CT_Program_Name'],
            'Enroll_Date': add_record['Enroll_Date'],
            'Exit_Date': add_record.get('Exit_Date'),
            '_status': 'New',
            '_action': 'Added by Script'
        })
    
    if new_enrollments:
        ct_projected = pd.concat([ct_projected, pd.DataFrame(new_enrollments)], ignore_index=True)
    
    # Filter to FY26 enrollments (open or closed within FY26)
    ct_projected_fy26 = ct_projected[
        (ct_projected['Enroll_Date'] <= FY26_END) &
        ((ct_projected['Exit_Date'] >= FY26_START) | (ct_projected['Exit_Date'].isna()))
    ].copy()
    
    # Add status indicators
    ct_projected_fy26['Enrollment_Status'] = ct_projected_fy26['Exit_Date'].apply(
        lambda x: 'Open' if pd.isna(x) else 'Closed'
    )
    
    # Calculate days enrolled
    ct_projected_fy26['Days_Enrolled_in_FY26'] = ct_projected_fy26.apply(
        lambda row: calculate_days_in_fy26(row['Enroll_Date'], row['Exit_Date']),
        axis=1
    )
    
    # ct_projected_fy26 is kept for use by Changes Summary below

    # ========================================================================
    # 2. ETO ENROLLMENTS ANALYSIS (FY26 + NJOR)
    # ========================================================================
    logger.info("Analyzing ETO enrollments...")
    
    # Filter ETO to FY26 and NJOR (what we actually processed)
    if '_is_fy26' in eto_combined.columns:
        eto_fy26 = eto_combined[eto_combined['_is_fy26'] == True].copy()
    else:
        eto_fy26 = eto_combined.copy()
    
    # Add status
    eto_fy26['Enrollment_Status'] = eto_fy26['Project_End_Date'].apply(
        lambda x: 'Open' if pd.isna(x) else 'Closed'
    )
    
    # Calculate days enrolled
    eto_fy26['Days_Enrolled_in_FY26'] = eto_fy26.apply(
        lambda row: calculate_days_in_fy26(row['Project_Start_Date'], row['Project_End_Date']),
        axis=1
    )
    
    # Summary by project
    eto_summary_by_project = eto_fy26.groupby('Project_Name').agg({
        'Response_ID': 'count',
        'Client_ID': 'nunique',
        'Enrollment_Status': lambda x: (x == 'Open').sum()
    }).reset_index()
    eto_summary_by_project.columns = ['Project_Name', 'Total_Enrollments', 'Unique_Clients', 'Open_Enrollments']
    eto_summary_by_project['Closed_Enrollments'] = eto_summary_by_project['Total_Enrollments'] - eto_summary_by_project['Open_Enrollments']
    
    # Add funding info
    funding_by_project = eto_fy26.groupby('Project_Name')['Funding_Source'].first().reset_index()
    eto_summary_by_project = eto_summary_by_project.merge(funding_by_project, on='Project_Name', how='left')
    
    eto_summary_by_project = eto_summary_by_project.sort_values('Total_Enrollments', ascending=False)
    
    caseload_sheets['ETO by Project'] = eto_summary_by_project
    logger.info(f"  ✓ ETO Summary by Project: {len(eto_summary_by_project)} projects")
    
    # Overall ETO statistics
    eto_overall = pd.DataFrame([{
        'Metric': 'Total ETO Enrollments (FY26 + NJOR/RSIG)',
        'Count': len(eto_fy26),
        'Category': 'Enrollments'
    }, {
        'Metric': 'Open ETO Enrollments',
        'Count': (eto_fy26['Enrollment_Status'] == 'Open').sum(),
        'Category': 'Enrollments'
    }, {
        'Metric': 'Closed ETO Enrollments',
        'Count': (eto_fy26['Enrollment_Status'] == 'Closed').sum(),
        'Category': 'Enrollments'
    }, {
        'Metric': 'Unique Clients in ETO',
        'Count': eto_fy26['Client_ID'].nunique(),
        'Category': 'Clients'
    }, {
        'Metric': 'Unique Projects',
        'Count': eto_fy26['Project_Name'].nunique(),
        'Category': 'Projects'
    }])
    
    caseload_sheets['ETO Overall'] = eto_overall
    logger.info(f"  ✓ ETO Overall Statistics")
    
    # ========================================================================
    # 4. ENROLLMENT CHANGES SUMMARY
    # ========================================================================
    
    changes_summary = pd.DataFrame([{
        'Change_Type': 'Enrollments to Add',
        'Count': len(results['to_add']),
        'Impact': 'Increases CT caseload',
        'Source': 'ETO enrollments in FY26'
    }, {
        'Change_Type': 'Enrollments to Close',
        'Count': len(results['to_close']),
        'Impact': 'Updates CT exit dates',
        'Source': 'ETO exit dates (any period)'
    }, {
        'Change_Type': 'Errors Flagged',
        'Count': len(results['errors']),
        'Impact': 'Requires manual review',
        'Source': 'Data quality issues'
    }, {
        'Change_Type': 'Orphaned CT Enrollments',
        'Count': len(ct_enrollments) - len(ct_projected_fy26[ct_projected_fy26['_action'] != 'Added by Script']),
        'Impact': 'In CT but not in ETO (FY26)',
        'Source': 'Reconciliation gaps'
    }])
    
    caseload_sheets['Changes Summary'] = changes_summary
    logger.info(f"  ✓ Changes Summary")
    
    logger.info(f"Created {len(caseload_sheets)} caseload analysis sheets")
    
    return caseload_sheets


def create_remp_exemption_analysis(ct_enrollments: pd.DataFrame,
                                   exemptions_df: pd.DataFrame,
                                   logger: Logger) -> Dict[str, pd.DataFrame]:
    """
    Create analysis sheets for RSS - Employment (REMP) program showing
    which clients are exempt vs non-exempt from work.
    
    Args:
        ct_enrollments: DataFrame of CT enrollments
        exemptions_df: DataFrame of exemption records
        logger: Logger instance
    
    Returns:
        Dictionary of DataFrames for REMP exemption analysis sheets
    """
    logger.section("CREATING REMP EXEMPTION ANALYSIS")
    
    # Check if exemptions data is available
    if exemptions_df is None or len(exemptions_df) == 0 or 'Client_ID' not in exemptions_df.columns:
        logger.info("  No exemptions data available - skipping REMP exemption analysis")
        return {}
    
    remp_sheets = {}
    
    # Find all REMP enrollments
    REMP_PROGRAM = 'RSS - Employment (REMP)'
    remp_enrollments = ct_enrollments[ct_enrollments['Program'] == REMP_PROGRAM].copy()
    
    if len(remp_enrollments) == 0:
        logger.info(f"  No REMP enrollments found - skipping exemption analysis")
        logger.info(f"  (Looking for program: '{REMP_PROGRAM}')")
        return {}
    
    logger.info(f"  Found {len(remp_enrollments):,} REMP enrollments to analyze")
    
    # Get unique clients in REMP
    remp_clients = remp_enrollments['Client_ID'].unique()
    logger.info(f"  Unique clients in REMP: {len(remp_clients):,}")
    
    # Determine exemption status for each client
    today = pd.Timestamp.now()
    exemption_statuses = []
    
    for client_id in remp_clients:
        status = determine_exemption_status(client_id, exemptions_df, as_of_date=today)
        exemption_statuses.append(status)
    
    exemption_df = pd.DataFrame(exemption_statuses)
    
    # Add client names from REMP enrollments
    client_names = remp_enrollments.groupby('Client_ID')['Name'].first()
    exemption_df = exemption_df.merge(
        client_names.reset_index().rename(columns={'Name': 'Client_Name'}),
        on='Client_ID',
        how='left'
    )
    
    # Reorder columns
    cols = ['Client_ID', 'Client_Name', 'Exemption_Status', 'Can_Work', 
            'Number_of_Exemptions', 'Active_Exemptions', 'Exemption_Reason',
            'Earliest_Exemption_Start', 'Latest_Exemption_End', 'Notes']
    exemption_df = exemption_df[cols]
    
    # Sort by status (exempt first), then by client name
    exemption_df = exemption_df.sort_values(['Exemption_Status', 'Client_Name'])
    
    remp_sheets['REMP Exemption Status'] = exemption_df
    logger.info(f"  ✓ REMP Exemption Status: {len(exemption_df):,} clients")
    
    # Create summary statistics
    summary_stats = pd.DataFrame([{
        'Metric': 'Total REMP Clients',
        'Count': len(exemption_df),
        'Percentage': '100%'
    }, {
        'Metric': 'Clients Who CAN Work (Not Exempt)',
        'Count': (exemption_df['Can_Work'] == True).sum(),
        'Percentage': f"{(exemption_df['Can_Work'] == True).sum() / len(exemption_df) * 100:.1f}%"
    }, {
        'Metric': 'Clients Who CANNOT Work (Exempt)',
        'Count': (exemption_df['Can_Work'] == False).sum(),
        'Percentage': f"{(exemption_df['Can_Work'] == False).sum() / len(exemption_df) * 100:.1f}%"
    }, {
        'Metric': 'Clients with No Exemptions on File',
        'Count': (exemption_df['Number_of_Exemptions'] == 0).sum(),
        'Percentage': f"{(exemption_df['Number_of_Exemptions'] == 0).sum() / len(exemption_df) * 100:.1f}%"
    }, {
        'Metric': 'Clients with Active Exemptions',
        'Count': (exemption_df['Active_Exemptions'] > 0).sum(),
        'Percentage': f"{(exemption_df['Active_Exemptions'] > 0).sum() / len(exemption_df) * 100:.1f}%"
    }, {
        'Metric': 'Clients with Expired Exemptions Only',
        'Count': ((exemption_df['Number_of_Exemptions'] > 0) & (exemption_df['Active_Exemptions'] == 0)).sum(),
        'Percentage': f"{((exemption_df['Number_of_Exemptions'] > 0) & (exemption_df['Active_Exemptions'] == 0)).sum() / len(exemption_df) * 100:.1f}%"
    }])
    
    remp_sheets['REMP Exemption Summary'] = summary_stats
    logger.info(f"  ✓ REMP Exemption Summary")
    
    # Breakdown by exemption reason (for exempt clients only)
    exempt_clients = exemption_df[exemption_df['Can_Work'] == False].copy()
    
    if len(exempt_clients) > 0:
        # Split multiple reasons and count
        all_reasons = []
        for reasons in exempt_clients['Exemption_Reason'].dropna():
            for reason in str(reasons).split(';'):
                all_reasons.append(reason.strip())
        
        if all_reasons:
            reason_counts = pd.Series(all_reasons).value_counts().reset_index()
            reason_counts.columns = ['Exemption_Reason', 'Number_of_Clients']
            reason_counts['Percentage_of_Exempt'] = (reason_counts['Number_of_Clients'] / len(exempt_clients) * 100).round(1).astype(str) + '%'
            
            remp_sheets['REMP Exemption Reasons'] = reason_counts
            logger.info(f"  ✓ REMP Exemption Reasons: {len(reason_counts)} unique reasons")
    
    # Detailed exemption records (all exemptions for REMP clients)
    remp_client_exemptions = exemptions_df[exemptions_df['Client_ID'].isin(remp_clients)].copy()
    
    if len(remp_client_exemptions) > 0:
        # Add client names
        remp_client_exemptions = remp_client_exemptions.merge(
            client_names.reset_index().rename(columns={'Name': 'Client_Name'}),
            on='Client_ID',
            how='left'
        )
        
        # Determine if each individual exemption is active
        today_ts = pd.Timestamp(today.date())  # Normalize to date only for comparison
        
        def is_exemption_active(row):
            exp_date = row.get('Exemption_Expiration_Date')
            if pd.isna(exp_date):
                return 'Active'
            try:
                exp_date_ts = pd.Timestamp(exp_date.date()) if hasattr(exp_date, 'date') else pd.Timestamp(exp_date)
                return 'Active' if exp_date_ts >= today_ts else 'Expired'
            except Exception:
                return 'Unknown'
        
        remp_client_exemptions['Is_Active'] = remp_client_exemptions.apply(is_exemption_active, axis=1)
        
        # Select and order columns - only include columns that actually exist
        available_cols = remp_client_exemptions.columns.tolist()
        
        desired_cols = ['Client_ID', 'Client_Name', 'Employment_Exemption_ID', 
                       'Exemption_Status', 'Is_Active', 'Exemption_Start_Date', 
                       'Exemption_Expiration_Date', 'Exemption_Reason', 
                       'Related_Program', 'Comments']
        
        # Only include columns that exist
        detail_cols = [col for col in desired_cols if col in available_cols]
        remp_client_exemptions = remp_client_exemptions[detail_cols]
        
        # Sort by client, then by start date if it exists, otherwise just by client
        if 'Exemption_Start_Date' in detail_cols:
            remp_client_exemptions = remp_client_exemptions.sort_values(
                ['Client_ID', 'Exemption_Start_Date'],
                na_position='first'
            )
        else:
            remp_client_exemptions = remp_client_exemptions.sort_values('Client_ID')
        
        remp_sheets['REMP Exemption Details'] = remp_client_exemptions
        logger.info(f"  ✓ REMP Exemption Details: {len(remp_client_exemptions):,} exemption records")
    
    logger.info(f"Created {len(remp_sheets)} REMP exemption analysis sheets")
    
    return remp_sheets


def create_work_eligible_caseload_analysis(ct_enrollments: pd.DataFrame,
                                           exemptions_df: pd.DataFrame,
                                           results: Dict,
                                           logger: Logger) -> Dict[str, pd.DataFrame]:
    """
    Create caseload analysis excluding REMP clients with active exemptions.
    This shows only work-eligible clients.
    
    Args:
        ct_enrollments: DataFrame of CT enrollments
        exemptions_df: DataFrame of exemption records
        results: Results dictionary with add/close records
        logger: Logger instance
    
    Returns:
        Dictionary of DataFrames for work-eligible analysis
    """
    logger.section("CREATING WORK-ELIGIBLE CASELOAD ANALYSIS")
    logger.info("(Excluding REMP clients with active exemptions)")
    
    work_eligible_sheets = {}
    
    # Check if exemptions data is available
    if exemptions_df is None or len(exemptions_df) == 0 or 'Client_ID' not in exemptions_df.columns:
        logger.info("  No exemptions data available - work-eligible analysis will match full caseload")
        return {}
    
    # Get the projected CT enrollments (after all updates)
    ct_projected = ct_enrollments.copy()
    
    # Apply closures
    if results['to_close']:
        to_close_df = pd.DataFrame(results['to_close'])
        for idx, close_row in to_close_df.iterrows():
            mask = ct_projected['EnrollID'] == close_row['EnrollID']
            ct_projected.loc[mask, 'Exit_Date'] = close_row['New_Exit_Date']
    
    # Apply additions
    if results['to_add']:
        to_add_df = pd.DataFrame(results['to_add'])
        
        # Rename CT_Program_Name to Program to match existing column
        if 'CT_Program_Name' in to_add_df.columns:
            to_add_df = to_add_df.rename(columns={'CT_Program_Name': 'Program'})
        
        # Create new EnrollIDs for added records
        to_add_df['EnrollID'] = 'NEW_' + to_add_df.index.astype(str)
        
        # Ensure to_add_df has all the same columns as ct_projected
        # Add missing columns with NaN values
        for col in ct_projected.columns:
            if col not in to_add_df.columns:
                to_add_df[col] = None
        
        # Select only columns that exist in ct_projected (in same order)
        to_add_df = to_add_df[ct_projected.columns]
        
        # Drop columns that are all-NA in to_add_df to avoid FutureWarning
        # But keep them in ct_projected
        to_add_df = to_add_df.dropna(axis=1, how='all')
        
        # Concatenate - pandas will align columns automatically
        ct_projected = pd.concat([ct_projected, to_add_df], ignore_index=True)
    
    # Filter to FY26
    ct_projected_fy26 = ct_projected[
        (ct_projected['Enroll_Date'] >= FY26_START) &
        (ct_projected['Enroll_Date'] <= FY26_END)
    ].copy()
    
    # Identify REMP clients with active exemptions
    REMP_PROGRAM = 'RSS - Employment (REMP)'
    
    # Check if required columns exist
    if 'Program' not in ct_projected_fy26.columns or 'Client_ID' not in ct_projected_fy26.columns:
        logger.warning("  Missing required columns (Program or Client_ID) - cannot create work-eligible analysis")
        return {}
    
    remp_enrollments = ct_projected_fy26[ct_projected_fy26['Program'] == REMP_PROGRAM].copy()
    
    if len(remp_enrollments) == 0:
        logger.info("  No REMP enrollments found - work-eligible analysis will match full caseload")
        return {}
    
    logger.info(f"  Found {len(remp_enrollments):,} REMP enrollments to evaluate")
    
    # Check each REMP enrollment individually to see if it had any non-exempt days in FY26
    # We need to check enrollment-by-enrollment, not client-by-client, because different
    # REMP enrollments for the same client might have different exemption coverage
    remp_enrollids_to_exclude = set()
    
    for _, remp_enroll in remp_enrollments.iterrows():
        client_id = remp_enroll['Client_ID']
        enroll_id = remp_enroll['EnrollID']
        enroll_date = remp_enroll['Enroll_Date']
        exit_date = remp_enroll['Exit_Date']
        
        # Skip if client_id is None or NaN
        if pd.isna(client_id):
            continue
        
        # Check if this specific REMP enrollment had any non-exempt days in FY26
        coverage = check_exemption_coverage_for_remp(
            client_id=client_id,
            remp_enroll_date=enroll_date,
            remp_exit_date=exit_date,
            exemptions_df=exemptions_df
        )
        
        # Exclude this REMP enrollment if client had NO non-exempt days
        # (i.e., was fully covered by exemptions for entire REMP period in FY26)
        if not coverage['Has_Non_Exempt_Day']:
            remp_enrollids_to_exclude.add(enroll_id)
    
    logger.info(f"  Found {len(remp_enrollids_to_exclude):,} REMP enrollments to exclude (fully covered by exemptions)")
    
    # Filter out ONLY those specific REMP enrollments that were fully exempt
    # Keep all other enrollments, including:
    # - REMP enrollments with at least one non-exempt day
    # - Non-REMP enrollments for all clients
    work_eligible_ct = ct_projected_fy26[
        ~((ct_projected_fy26['Program'] == REMP_PROGRAM) & 
          (ct_projected_fy26['EnrollID'].isin(remp_enrollids_to_exclude)))
    ].copy()
    
    excluded_count = len(ct_projected_fy26) - len(work_eligible_ct)
    logger.info(f"  Excluded {excluded_count:,} REMP enrollments for exempt clients")
    logger.info(f"  Kept all other enrollments (including non-REMP for those same clients)")
    
    # ========================================================================
    # 2. WORK-ELIGIBLE CT BY PROGRAM (Create this FIRST before adding extra columns)
    # ========================================================================
    # Make a clean copy for aggregation BEFORE adding any extra columns
    work_eligible_for_summary = work_eligible_ct[['Program', 'Client_ID', 'EnrollID', 'Exit_Date']].copy()
    
    if 'Program' in work_eligible_for_summary.columns and 'Client_ID' in work_eligible_for_summary.columns:
        # Basic aggregation
        program_summary = work_eligible_for_summary.groupby('Program', as_index=False).agg({
            'EnrollID': 'count',
            'Client_ID': 'nunique'
        }).rename(columns={
            'EnrollID': 'Total_Enrollments',
            'Client_ID': 'Unique_Clients'
        })
        
        # Calculate open and closed enrollments separately
        open_by_program = work_eligible_for_summary[work_eligible_for_summary['Exit_Date'].isna()].groupby('Program', as_index=False).size()
        open_by_program.columns = ['Program', 'Open_Enrollments']
        
        closed_by_program = work_eligible_for_summary[work_eligible_for_summary['Exit_Date'].notna()].groupby('Program', as_index=False).size()
        closed_by_program.columns = ['Program', 'Closed_Enrollments']
        
        # Merge the counts
        program_summary = program_summary.merge(open_by_program, on='Program', how='left')
        program_summary = program_summary.merge(closed_by_program, on='Program', how='left')
        
        # Fill NaN with 0
        program_summary['Open_Enrollments'] = program_summary['Open_Enrollments'].fillna(0).astype(int)
        program_summary['Closed_Enrollments'] = program_summary['Closed_Enrollments'].fillna(0).astype(int)
        
        # Sort by total enrollments descending
        program_summary = program_summary.sort_values('Total_Enrollments', ascending=False)
        
        work_eligible_sheets['Work-Eligible CT by Program'] = program_summary
        logger.info(f"  ✓ Work-Eligible CT by Program: {len(program_summary):,} programs")
    else:
        logger.warning("  Could not create Work-Eligible CT by Program (missing required columns)")
    
    # ========================================================================
    # 3. WORK-ELIGIBLE OVERALL STATISTICS
    # ========================================================================
    total_unique_clients = work_eligible_ct['Client_ID'].nunique()
    
    overall_stats = pd.DataFrame([{
        'Metric': 'Total Enrollments',
        'Count': len(work_eligible_ct)
    }, {
        'Metric': 'Unique Clients',
        'Count': total_unique_clients
    }, {
        'Metric': 'Open Enrollments',
        'Count': work_eligible_ct['Exit_Date'].isna().sum()
    }, {
        'Metric': 'Closed Enrollments',
        'Count': work_eligible_ct['Exit_Date'].notna().sum()
    }, {
        'Metric': 'Unique Programs',
        'Count': work_eligible_ct['Program'].nunique()
    }, {
        'Metric': 'Average Enrollments per Client',
        'Count': round(len(work_eligible_ct) / total_unique_clients, 2) if total_unique_clients > 0 else 0
    }, {
        'Metric': 'REMP Enrollments Excluded (Fully Exempt in FY26)',
        'Count': excluded_count
    }, {
        'Metric': 'REMP Enrollments Evaluated',
        'Count': len(remp_enrollments)
    }])
    
    work_eligible_sheets['Work-Eligible Overall'] = overall_stats
    logger.info(f"  ✓ Work-Eligible Overall Statistics")
    logger.info(f"  → Total work-eligible enrollments: {len(work_eligible_ct):,}")
    logger.info(f"  → Total work-eligible unique clients: {total_unique_clients:,}")
    
    # ========================================================================
    # 1. WORK-ELIGIBLE CT DETAIL (Create LAST to avoid column contamination)
    # ========================================================================
    work_eligible_detail = work_eligible_ct.copy()
    
    # Add days in FY26 only if Enroll_Date and Exit_Date exist
    if 'Enroll_Date' in work_eligible_detail.columns:
        work_eligible_detail['Days_in_FY26'] = work_eligible_detail.apply(
            lambda row: calculate_days_in_fy26(row.get('Enroll_Date'), row.get('Exit_Date')),
            axis=1
        )
    
    # Add record type
    if 'EnrollID' in work_eligible_detail.columns:
        work_eligible_detail['Record_Type'] = work_eligible_detail['EnrollID'].apply(
            lambda x: 'New' if str(x).startswith('NEW_') else 'Existing'
        )
        
        # Add action taken - handle both EnrollID (Individual) and CT_EnrollID (Family)
        to_close_ids = set()
        for r in results['to_close']:
            enroll_id = r.get('EnrollID') or r.get('CT_EnrollID')
            if enroll_id:
                to_close_ids.add(enroll_id)
        
        work_eligible_detail['Script_Action'] = work_eligible_detail['EnrollID'].apply(
            lambda x: 'Added by Script' if str(x).startswith('NEW_') else
                      'Closed by Script' if x in to_close_ids else
                      'No Change'
        )
    
    # Sort and select columns - only include those that exist
    potential_cols = ['Client_ID', 'Name', 'Client_Name', 'EnrollID', 'Program', 'Enroll_Date', 'Exit_Date',
                      'Days_in_FY26', 'Record_Type', 'Script_Action']
    detail_cols = [col for col in potential_cols if col in work_eligible_detail.columns]
    
    # If we have both Name and Client_Name, prefer Name
    if 'Name' in detail_cols and 'Client_Name' in detail_cols:
        detail_cols = [col for col in detail_cols if col != 'Client_Name']
    elif 'Client_Name' in detail_cols and 'Name' not in detail_cols:
        # Rename Client_Name to Name for consistency
        work_eligible_detail = work_eligible_detail.rename(columns={'Client_Name': 'Name'})
        detail_cols = [col if col != 'Client_Name' else 'Name' for col in detail_cols]
    
    work_eligible_detail = work_eligible_detail[detail_cols]
    
    # Sort if we have the required columns
    sort_cols = ['Program', 'Client_ID', 'Enroll_Date']
    sort_cols = [col for col in sort_cols if col in work_eligible_detail.columns]
    if sort_cols:
        work_eligible_detail = work_eligible_detail.sort_values(sort_cols)
    
    work_eligible_sheets['Work-Eligible CT Detail'] = work_eligible_detail
    logger.info(f"  ✓ Work-Eligible CT Detail: {len(work_eligible_detail):,} enrollments")
    
    logger.info(f"Created {len(work_eligible_sheets)} work-eligible analysis sheets")
    
    return work_eligible_sheets


def create_exit_reason_analysis(ct_enrollments: pd.DataFrame,
                                eto_combined: pd.DataFrame,
                                logger: Logger) -> Dict[str, pd.DataFrame]:
    """
    Analyze exit/end reasons for CT and ETO enrollments.
    Creates summary tables showing counts by program/project and reason type.
    
    CT columns: Exit Reason, Other Exit Reason
    ETO columns: Project End Reason, Project End Reason - Other
    
    Args:
        ct_enrollments: DataFrame of CT enrollments
        eto_combined: DataFrame of combined ETO data
        logger: Logger instance
    
    Returns:
        Dictionary of DataFrames for exit reason analysis
    """
    logger.section("CREATING EXIT/END REASON ANALYSIS")
    
    exit_reason_sheets = {}
    
    # ========================================================================
    # 1. CT EXIT REASONS SUMMARY
    # ========================================================================
    if 'Exit_Reason' in ct_enrollments.columns or 'Exit_Reason_Other' in ct_enrollments.columns:
        logger.info("  Creating CT exit reasons summary...")
        
        ct_summary_rows = []
        
        # Process Exit Reason column
        if 'Exit_Reason' in ct_enrollments.columns:
            ct_exit_reason = ct_enrollments[ct_enrollments['Exit_Reason'].notna()].copy()
            
            if len(ct_exit_reason) > 0:
                # Group by Program and Exit_Reason
                exit_reason_counts = ct_exit_reason.groupby(['Program', 'Exit_Reason']).size().reset_index(name='Count')
                
                for _, row in exit_reason_counts.iterrows():
                    ct_summary_rows.append({
                        'Program': row['Program'],
                        'Reason_Type': 'Exit Reason',
                        'Reason': row['Exit_Reason'],
                        'Count': row['Count']
                    })
        
        # Process Other Exit Reason column
        if 'Exit_Reason_Other' in ct_enrollments.columns:
            ct_other_exit = ct_enrollments[ct_enrollments['Exit_Reason_Other'].notna()].copy()
            
            if len(ct_other_exit) > 0:
                # Group by Program and Exit_Reason_Other
                other_exit_counts = ct_other_exit.groupby(['Program', 'Exit_Reason_Other']).size().reset_index(name='Count')
                
                for _, row in other_exit_counts.iterrows():
                    ct_summary_rows.append({
                        'Program': row['Program'],
                        'Reason_Type': 'Other Exit Reason',
                        'Reason': row['Exit_Reason_Other'],
                        'Count': row['Count']
                    })
        
        if ct_summary_rows:
            ct_exit_summary = pd.DataFrame(ct_summary_rows)
            # Sort by Program, then Reason_Type, then Count descending
            ct_exit_summary = ct_exit_summary.sort_values(['Program', 'Reason_Type', 'Count'], ascending=[True, True, False])
            
            exit_reason_sheets['CT Exit Reasons Summary'] = ct_exit_summary
            logger.info(f"  ✓ CT Exit Reasons Summary: {len(ct_exit_summary):,} program-reason combinations")
        else:
            logger.info("  No CT exit reasons found")
    else:
        logger.info("  'Exit_Reason' columns not found in CT data")
    
    # ========================================================================
    # 2. ETO END REASONS SUMMARY
    # ========================================================================
    if 'Project_End_Reason' in eto_combined.columns or 'Project_End_Reason___Other' in eto_combined.columns:
        logger.info("  Creating ETO end reasons summary...")
        
        eto_summary_rows = []
        
        # Process Project End Reason column
        if 'Project_End_Reason' in eto_combined.columns:
            eto_end_reason = eto_combined[eto_combined['Project_End_Reason'].notna()].copy()
            
            if len(eto_end_reason) > 0:
                # Group by Project_Name and Project_End_Reason
                end_reason_counts = eto_end_reason.groupby(['Project_Name', 'Project_End_Reason']).size().reset_index(name='Count')
                
                for _, row in end_reason_counts.iterrows():
                    eto_summary_rows.append({
                        'Project': row['Project_Name'],
                        'Reason_Type': 'Project End Reason',
                        'Reason': row['Project_End_Reason'],
                        'Count': row['Count']
                    })
        
        # Process Project End Reason - Other column
        if 'Project_End_Reason___Other' in eto_combined.columns:
            eto_other_end = eto_combined[eto_combined['Project_End_Reason___Other'].notna()].copy()
            
            if len(eto_other_end) > 0:
                # Group by Project_Name and Project_End_Reason___Other
                other_end_counts = eto_other_end.groupby(['Project_Name', 'Project_End_Reason___Other']).size().reset_index(name='Count')
                
                for _, row in other_end_counts.iterrows():
                    eto_summary_rows.append({
                        'Project': row['Project_Name'],
                        'Reason_Type': 'Project End Reason - Other',
                        'Reason': row['Project_End_Reason___Other'],
                        'Count': row['Count']
                    })
        
        if eto_summary_rows:
            eto_end_summary = pd.DataFrame(eto_summary_rows)
            # Sort by Project, then Reason_Type, then Count descending
            eto_end_summary = eto_end_summary.sort_values(['Project', 'Reason_Type', 'Count'], ascending=[True, True, False])
            
            exit_reason_sheets['ETO End Reasons Summary'] = eto_end_summary
            logger.info(f"  ✓ ETO End Reasons Summary: {len(eto_end_summary):,} project-reason combinations")
        else:
            logger.info("  No ETO end reasons found")
    else:
        logger.info("  'Project_End_Reason' columns not found in ETO data")
    
    logger.info(f"Created {len(exit_reason_sheets)} exit/end reason analysis sheets")
    
    return exit_reason_sheets


def create_60_month_compliance_analysis(ct_enrollments: pd.DataFrame,
                                       eto_combined: pd.DataFrame,
                                       key_df: pd.DataFrame,
                                       logger: Logger,
                                       ct_enrollments_all: pd.DataFrame = None) -> Tuple[Dict[str, pd.DataFrame], List[Dict]]:
    """
    Analyze 60-month ORR eligibility compliance for CT and ETO enrollments.

    Creates flagging sheets for:
    1. ETO enrollments exceeding 60-month limit (NJOR/RSIG funded)
    2. CT enrollments exceeding 60-month limit
    3. ETO enrollments approaching limit (within 45 days)
    4. CT enrollments approaching limit (within 45 days)

    Also returns closures to add for CT enrollments that need to be closed at 60-month mark.

    Args:
        ct_enrollments: DataFrame of CT enrollments (FY26-filtered, used for loop)
        eto_combined: DataFrame of combined ETO data
        key_df: Participant ID to Client ID mapping
        logger: Logger instance
        ct_enrollments_all: Unfiltered CT enrollments used for ORR date lookup.
                            Falls back to ct_enrollments if not provided.

    Returns:
        Tuple of (compliance_sheets dict, list of closure records to add)
    """
    logger.section("CREATING 60-MONTH ORR ELIGIBILITY COMPLIANCE ANALYSIS")
    
    compliance_sheets = {}
    closures_to_add = []
    today = pd.Timestamp.now()

    # Use unfiltered CT data for ORR date lookup so clients whose most recent
    # enrollment is pre-FY26 are not missed. Fall back to filtered if not provided.
    ct_orr_source = ct_enrollments_all if ct_enrollments_all is not None else ct_enrollments

    # Check if Date_of_ORR_Eligibility column exists
    if 'Date_of_ORR_Eligibility' not in ct_orr_source.columns:
        logger.warning("  'Date_of_ORR_Eligibility' column not found in CT data - skipping 60-month analysis")
        return {}, []

    # Parse Date_of_ORR_Eligibility if not already parsed
    if ct_orr_source['Date_of_ORR_Eligibility'].dtype == 'object':
        ct_orr_source = ct_orr_source.copy()
        ct_orr_source['Date_of_ORR_Eligibility'] = pd.to_datetime(
            ct_orr_source['Date_of_ORR_Eligibility'], errors='coerce'
        )
    
    # ========================================================================
    # 1. CT ENROLLMENTS EXCEEDING 60-MONTH LIMIT
    # ========================================================================
    logger.info("  Analyzing CT enrollments for 60-month compliance...")
    
    ct_violations = []
    ct_approaching = []
    
    for _, enroll in ct_enrollments.iterrows():
        client_id = enroll['Client_ID']
        orr_date = get_orr_eligibility_date(client_id, ct_orr_source)
        
        if pd.isna(orr_date):
            continue  # Skip if no ORR eligibility date
        
        compliance = check_60_month_compliance(
            enroll_date=enroll['Enroll_Date'],
            exit_date=enroll.get('Exit_Date'),
            orr_eligibility_date=orr_date,
            as_of_date=today
        )
        
        if not compliance['Is_Compliant']:
            ct_violations.append({
                'Client_ID': client_id,
                'Name': enroll.get('Name'),
                'EnrollID': enroll['EnrollID'],
                'Program': enroll['Program'],
                'Enroll_Date': enroll['Enroll_Date'],
                'Exit_Date': enroll.get('Exit_Date'),
                'Date_of_ORR_Eligibility': orr_date,
                '60_Month_Cutoff_Date': compliance['Cutoff_Date'],
                'Days_Over_Limit': compliance['Days_Over_Limit'],
                'Issue_Type': compliance['Issue_Type'],
                'Action_Required': 'DELETE' if compliance['Requires_Deletion'] else 'CLOSE AT CUTOFF DATE'
            })
            
            # Add to closures if it requires closure (not deletion)
            if compliance['Requires_Closure']:
                # Look up Participant_Site_Identifier from key file
                participant_id = None
                key_match = key_df[key_df['Client_ID'] == str(client_id)]
                if len(key_match) > 0:
                    participant_id = key_match.iloc[0].get('Participant_Site_Identifier')
                
                closures_to_add.append({
                    'EnrollID': enroll['EnrollID'],
                    'Client_ID': client_id,
                    'Client_Name': enroll.get('Name'),
                    'Participant_Site_Identifier': participant_id,
                    'Alien_Number': enroll.get('Alien_Number'),
                    'CT_Program_Name': enroll['Program'],
                    'Current_Enroll_Date': enroll['Enroll_Date'],
                    'Current_Exit_Date': enroll.get('Exit_Date'),
                    'New_Exit_Date': compliance['Cutoff_Date'],
                    'Exit_Reason': 'No longer eligible for ORR services',
                    'ETO_Project_End_Reason': None,
                    'Project_End_Reason___Other': None,
                    'Close_Out_Calculation': '60-month ORR eligibility limit reached',
                    'Source_ETO_Project_Name': 'N/A - 60 Month Limit Rule',
                    'Source_ETO_Response_IDs': 'N/A - 60 Month Limit Rule',
                    'Latest_ETO_End_Date': compliance['Cutoff_Date'],
                    'Calculation_Notes': f"60-month limit from ORR eligibility date {orr_date.date()}"
                })
        
        if compliance['Approaching_Limit']:
            ct_approaching.append({
                'Client_ID': client_id,
                'Name': enroll.get('Name'),
                'EnrollID': enroll['EnrollID'],
                'Program': enroll['Program'],
                'Enroll_Date': enroll['Enroll_Date'],
                'Exit_Date': enroll.get('Exit_Date'),
                'Date_of_ORR_Eligibility': orr_date,
                '60_Month_Cutoff_Date': compliance['Cutoff_Date'],
                'Days_Until_Limit': compliance['Days_Until_Limit'],
                'Status': 'Open' if pd.isna(enroll.get('Exit_Date')) else 'Closed'
            })
    
    if ct_violations:
        ct_violations_df = pd.DataFrame(ct_violations)
        compliance_sheets['CT - Exceeding 60 Month Limit'] = ct_violations_df
        logger.info(f"  ✓ CT Exceeding 60-Month Limit: {len(ct_violations_df):,} enrollments flagged")
        logger.info(f"  → {sum(1 for x in ct_violations if x['Action_Required'] == 'DELETE')} require deletion")
        logger.info(f"  → {len(closures_to_add)} added to closure list")
    else:
        logger.info("  ✓ No CT enrollments exceeding 60-month limit")
    
    if ct_approaching:
        ct_approaching_df = pd.DataFrame(ct_approaching)
        compliance_sheets['CT - Approaching 60 Month Limit'] = ct_approaching_df
        logger.info(f"  ✓ CT Approaching 60-Month Limit: {len(ct_approaching_df):,} enrollments")
    else:
        logger.info("  ✓ No CT enrollments approaching 60-month limit")
    
    # ========================================================================
    # 2. ETO ENROLLMENTS EXCEEDING 60-MONTH LIMIT (NJOR/RSIG only)
    # ========================================================================
    logger.info("  Analyzing ETO enrollments (NJOR/RSIG) for 60-month compliance...")
    
    # Filter to NJOR/RSIG funded enrollments
    if 'Is_NJOR_RSIG' in eto_combined.columns:
        eto_njor_rsig = eto_combined[eto_combined['Is_NJOR_RSIG'] == True].copy()
    else:
        eto_njor_rsig = eto_combined.copy()
    
    # Create participant to client lookup
    participant_to_client = {}
    if key_df is not None and len(key_df) > 0:
        for _, row in key_df.iterrows():
            if pd.notna(row.get('Participant_Site_Identifier')) and pd.notna(row.get('Client_ID')):
                participant_to_client[str(row['Participant_Site_Identifier'])] = str(row['Client_ID'])
    
    eto_violations = []
    eto_approaching = []
    
    for _, enroll in eto_njor_rsig.iterrows():
        participant_id = enroll['Participant_Site_Identifier']
        
        # Get client_id from key lookup
        client_id = participant_to_client.get(str(participant_id))
        
        if not client_id:
            continue  # Skip if no client mapping
        
        # Get ORR eligibility date for this client
        orr_date = get_orr_eligibility_date(client_id, ct_enrollments)
        
        if pd.isna(orr_date):
            continue  # Skip if no ORR eligibility date
        
        compliance = check_60_month_compliance(
            enroll_date=enroll['Project_Start_Date'],
            exit_date=enroll.get('Project_End_Date'),
            orr_eligibility_date=orr_date,
            as_of_date=today
        )
        
        if not compliance['Is_Compliant']:
            eto_violations.append({
                'Participant_Site_Identifier': participant_id,
                'Client_ID': client_id,
                'Name': enroll.get('First Name', '') + ' ' + enroll.get('Last Name', ''),
                'Project_Name': enroll['Project_Name'],
                'Project_Start_Date': enroll['Project_Start_Date'],
                'Project_End_Date': enroll.get('Project_End_Date'),
                'Response_ID': enroll.get('Response_ID'),
                'Funding_Source': enroll.get('Funding_Source'),
                'Date_of_ORR_Eligibility': orr_date,
                '60_Month_Cutoff_Date': compliance['Cutoff_Date'],
                'Days_Over_Limit': compliance['Days_Over_Limit'],
                'Issue_Type': compliance['Issue_Type'],
                'Action_Required': 'FLAG FOR MANUAL DELETION' if compliance['Requires_Deletion'] else 'FLAG FOR MANUAL CLOSURE'
            })
        
        if compliance['Approaching_Limit']:
            eto_approaching.append({
                'Participant_Site_Identifier': participant_id,
                'Client_ID': client_id,
                'Name': enroll.get('First Name', '') + ' ' + enroll.get('Last Name', ''),
                'Project_Name': enroll['Project_Name'],
                'Project_Start_Date': enroll['Project_Start_Date'],
                'Project_End_Date': enroll.get('Project_End_Date'),
                'Response_ID': enroll.get('Response_ID'),
                'Funding_Source': enroll.get('Funding_Source'),
                'Date_of_ORR_Eligibility': orr_date,
                '60_Month_Cutoff_Date': compliance['Cutoff_Date'],
                'Days_Until_Limit': compliance['Days_Until_Limit'],
                'Status': 'Open' if pd.isna(enroll.get('Project_End_Date')) else 'Closed'
            })
    
    if eto_violations:
        eto_violations_df = pd.DataFrame(eto_violations)
        compliance_sheets['ETO - Exceeding 60 Month Limit'] = eto_violations_df
        logger.info(f"  ✓ ETO Exceeding 60-Month Limit: {len(eto_violations_df):,} enrollments flagged")
    else:
        logger.info("  ✓ No ETO enrollments exceeding 60-month limit")
    
    if eto_approaching:
        eto_approaching_df = pd.DataFrame(eto_approaching)
        compliance_sheets['ETO - Approaching 60 Month Limit'] = eto_approaching_df
        logger.info(f"  ✓ ETO Approaching 60-Month Limit: {len(eto_approaching_df):,} enrollments")
    else:
        logger.info("  ✓ No ETO enrollments approaching 60-month limit")
    
    logger.info(f"Created {len(compliance_sheets)} compliance analysis sheets")
    logger.info(f"Identified {len(closures_to_add)} CT enrollments requiring closure at 60-month limit")
    
    return compliance_sheets, closures_to_add


def calculate_days_in_fy26(start_date: pd.Timestamp, end_date: pd.Timestamp) -> int:
    """
    Calculate number of days an enrollment overlaps with FY26.
    
    Args:
        start_date: Enrollment start date
        end_date: Enrollment end date (can be NaT for ongoing)
    
    Returns:
        Number of days in FY26
    """
    if pd.isna(start_date):
        return 0
    
    # Determine effective start within FY26
    effective_start = max(start_date, FY26_START)
    
    # Determine effective end within FY26
    if pd.isna(end_date):
        effective_end = FY26_END  # Assume ongoing through end of FY26
    else:
        effective_end = min(end_date, FY26_END)
    
    # Calculate days
    if effective_end >= effective_start:
        return (effective_end - effective_start).days + 1
    else:
        return 0


def determine_exemption_status(client_id: str, exemptions_df: pd.DataFrame, as_of_date: pd.Timestamp = None) -> Dict:
    """
    Determine if a client is exempt from work based on exemption records.
    
    Rules:
    - No Client ID in exemptions file = NOT EXEMPT (can work)
    - Any exemption with null Exemption Expiration Date = EXEMPT (still active)
    - No Exemption Start Date + Has Expiration Date = Exempt from beginning of time until Expiration
    - To be NOT EXEMPT, all exemptions must have Expiration Dates in the past
    
    Args:
        client_id: Client ID to check
        exemptions_df: DataFrame of exemption records
        as_of_date: Date to check exemption status (defaults to today)
    
    Returns:
        Dictionary with exemption status details
    """
    if as_of_date is None:
        as_of_date = pd.Timestamp.now()
    
    # Find all exemptions for this client
    client_exemptions = exemptions_df[exemptions_df['Client_ID'] == client_id]
    
    if len(client_exemptions) == 0:
        # No exemptions = can work
        return {
            'Client_ID': client_id,
            'Exemption_Status': 'NOT EXEMPT',
            'Can_Work': True,
            'Number_of_Exemptions': 0,
            'Active_Exemptions': 0,
            'Exemption_Reason': None,
            'Earliest_Exemption_Start': None,
            'Latest_Exemption_End': None,
            'Notes': 'No exemptions on file'
        }
    
    active_exemptions = []
    all_exemption_reasons = []
    earliest_start = None
    latest_end = None
    
    for idx, exemption in client_exemptions.iterrows():
        start_date = exemption.get('Exemption_Start_Date')
        end_date = exemption.get('Exemption_Expiration_Date')
        reason = exemption.get('Exemption_Reason', 'Not specified')
        
        # Track all reasons
        if pd.notna(reason) and reason not in all_exemption_reasons:
            all_exemption_reasons.append(str(reason))
        
        # Track date ranges
        if pd.notna(start_date):
            if earliest_start is None or start_date < earliest_start:
                earliest_start = start_date
        
        if pd.notna(end_date):
            if latest_end is None or end_date > latest_end:
                latest_end = end_date
        
        # Determine if this exemption is active as of the check date
        is_active = False
        
        if pd.isna(end_date):
            # No expiration date = still active
            is_active = True
        elif pd.isna(start_date):
            # No start date (infinite start) but has end date
            # Exempt from beginning of time until end date
            if as_of_date <= end_date:
                is_active = True
        else:
            # Both dates present - check if as_of_date is within range
            if start_date <= as_of_date <= end_date:
                is_active = True
        
        if is_active:
            active_exemptions.append({
                'Exemption_ID': exemption.get('Employment_Exemption_ID'),
                'Start': start_date if pd.notna(start_date) else 'Infinite',
                'End': end_date if pd.notna(end_date) else 'Active',
                'Reason': reason
            })
    
    # Determine overall status
    if len(active_exemptions) > 0:
        # Has at least one active exemption = EXEMPT
        status = 'EXEMPT'
        can_work = False
        notes = f"{len(active_exemptions)} active exemption(s) as of {as_of_date.date()}"
    else:
        # All exemptions have expired = NOT EXEMPT
        status = 'NOT EXEMPT'
        can_work = True
        notes = f"All {len(client_exemptions)} exemption(s) have expired"
    
    return {
        'Client_ID': client_id,
        'Exemption_Status': status,
        'Can_Work': can_work,
        'Number_of_Exemptions': len(client_exemptions),
        'Active_Exemptions': len(active_exemptions),
        'Exemption_Reason': '; '.join(all_exemption_reasons) if all_exemption_reasons else None,
        'Earliest_Exemption_Start': earliest_start if pd.notna(earliest_start) else None,
        'Latest_Exemption_End': latest_end if pd.notna(latest_end) else None,
        'Notes': notes
    }


def get_orr_eligibility_date(client_id: str, ct_enrollments: pd.DataFrame) -> Optional[pd.Timestamp]:
    """
    Get the Date of ORR Eligibility for a client.
    Uses the enrollment with the highest EnrollID.
    
    Args:
        client_id: Client ID
        ct_enrollments: DataFrame of CT enrollments
    
    Returns:
        Date of ORR Eligibility as pd.Timestamp, or None if not found
    """
    client_enrollments = ct_enrollments[ct_enrollments['Client_ID'] == client_id]
    
    if len(client_enrollments) == 0:
        return None
    
    # Check if column exists
    if 'Date_of_ORR_Eligibility' not in client_enrollments.columns:
        return None
    
    # Get enrollment with highest EnrollID (sort numerically if possible)
    try:
        # Try numeric sorting
        client_enrollments_sorted = client_enrollments.copy()
        client_enrollments_sorted['EnrollID_Numeric'] = pd.to_numeric(
            client_enrollments_sorted['EnrollID'], errors='coerce'
        )
        client_enrollments_sorted = client_enrollments_sorted.sort_values(
            'EnrollID_Numeric', ascending=False, na_position='last'
        )
        highest_enrollment = client_enrollments_sorted.iloc[0]
    except Exception:
        # Fallback to string sorting
        client_enrollments_sorted = client_enrollments.sort_values('EnrollID', ascending=False)
        highest_enrollment = client_enrollments_sorted.iloc[0]
    
    orr_date = highest_enrollment.get('Date_of_ORR_Eligibility')
    
    if pd.notna(orr_date):
        return pd.Timestamp(orr_date)
    else:
        return None


def calculate_60_month_limit(orr_eligibility_date: pd.Timestamp) -> pd.Timestamp:
    """
    Calculate the 60-month limit date from Date of ORR Eligibility.
    
    Args:
        orr_eligibility_date: Date of ORR Eligibility
    
    Returns:
        60-month cutoff date
    """
    return orr_eligibility_date + relativedelta(months=60)


def check_60_month_compliance(enroll_date: pd.Timestamp,
                              exit_date: pd.Timestamp,
                              orr_eligibility_date: pd.Timestamp,
                              as_of_date: pd.Timestamp = None) -> Dict:
    """
    Check if an enrollment complies with the 60-month ORR eligibility limit.
    
    Args:
        enroll_date: Enrollment start date
        exit_date: Enrollment exit date (can be NaT for open enrollments)
        orr_eligibility_date: Date of ORR Eligibility
        as_of_date: Date to check against (defaults to today)
    
    Returns:
        Dictionary with compliance information
    """
    if as_of_date is None:
        as_of_date = pd.Timestamp.now()
    
    if pd.isna(orr_eligibility_date):
        return {
            'Is_Compliant': None,
            'Issue_Type': 'Missing ORR Eligibility Date',
            'Cutoff_Date': None,
            'Days_Over_Limit': None,
            'Days_Until_Limit': None,
            'Requires_Closure': False,
            'Requires_Deletion': False,
            'Approaching_Limit': False
        }
    
    cutoff_date = calculate_60_month_limit(orr_eligibility_date)
    
    # Determine effective end date (exit date or today if open)
    if pd.notna(exit_date):
        effective_end = exit_date
    else:
        effective_end = as_of_date
    
    # Check various violation scenarios
    issues = []
    requires_closure = False
    requires_deletion = False
    
    # Scenario 1: Enrollment starts after 60-month mark
    if enroll_date >= cutoff_date:
        issues.append('Enrollment starts after 60-month limit')
        requires_deletion = True
    
    # Scenario 2: Exit date is after 60-month mark (or open and past limit)
    if effective_end >= cutoff_date:
        if pd.isna(exit_date):
            issues.append('Enrollment still open past 60-month limit')
            requires_closure = True
        else:
            # Check if exit date already matches cutoff date (compare dates only)
            if exit_date.date() == cutoff_date.date():
                # Already closed at correct date - no action needed
                pass
            elif exit_date > cutoff_date:
                issues.append('Exit date is after 60-month limit')
                if enroll_date < cutoff_date:
                    requires_closure = True  # Started before limit, should be closed at limit
                else:
                    requires_deletion = True  # Started after limit, shouldn't exist
    
    # Calculate days over limit or until limit
    days_over = None
    days_until = None

    if effective_end >= cutoff_date:
        days_over = (effective_end - cutoff_date).days
    else:
        days_until = (cutoff_date - as_of_date).days

    # Check if approaching limit (within 180 days) — only flag open enrollments,
    # since closed enrollments don't need action regardless of their cutoff date
    approaching_limit = False
    is_open = pd.isna(exit_date)
    if is_open and days_until is not None and 0 < days_until <= 180:
        approaching_limit = True
    
    is_compliant = len(issues) == 0
    
    return {
        'Is_Compliant': is_compliant,
        'Issue_Type': '; '.join(issues) if issues else None,
        'Cutoff_Date': cutoff_date,
        'Days_Over_Limit': days_over,
        'Days_Until_Limit': days_until,
        'Requires_Closure': requires_closure,
        'Requires_Deletion': requires_deletion,
        'Approaching_Limit': approaching_limit
    }


def determine_ct_exit_reason(eto_projects: List[str],
                             eto_end_dates: List[pd.Timestamp],
                             eto_end_reasons: List[str],
                             eto_end_reasons_other: List[str],
                             ct_program_name: str,
                             exit_reason_mapping_df: pd.DataFrame,
                             is_special_rule: bool = False) -> Dict:
    """
    Determine the CT Exit Reason based on ETO project enrollment data.
    
    Logic:
    1. Find ETO project with latest end date
    2. Look up in exit reason mapping table (4-column exact match)
    3. If no match found: Use ETO Project End Reason as fallback
    
    Args:
        eto_projects: List of ETO project names
        eto_end_dates: List of ETO project end dates
        eto_end_reasons: List of ETO Project End Reasons
        eto_end_reasons_other: List of ETO Project End Reason - Other values
        ct_program_name: CT Program name being closed
        exit_reason_mapping_df: DataFrame with exit reason mappings
        is_special_rule: True if this is a special rule closure (legacy parameter, not used)
    
    Returns:
        Dictionary with Exit_Reason, Close_Out_Calculation, and Project_End_Reason___Other
    """
    # Handle cases with no ETO data
    if not eto_projects or not eto_end_dates:
        return {
            'Exit_Reason': 'COULD NOT CALCULATE CLOSE OUT',
            'Close_Out_Calculation': 'No ETO enrollment data available',
            'ETO_Project_End_Reason': None,
            'Project_End_Reason___Other': None
        }
    
    # Find the ETO enrollment with the latest end date
    # Filter out NaT values
    valid_indices = [i for i, date in enumerate(eto_end_dates) if pd.notna(date)]
    
    if not valid_indices:
        # No valid end dates
        return {
            'Exit_Reason': 'COULD NOT CALCULATE CLOSE OUT',
            'Close_Out_Calculation': 'ETO enrollment(s) have no end date',
            'ETO_Project_End_Reason': None,
            'Project_End_Reason___Other': None
        }
    
    # Find latest end date
    latest_date = max([eto_end_dates[i] for i in valid_indices])
    
    # Find all enrollments with this latest date
    latest_indices = [i for i in valid_indices if eto_end_dates[i] == latest_date]
    
    # If multiple enrollments with same end date, sort alphabetically by project name
    if len(latest_indices) > 1:
        projects_with_dates = [(eto_projects[i], i) for i in latest_indices]
        projects_with_dates.sort(key=lambda x: x[0])  # Sort alphabetically
        selected_index = projects_with_dates[0][1]  # Take first alphabetically
    else:
        selected_index = latest_indices[0]
    
    # Get the selected ETO enrollment data
    selected_project = eto_projects[selected_index]
    selected_end_reason = eto_end_reasons[selected_index] if selected_index < len(eto_end_reasons) else None
    selected_end_reason_other = eto_end_reasons_other[selected_index] if selected_index < len(eto_end_reasons_other) else None
    
    # Normalize None to empty string for matching
    selected_end_reason = selected_end_reason if pd.notna(selected_end_reason) else ''
    selected_end_reason_other = selected_end_reason_other if pd.notna(selected_end_reason_other) else ''
    
    # Try to find match in exit reason mapping table
    if len(exit_reason_mapping_df) > 0:
        # Look for exact 4-column match
        match = exit_reason_mapping_df[
            (exit_reason_mapping_df['ETO_Project_Name'] == selected_project) &
            (exit_reason_mapping_df['ETO_Project_End_Reason'].fillna('') == selected_end_reason) &
            (exit_reason_mapping_df['Project_End_Reason___Other'].fillna('') == selected_end_reason_other) &
            (exit_reason_mapping_df['CT_Program_Name'] == ct_program_name)
        ]
        
        if len(match) > 0:
            # Found a match!
            ct_exit_reason = match.iloc[0]['CT_Exit_Reason']
            return {
                'Exit_Reason': ct_exit_reason,
                'Close_Out_Calculation': f'Mapped from ETO: {selected_project} | {selected_end_reason}',
                'ETO_Project_End_Reason': selected_end_reason if selected_end_reason else None,
                'Project_End_Reason___Other': selected_end_reason_other if selected_end_reason_other else None
            }
    
    # No match found - flag with COULD NOT CALCULATE CLOSE OUT
    return {
        'Exit_Reason': 'COULD NOT CALCULATE CLOSE OUT',
        'Close_Out_Calculation': f'No mapping found for ETO reason: {selected_end_reason or "(blank)"} from {selected_project}',
        'ETO_Project_End_Reason': selected_end_reason if selected_end_reason else None,
        'Project_End_Reason___Other': selected_end_reason_other if selected_end_reason_other else None
    }


def check_exemption_coverage_for_remp(client_id: str,
                                      remp_enroll_date: pd.Timestamp,
                                      remp_exit_date: pd.Timestamp,
                                      exemptions_df: pd.DataFrame) -> Dict:
    """
    Check if a client had at least one non-exempt day during their REMP enrollment in FY26.
    
    Logic: INCLUDE REMP enrollment if client had ANY day without exemption coverage
           during the REMP enrollment period within FY26 (from 10/1/2025 to today or exit date).
    
    Args:
        client_id: Client ID to check
        remp_enroll_date: REMP enrollment start date
        remp_exit_date: REMP enrollment end date (can be NaT for open enrollments)
        exemptions_df: DataFrame of exemption records
    
    Returns:
        Dictionary with:
            - Has_Non_Exempt_Day: True if client had at least one day without exemption
            - Evaluation_Start: Start of evaluation period
            - Evaluation_End: End of evaluation period
            - Total_Days_Evaluated: Number of days in evaluation period
            - Days_Covered_By_Exemption: Number of days covered by exemptions
            - Days_Not_Covered: Number of days without exemption coverage
    """
    # Define FY26 boundaries
    FY26_START = pd.Timestamp('2025-10-01')
    FY26_END = pd.Timestamp('2026-09-30')
    TODAY = pd.Timestamp.now().normalize()  # Normalize to date only
    
    # Determine evaluation period
    # Start: Later of (REMP start OR FY26 start)
    eval_start = max(remp_enroll_date, FY26_START)
    
    # End: Earlier of (REMP exit OR today OR FY26 end)
    if pd.notna(remp_exit_date):
        eval_end = min(remp_exit_date, TODAY, FY26_END)
    else:
        eval_end = min(TODAY, FY26_END)
    
    # If evaluation period is invalid, return
    if eval_start > eval_end:
        return {
            'Has_Non_Exempt_Day': True,  # If no valid period, include by default
            'Evaluation_Start': eval_start,
            'Evaluation_End': eval_end,
            'Total_Days_Evaluated': 0,
            'Days_Covered_By_Exemption': 0,
            'Days_Not_Covered': 0,
            'Notes': 'Invalid evaluation period'
        }
    
    # Calculate total days in evaluation period
    total_days = (eval_end - eval_start).days + 1  # +1 to include both start and end
    
    # Get all exemptions for this client
    client_exemptions = exemptions_df[exemptions_df['Client_ID'] == client_id]
    
    if len(client_exemptions) == 0:
        # No exemptions = all days are non-exempt
        return {
            'Has_Non_Exempt_Day': True,
            'Evaluation_Start': eval_start,
            'Evaluation_End': eval_end,
            'Total_Days_Evaluated': total_days,
            'Days_Covered_By_Exemption': 0,
            'Days_Not_Covered': total_days,
            'Notes': 'No exemptions found'
        }
    
    # Create a set to track which days are covered by exemptions
    covered_days = set()
    
    for _, exemption in client_exemptions.iterrows():
        start_date = exemption.get('Exemption_Start_Date')
        exp_date = exemption.get('Exemption_Expiration_Date')
        
        # Determine exemption coverage period
        # If no start date, assume it starts from beginning of evaluation period
        exemption_start = pd.Timestamp(start_date) if pd.notna(start_date) else eval_start
        
        # If no expiration date, assume it goes to end of evaluation period
        if pd.isna(exp_date):
            exemption_end = eval_end
        else:
            exemption_end = pd.Timestamp(exp_date)
        
        # Find overlap between exemption period and evaluation period
        overlap_start = max(exemption_start, eval_start)
        overlap_end = min(exemption_end, eval_end)
        
        # If there's an overlap, mark those days as covered
        if overlap_start <= overlap_end:
            current_day = overlap_start
            while current_day <= overlap_end:
                covered_days.add(current_day.date())
                current_day += pd.Timedelta(days=1)
    
    days_covered = len(covered_days)
    days_not_covered = total_days - days_covered
    
    return {
        'Has_Non_Exempt_Day': days_not_covered > 0,
        'Evaluation_Start': eval_start,
        'Evaluation_End': eval_end,
        'Total_Days_Evaluated': total_days,
        'Days_Covered_By_Exemption': days_covered,
        'Days_Not_Covered': days_not_covered,
        'Notes': f"{days_not_covered} of {total_days} days without exemption coverage"
    }


def create_phase1_diagnostic_sheets(family_structure: Dict, ct_all_participants_df: pd.DataFrame, logger: Logger) -> Dict[str, pd.DataFrame]:
    """
    Create diagnostic sheets for Phase 1 family structure validation.
    
    Returns:
        Dictionary of DataFrames for Phase 1 diagnostics
    """
    logger.section("CREATING PHASE 1 FAMILY DIAGNOSTICS")
    
    phase1_sheets = {}
    
    # 1. Family Structure Summary
    total_families = len(family_structure['families'])
    individual_count = sum(1 for f in family_structure['families'].keys() if str(f).startswith('INDIVIDUAL_'))
    true_families = total_families - individual_count
    
    summary_data = {
        'Metric': [
            'Total unique FamilyAcct values',
            'Individual clients (no family)',
            'True families (2+ members)',
            'Total clients in system',
            'Families with Principal Applicant identified',
            'Families missing Principal Applicant',
            'Families with multiple Principal Applicants',
            'Total family validation errors'
        ],
        'Count': [
            total_families,
            individual_count,
            true_families,
            len(ct_all_participants_df),
            len([f for f in family_structure['family_details'].values() if f['pa_client_id'] is not None]),
            len([e for e in family_structure['errors'] if e['Error_Type'] == 'Family - No Principal Applicant']),
            len([e for e in family_structure['errors'] if e['Error_Type'] == 'Family - Multiple Principal Applicants']),
            len(family_structure['errors'])
        ]
    }
    phase1_sheets['P1 - Summary'] = pd.DataFrame(summary_data)
    logger.info(f"  ✓ Family structure summary")
    
    # 2. Sample Families (show first 20 true families)
    sample_families = []
    count = 0
    for family_acct, details in family_structure['family_details'].items():
        if count >= 20:
            break
        
        pa_info = details.get('pa_info')
        sample_families.append({
            'FamilyAcct': family_acct,
            'Member_Count': details['member_count'],
            'PA_Client_ID': details['pa_client_id'],
            'PA_Name': pa_info['Name'] if pa_info else 'NOT FOUND',
            'All_Member_IDs': ', '.join([str(m) for m in details['members'][:5]]) + ('...' if len(details['members']) > 5 else '')
        })
        count += 1
    
    if sample_families:
        phase1_sheets['P1 - Sample Families'] = pd.DataFrame(sample_families)
        logger.info(f"  ✓ Sample families (first 20)")
    
    # 3. Family Size Distribution
    family_sizes = {}
    for details in family_structure['family_details'].values():
        size = details['member_count']
        family_sizes[size] = family_sizes.get(size, 0) + 1
    
    size_dist_data = {
        'Family_Size': sorted(family_sizes.keys()),
        'Number_of_Families': [family_sizes[size] for size in sorted(family_sizes.keys())]
    }
    phase1_sheets['P1 - Family Size Distribution'] = pd.DataFrame(size_dist_data)
    logger.info(f"  ✓ Family size distribution")
    
    # 4. Family Validation Errors (if any)
    if family_structure['errors']:
        errors_df = pd.DataFrame(family_structure['errors'])
        # Sort by error type, then FamilyAcct
        if 'Error_Type' in errors_df.columns:
            errors_df = errors_df.sort_values(['Error_Type', 'FamilyAcct'])
        phase1_sheets['P1 - Family Errors'] = errors_df
        logger.info(f"  ✓ Family validation errors: {len(errors_df):,}")
    else:
        phase1_sheets['P1 - Family Errors'] = pd.DataFrame({
            'Message': ['✅ No family validation errors found!']
        })
        logger.info("  ✓ No family validation errors")
    
    # 5. Individuals (show sample of clients with no family)
    individual_clients = []
    count = 0
    for family_acct, client_ids in family_structure['families'].items():
        if not str(family_acct).startswith('INDIVIDUAL_'):
            continue
        if count >= 20:
            break
        
        # Get client details
        client_id = client_ids[0]  # Should only be one
        client_row = ct_all_participants_df[ct_all_participants_df['Client_ID'] == client_id]
        
        if not client_row.empty:
            row = client_row.iloc[0]
            individual_clients.append({
                'Client_ID': client_id,
                'Name': get_client_name(row),
                'FamilyAcct_in_CT': row.get('FamilyAcct', 'NULL'),
                'Treated_As': family_acct
            })
        count += 1
    
    if individual_clients:
        phase1_sheets['P1 - Sample Individuals'] = pd.DataFrame(individual_clients)
        logger.info(f"  ✓ Sample individual clients (first 20)")
    
    logger.info(f"Created {len(phase1_sheets)} Phase 1 diagnostic sheets")
    
    return phase1_sheets


def create_family_enrollment_analysis(results: Dict,
                                     family_structure: Dict,
                                     ct_enrollments: pd.DataFrame,
                                     equivalencies_df: pd.DataFrame,
                                     logger: Logger) -> Dict:
    """
    Create Option B-Lite family enrollment analysis sheets.
    
    Only includes families where at least one member has a CT enrollment.
    
    Returns dict with 3 sheets:
    - FAMILY - Summary Statistics
    - FAMILY - Individual vs Family Comparison
    - FAMILY - Member Details
    """
    logger.section("CREATING FAMILY ENROLLMENT ANALYSIS")
    logger.info("(Option B-Lite: Families with CT enrollments only)")
    
    sheets = {}
    
    # Get list of CT programs we're processing
    ct_programs = set()
    if 'CT Prog enrollment name' in equivalencies_df.columns:
        ct_programs.update(equivalencies_df['CT Prog enrollment name'].dropna().unique())
    if 'Secondary CT Enrollment' in equivalencies_df.columns:
        ct_programs.update(equivalencies_df['Secondary CT Enrollment'].dropna().unique())
    if 'Third CT Enrollment' in equivalencies_df.columns:
        ct_programs.update(equivalencies_df['Third CT Enrollment'].dropna().unique())
    
    # Filter to families with at least one CT enrollment in our programs
    families_with_ct = set()
    for _, row in ct_enrollments.iterrows():
        if row['Program'] in ct_programs:
            client_id = row['Client_ID']
            family_acct = family_structure['client_to_family'].get(client_id)
            if family_acct and not is_individual_enrollment(family_acct):
                families_with_ct.add(family_acct)
    
    logger.info(f"  Found {len(families_with_ct):,} families with CT enrollments")
    
    # Sheet 1: Family Summary Statistics
    try:
        family_summary = create_family_summary_statistics(
            results, family_structure, families_with_ct, logger
        )
        sheets['FAMILY - Summary Statistics'] = family_summary
        logger.info("  ✓ Family Summary Statistics")
    except Exception as e:
        logger.error(f"  ✗ Error creating Family Summary Statistics: {e}")
        sheets['FAMILY - Summary Statistics'] = pd.DataFrame({
            'Error': [f'Failed to create sheet: {e}']
        })
    
    # Sheet 2: Individual vs Family Comparison
    try:
        comparison = create_individual_family_comparison(results, logger)
        sheets['FAMILY - Indiv vs Family'] = comparison
        logger.info("  ✓ Individual vs Family Comparison")
    except Exception as e:
        logger.error(f"  ✗ Error creating Individual vs Family Comparison: {e}")
        sheets['FAMILY - Indiv vs Family'] = pd.DataFrame({
            'Error': [f'Failed to create sheet: {e}']
        })
    
    # Sheet 3: Family Member Details
    try:
        member_details = create_family_member_details(
            results, family_structure, families_with_ct, ct_enrollments, ct_programs, logger
        )
        sheets['FAMILY - Member Details'] = member_details
        logger.info("  ✓ Family Member Details")
    except Exception as e:
        logger.error(f"  ✗ Error creating Family Member Details: {e}")
        sheets['FAMILY - Member Details'] = pd.DataFrame({
            'Error': [f'Failed to create sheet: {e}']
        })
    
    logger.info(f"Created {len(sheets)} family analysis sheets")
    
    return sheets


def create_family_summary_statistics(results: Dict,
                                    family_structure: Dict,
                                    families_with_ct: set,
                                    logger: Logger) -> pd.DataFrame:
    """
    Create summary statistics for families with CT enrollments.
    """
    # Extract family adds, closes, and errors from results
    family_adds = [r for r in results['to_add'] if r.get('FamilyAcct')]
    family_closes = [r for r in results['to_close'] if r.get('FamilyAcct')]
    family_errors = [r for r in results['errors'] if r.get('FamilyAcct')]
    family_mixed = results.get('mixed_closeout', [])
    
    # Count unique families in each category
    families_with_adds = set(r['FamilyAcct'] for r in family_adds)
    families_with_closes = set(r['FamilyAcct'] for r in family_closes)
    families_with_errors = set(r['FamilyAcct'] for r in family_errors)
    families_with_mixed = set(r['FamilyAcct'] for r in family_mixed)
    
    # Calculate stats
    stats_data = []
    
    # Overall counts
    stats_data.append({
        'Metric': 'Total Families with CT Enrollments',
        'Count': len(families_with_ct),
        'Percentage': '100%',
        'Description': 'Families where at least one member has a CT enrollment'
    })
    
    stats_data.append({
        'Metric': 'Families with Enrollments to Add',
        'Count': len(families_with_adds),
        'Percentage': f'{len(families_with_adds)/len(families_with_ct)*100:.1f}%' if families_with_ct else '0%',
        'Description': 'Families where PA enrollment will be created'
    })
    
    stats_data.append({
        'Metric': 'Families with Enrollments to Close',
        'Count': len(families_with_closes),
        'Percentage': f'{len(families_with_closes)/len(families_with_ct)*100:.1f}%' if families_with_ct else '0%',
        'Description': 'Families where PA enrollment will be closed'
    })
    
    stats_data.append({
        'Metric': 'Families with Errors',
        'Count': len(families_with_errors),
        'Percentage': f'{len(families_with_errors)/len(families_with_ct)*100:.1f}%' if families_with_ct else '0%',
        'Description': 'Families with processing errors'
    })
    
    stats_data.append({
        'Metric': 'Families with Mixed Closeout Status',
        'Count': len(families_with_mixed),
        'Percentage': f'{len(families_with_mixed)/len(families_with_ct)*100:.1f}%' if families_with_ct else '0%',
        'Description': 'Families where some members closed, some still open'
    })
    
    # Enrollment counts
    stats_data.append({
        'Metric': '',
        'Count': '',
        'Percentage': '',
        'Description': ''
    })
    
    stats_data.append({
        'Metric': 'Total Family Enrollment Actions',
        'Count': len(family_adds) + len(family_closes),
        'Percentage': '',
        'Description': 'Total adds + closes for families'
    })
    
    stats_data.append({
        'Metric': '  - Family Enrollments to Add',
        'Count': len(family_adds),
        'Percentage': f'{len(family_adds)/(len(family_adds)+len(family_closes))*100:.1f}%' if (len(family_adds)+len(family_closes)) > 0 else '0%',
        'Description': 'PA enrollments to be created'
    })
    
    stats_data.append({
        'Metric': '  - Family Enrollments to Close',
        'Count': len(family_closes),
        'Percentage': f'{len(family_closes)/(len(family_adds)+len(family_closes))*100:.1f}%' if (len(family_adds)+len(family_closes)) > 0 else '0%',
        'Description': 'PA enrollments to be closed'
    })
    
    # Family size stats
    stats_data.append({
        'Metric': '',
        'Count': '',
        'Percentage': '',
        'Description': ''
    })
    
    family_sizes = []
    for family_acct in families_with_ct:
        if family_acct in family_structure['family_details']:
            family_sizes.append(family_structure['family_details'][family_acct]['member_count'])
    
    if family_sizes:
        stats_data.append({
            'Metric': 'Average Family Size',
            'Count': f'{sum(family_sizes)/len(family_sizes):.1f}',
            'Percentage': '',
            'Description': 'Average number of members per family'
        })
        
        stats_data.append({
            'Metric': 'Minimum Family Size',
            'Count': min(family_sizes),
            'Percentage': '',
            'Description': 'Smallest family processed'
        })
        
        stats_data.append({
            'Metric': 'Maximum Family Size',
            'Count': max(family_sizes),
            'Percentage': '',
            'Description': 'Largest family processed'
        })
    
    return pd.DataFrame(stats_data)


def create_individual_family_comparison(results: Dict, logger: Logger) -> pd.DataFrame:
    """
    Create side-by-side comparison of Individual vs Family processing.
    """
    # Split results by type
    individual_adds = [r for r in results['to_add'] if not r.get('FamilyAcct')]
    family_adds = [r for r in results['to_add'] if r.get('FamilyAcct')]
    
    individual_closes = [r for r in results['to_close'] if not r.get('FamilyAcct')]
    family_closes = [r for r in results['to_close'] if r.get('FamilyAcct')]
    
    individual_errors = [r for r in results['errors'] if not r.get('FamilyAcct')]
    family_errors = [r for r in results['errors'] if r.get('FamilyAcct')]
    
    # Create comparison data
    comparison_data = []
    
    comparison_data.append({
        'Metric': 'Enrollments to Add',
        'Individual': len(individual_adds),
        'Family': len(family_adds),
        'Total': len(individual_adds) + len(family_adds),
        'Individual %': f'{len(individual_adds)/(len(individual_adds)+len(family_adds))*100:.1f}%' if (len(individual_adds)+len(family_adds)) > 0 else '0%',
        'Family %': f'{len(family_adds)/(len(individual_adds)+len(family_adds))*100:.1f}%' if (len(individual_adds)+len(family_adds)) > 0 else '0%'
    })
    
    comparison_data.append({
        'Metric': 'Enrollments to Close',
        'Individual': len(individual_closes),
        'Family': len(family_closes),
        'Total': len(individual_closes) + len(family_closes),
        'Individual %': f'{len(individual_closes)/(len(individual_closes)+len(family_closes))*100:.1f}%' if (len(individual_closes)+len(family_closes)) > 0 else '0%',
        'Family %': f'{len(family_closes)/(len(individual_closes)+len(family_closes))*100:.1f}%' if (len(individual_closes)+len(family_closes)) > 0 else '0%'
    })
    
    comparison_data.append({
        'Metric': 'Errors Flagged',
        'Individual': len(individual_errors),
        'Family': len(family_errors),
        'Total': len(individual_errors) + len(family_errors),
        'Individual %': f'{len(individual_errors)/(len(individual_errors)+len(family_errors))*100:.1f}%' if (len(individual_errors)+len(family_errors)) > 0 else '0%',
        'Family %': f'{len(family_errors)/(len(individual_errors)+len(family_errors))*100:.1f}%' if (len(individual_errors)+len(family_errors)) > 0 else '0%'
    })
    
    comparison_data.append({
        'Metric': '',
        'Individual': '',
        'Family': '',
        'Total': '',
        'Individual %': '',
        'Family %': ''
    })
    
    comparison_data.append({
        'Metric': 'Total Actions',
        'Individual': len(individual_adds) + len(individual_closes),
        'Family': len(family_adds) + len(family_closes),
        'Total': len(individual_adds) + len(individual_closes) + len(family_adds) + len(family_closes),
        'Individual %': f'{(len(individual_adds)+len(individual_closes))/(len(individual_adds)+len(individual_closes)+len(family_adds)+len(family_closes))*100:.1f}%' if (len(individual_adds)+len(individual_closes)+len(family_adds)+len(family_closes)) > 0 else '0%',
        'Family %': f'{(len(family_adds)+len(family_closes))/(len(individual_adds)+len(individual_closes)+len(family_adds)+len(family_closes))*100:.1f}%' if (len(individual_adds)+len(individual_closes)+len(family_adds)+len(family_closes)) > 0 else '0%'
    })
    
    return pd.DataFrame(comparison_data)


def create_family_member_details(results: Dict,
                                 family_structure: Dict,
                                 families_with_ct: set,
                                 ct_enrollments: pd.DataFrame,
                                 ct_programs: set,
                                 logger: Logger) -> pd.DataFrame:
    """
    Create detailed list of family members for families with CT enrollments.
    """
    member_details = []
    
    # Get families that have family-type enrollments being added
    family_adds = [r for r in results['to_add'] if r.get('FamilyAcct')]
    families_with_adds = set(r['FamilyAcct'] for r in family_adds)
    
    for family_acct in sorted(families_with_ct):
        if family_acct not in family_structure['family_details']:
            continue
        
        family_info = family_structure['family_details'][family_acct]
        pa_client_id = family_info.get('pa_client_id')
        members = family_info['members']
        
        # Determine if this family has enrollments being added
        has_family_adds = family_acct in families_with_adds
        
        for member_id in members:
            # Check if this member has CT enrollments in our programs
            member_ct_enrollments = ct_enrollments[
                (ct_enrollments['Client_ID'] == member_id) &
                (ct_enrollments['Program'].isin(ct_programs))
            ]
            
            member_ct_count = len(member_ct_enrollments)
            
            # Get member name from CT enrollments (if they have any)
            member_name = ''
            if member_ct_count > 0:
                member_name = member_ct_enrollments.iloc[0].get('Name', '')
            
            is_pa = (member_id == pa_client_id)
            
            member_details.append({
                'FamilyAcct': family_acct,
                'Client_ID': member_id,
                'Client_Name': member_name,
                'Is_PA': 'Yes' if is_pa else 'No',
                'Family_Size': len(members),
                'CT_Enrollment_Count': member_ct_count,
                'Has_CT_Enrollments': 'Yes' if member_ct_count > 0 else 'No',
                'Family_Has_Adds': 'Yes' if has_family_adds else 'No'
            })
    
    return pd.DataFrame(member_details)


def add_family_member_count(df: pd.DataFrame, family_structure: Dict) -> pd.DataFrame:
    """
    Add Family_Member_Count column to a dataframe.
    
    Args:
        df: DataFrame with Client_ID column
        family_structure: Family structure dictionary
    
    Returns:
        DataFrame with Family_Member_Count column added
    """
    if df.empty or 'Client_ID' not in df.columns:
        return df
    
    df = df.copy()
    
    def get_member_count(client_id):
        """Get family member count for a client."""
        if pd.isna(client_id):
            return None
        
        # Try lookup with original type first, then as string
        # client_to_family keys might be int or str depending on how data was loaded
        family_acct = family_structure['client_to_family'].get(client_id)
        
        # If not found, try as string
        if not family_acct:
            family_acct = family_structure['client_to_family'].get(str(client_id))
        
        # If still not found, try as int (if possible)
        if not family_acct:
            try:
                family_acct = family_structure['client_to_family'].get(int(client_id))
            except (ValueError, TypeError):
                pass
        
        if not family_acct:
            return 1  # No family = individual (count as 1)
        
        # If family_acct is INDIVIDUAL_, count is 1
        if str(family_acct).startswith('INDIVIDUAL_'):
            return 1
        
        # Get family details for real families
        if family_acct in family_structure['family_details']:
            family_info = family_structure['family_details'][family_acct]
            return len(family_info.get('members', []))
        
        # Family account found in client_to_family but not in family_details
        # This shouldn't happen for real families - might indicate data issue
        # Return 1 as safe default
        return 1
    
    # Add Family_Member_Count column
    df['Family_Member_Count'] = df['Client_ID'].apply(get_member_count)
    
    return df


def write_output_files(results: Dict,
                       orphaned_ct: pd.DataFrame,
                       eto_excluded: pd.DataFrame,
                       funding_excluded_orphans: List[Dict],
                       summary_tabs: Dict[str, pd.DataFrame],
                       diagnostic_sheets: Dict[str, pd.DataFrame],
                       caseload_sheets: Dict[str, pd.DataFrame],
                       remp_sheets: Dict[str, pd.DataFrame],
                       work_eligible_sheets: Dict[str, pd.DataFrame],
                       exit_reason_sheets: Dict[str, pd.DataFrame],
                       compliance_sheets: Dict[str, pd.DataFrame],
                       phase1_sheets: Dict[str, pd.DataFrame],
                       family_analysis_sheets: Dict[str, pd.DataFrame],
                       family_structure: Dict,
                       output_folder: str,
                       logger: Logger):
    """
    Write all output to a single Excel workbook with multiple sheets.
    """
    logger.section("WRITING OUTPUT FILES")
    
    # Create output folder if it doesn't exist
    Path(output_folder).mkdir(parents=True, exist_ok=True)
    
    timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    
    # Single consolidated workbook
    output_file = Path(output_folder) / f'ETO_CT_Reconciliation_{timestamp}.xlsx'
    
    logger.info(f"Writing all outputs to: {output_file.name}")
    
    # Prepare all DataFrames
    sheets_to_write = {}
    
    # 1. Enrollments to Add - split Individual and Family, separate RFIN, RCA, RSIG, and RYMS
    RFIN_PROGRAM = 'RSS - Financial Coaching (RFIN)'
    RCA_PROGRAM = 'Refugee Cash Assistance (RCA)'
    RSIG_PROGRAM = 'Refugee School Impact (RSIG)'
    RYMS_PROGRAM = 'Refugee Youth Mentoring (RYMS)'
    MANUAL_PROGRAMS = [RFIN_PROGRAM, RCA_PROGRAM, RSIG_PROGRAM, RYMS_PROGRAM]
    
    if results['to_add']:
        to_add_df = pd.DataFrame(results['to_add'])
        
        # First, separate manual-processing programs from the rest
        rfin_adds = to_add_df[to_add_df['CT_Program_Name'] == RFIN_PROGRAM].copy() if 'CT_Program_Name' in to_add_df.columns else pd.DataFrame()
        rca_adds = to_add_df[to_add_df['CT_Program_Name'] == RCA_PROGRAM].copy() if 'CT_Program_Name' in to_add_df.columns else pd.DataFrame()
        rsig_adds = to_add_df[to_add_df['CT_Program_Name'] == RSIG_PROGRAM].copy() if 'CT_Program_Name' in to_add_df.columns else pd.DataFrame()
        ryms_adds = to_add_df[to_add_df['CT_Program_Name'] == RYMS_PROGRAM].copy() if 'CT_Program_Name' in to_add_df.columns else pd.DataFrame()
        non_rfin_adds = to_add_df[~to_add_df['CT_Program_Name'].isin(MANUAL_PROGRAMS)].copy() if 'CT_Program_Name' in to_add_df.columns else to_add_df.copy()
        
        # Split non-manual programs by Source or presence of FamilyAcct (excluding INDIVIDUAL_ accounts which are treated as individual)
        # Individual: No FamilyAcct (NaN or empty string) OR FamilyAcct starts with INDIVIDUAL_
        if 'FamilyAcct' in non_rfin_adds.columns:
            is_individual = (
                non_rfin_adds['FamilyAcct'].isna() | 
                (non_rfin_adds['FamilyAcct'].astype(str) == '') |
                non_rfin_adds['FamilyAcct'].astype(str).str.startswith('INDIVIDUAL_')
            )
            individual_adds = non_rfin_adds[is_individual].copy()
            family_adds = non_rfin_adds[~is_individual].copy()
        else:
            individual_adds = non_rfin_adds.copy()
            family_adds = pd.DataFrame()
        
        # Individual adds (excluding manual programs, including INDIVIDUAL_ families)
        if len(individual_adds) > 0:
            individual_adds = individual_adds.sort_values(['Client_ID', 'CT_Program_Name', 'Enroll_Date'])
            
            # Enrich FamilyAcct from family structure
            client_to_family = family_structure.get('client_to_family', {})
            individual_adds['FamilyAcct'] = individual_adds['Client_ID'].map(client_to_family)
            
            individual_adds = add_family_member_count(individual_adds, family_structure)
            sheets_to_write['Enrollments to Add - Individual'] = individual_adds
            logger.info(f"  ✓ {len(individual_adds):,} Individual enrollments to add")
        else:
            sheets_to_write['Enrollments to Add - Individual'] = pd.DataFrame({
                'Message': ['No Individual enrollments need to be added']
            })
        
        # Family adds (excluding manual programs, excluding INDIVIDUAL_ families)
        if len(family_adds) > 0:
            family_adds = family_adds.sort_values(['FamilyAcct', 'CT_Program_Name', 'Enroll_Date'])
            family_adds = add_family_member_count(family_adds, family_structure)
            sheets_to_write['Enrollments to Add - Family'] = family_adds
            logger.info(f"  ✓ {len(family_adds):,} Family enrollments to add")
        else:
            sheets_to_write['Enrollments to Add - Family'] = pd.DataFrame({
                'Message': ['No Family enrollments need to be added']
            })
            logger.info("  ✓ 0 Family enrollments to add")
        
        # RFIN adds (separate sheet)
        if len(rfin_adds) > 0:
            rfin_adds = rfin_adds.sort_values(['Client_ID', 'Enroll_Date'])
            rfin_adds = add_family_member_count(rfin_adds, family_structure)
            sheets_to_write['RFIN - Enrollments to Add'] = rfin_adds
            logger.info(f"  ✓ {len(rfin_adds):,} RFIN enrollments to add (manual processing)")
        else:
            sheets_to_write['RFIN - Enrollments to Add'] = pd.DataFrame({
                'Message': ['No RFIN enrollments need to be added']
            })
        
        # RCA adds (separate sheet)
        if len(rca_adds) > 0:
            rca_adds = rca_adds.sort_values(['Client_ID', 'Enroll_Date'])
            rca_adds = add_family_member_count(rca_adds, family_structure)
            sheets_to_write['RCA - Enrollments to Add'] = rca_adds
            logger.info(f"  ✓ {len(rca_adds):,} RCA enrollments to add (manual processing)")
        else:
            sheets_to_write['RCA - Enrollments to Add'] = pd.DataFrame({
                'Message': ['No RCA enrollments need to be added']
            })
        
        # RSIG adds (separate sheet)
        if len(rsig_adds) > 0:
            rsig_adds = rsig_adds.sort_values(['Client_ID', 'Enroll_Date'])
            rsig_adds = add_family_member_count(rsig_adds, family_structure)
            sheets_to_write['RSIG - Enrollments to Add'] = rsig_adds
            logger.info(f"  ✓ {len(rsig_adds):,} RSIG enrollments to add (manual processing)")
        else:
            sheets_to_write['RSIG - Enrollments to Add'] = pd.DataFrame({
                'Message': ['No RSIG enrollments need to be added']
            })
        
        # RYMS adds (separate sheet)
        if len(ryms_adds) > 0:
            ryms_adds = ryms_adds.sort_values(['Client_ID', 'Enroll_Date'])
            ryms_adds = add_family_member_count(ryms_adds, family_structure)
            sheets_to_write['RYMS - Enrollments to Add'] = ryms_adds
            logger.info(f"  ✓ {len(ryms_adds):,} RYMS enrollments to add (manual processing)")
        else:
            sheets_to_write['RYMS - Enrollments to Add'] = pd.DataFrame({
                'Message': ['No RYMS enrollments need to be added']
            })
    else:
        sheets_to_write['Enrollments to Add - Individual'] = pd.DataFrame({
            'Message': ['No Individual enrollments need to be added']
        })
        sheets_to_write['Enrollments to Add - Family'] = pd.DataFrame({
            'Message': ['No Family enrollments need to be added']
        })
        sheets_to_write['RFIN - Enrollments to Add'] = pd.DataFrame({
            'Message': ['No RFIN enrollments need to be added']
        })
        sheets_to_write['RCA - Enrollments to Add'] = pd.DataFrame({
            'Message': ['No RCA enrollments need to be added']
        })
        sheets_to_write['RSIG - Enrollments to Add'] = pd.DataFrame({
            'Message': ['No RSIG enrollments need to be added']
        })
        sheets_to_write['RYMS - Enrollments to Add'] = pd.DataFrame({
            'Message': ['No RYMS enrollments need to be added']
        })
        logger.info("  ✓ No enrollments to add")
    
    # 2. Enrollments to Close - split Individual and Family, separate RFIN, RCA, RSIG, and RYMS
    if results['to_close']:
        to_close_df = pd.DataFrame(results['to_close'])
        
        # Reorder columns to place ETO_Project_End_Reason between Exit_Reason and Project_End_Reason___Other
        if 'ETO_Project_End_Reason' in to_close_df.columns:
            cols = list(to_close_df.columns)
            if 'Exit_Reason' in cols and 'Project_End_Reason___Other' in cols:
                cols.remove('ETO_Project_End_Reason')
                insert_pos = cols.index('Exit_Reason') + 1
                cols.insert(insert_pos, 'ETO_Project_End_Reason')
                to_close_df = to_close_df[cols]
        
        # Log breakdown BEFORE filtering so the full picture is visible
        if 'Current_Exit_Date' in to_close_df.columns:
            n_open_before   = to_close_df['Current_Exit_Date'].isna().sum()
            n_update_before = to_close_df['Current_Exit_Date'].notna().sum()
            logger.info(f"  Close actions identified: {len(to_close_df):,} total")
            logger.info(f"    → {n_open_before:,} CT open enrollments that need to be closed")
            logger.info(f"    → {n_update_before:,} CT already-closed enrollments whose close date needs correcting")

        # Apply 31-day tolerance: drop close actions where the CT enrollment is
        # already closed AND the new exit date differs by 31 days or fewer.
        # Open enrollments (Current_Exit_Date is null) always pass through.
        if 'Current_Exit_Date' in to_close_df.columns and 'New_Exit_Date' in to_close_df.columns:
            already_closed = to_close_df['Current_Exit_Date'].notna()
            date_diff = (
                pd.to_datetime(to_close_df['New_Exit_Date'], errors='coerce') -
                pd.to_datetime(to_close_df['Current_Exit_Date'], errors='coerce')
            ).abs().dt.days
            # Also require both dates to be in the same fiscal year.
            # A ≤31-day shift that crosses 9/30/2025 → 10/1/2025 changes which FY
            # the client was served in, so we must keep those.
            fy26_start = pd.Timestamp('2025-10-01')
            current_dt = pd.to_datetime(to_close_df['Current_Exit_Date'], errors='coerce')
            new_dt = pd.to_datetime(to_close_df['New_Exit_Date'], errors='coerce')
            same_fy = ((current_dt < fy26_start) == (new_dt < fy26_start))  # both pre-FY26 or both FY26+
            within_tolerance = already_closed & (date_diff <= 31) & same_fy
            n_dropped = within_tolerance.sum()
            if n_dropped > 0:
                to_close_df = to_close_df[~within_tolerance].copy()
                logger.info(f"  Filtered out {n_dropped:,} date corrections: close date diff ≤31 days, same fiscal year (within tolerance — no action needed)")

        # Apply pre-FY26 rule: drop close actions where the CT enrollment is
        # already closed AND both the current and new exit dates are on or before 9/30/2025.
        # If either date touches FY26 (>=10/1/2025), keep it.
        if 'Current_Exit_Date' in to_close_df.columns and 'New_Exit_Date' in to_close_df.columns:
            pre_fy26_cutoff = pd.Timestamp('2025-09-30')
            already_closed2 = to_close_df['Current_Exit_Date'].notna()
            current_pre_fy26 = pd.to_datetime(to_close_df['Current_Exit_Date'], errors='coerce') <= pre_fy26_cutoff
            new_pre_fy26 = pd.to_datetime(to_close_df['New_Exit_Date'], errors='coerce') <= pre_fy26_cutoff
            both_pre_fy26 = already_closed2 & current_pre_fy26 & new_pre_fy26
            n_dropped_pre = both_pre_fy26.sum()
            if n_dropped_pre > 0:
                to_close_df = to_close_df[~both_pre_fy26].copy()
                logger.info(f"  Filtered out {n_dropped_pre:,} date corrections: both current and new close dates are pre-FY26 (no FY26 impact — no action needed)")

        # Log breakdown AFTER filtering so actionable work is clear
        if 'Current_Exit_Date' in to_close_df.columns:
            n_open_after   = to_close_df['Current_Exit_Date'].isna().sum()
            n_update_after = to_close_df['Current_Exit_Date'].notna().sum()
            logger.info(f"  Actionable close actions after filtering: {len(to_close_df):,} total")
            logger.info(f"    → {n_open_after:,} CT open enrollments to close")
            logger.info(f"    → {n_update_after:,} CT closed enrollments requiring a date correction")
        
        # First, separate manual-processing programs from the rest
        rfin_closes = to_close_df[to_close_df['CT_Program_Name'] == RFIN_PROGRAM].copy() if 'CT_Program_Name' in to_close_df.columns else pd.DataFrame()
        rca_closes = to_close_df[to_close_df['CT_Program_Name'] == RCA_PROGRAM].copy() if 'CT_Program_Name' in to_close_df.columns else pd.DataFrame()
        rsig_closes = to_close_df[to_close_df['CT_Program_Name'] == RSIG_PROGRAM].copy() if 'CT_Program_Name' in to_close_df.columns else pd.DataFrame()
        ryms_closes = to_close_df[to_close_df['CT_Program_Name'] == RYMS_PROGRAM].copy() if 'CT_Program_Name' in to_close_df.columns else pd.DataFrame()
        non_rfin_closes = to_close_df[~to_close_df['CT_Program_Name'].isin(MANUAL_PROGRAMS)].copy() if 'CT_Program_Name' in to_close_df.columns else to_close_df.copy()
        
        # Split non-manual programs by presence of FamilyAcct (excluding INDIVIDUAL_ accounts which are treated as individual)
        # Individual: No FamilyAcct (NaN or empty string) OR FamilyAcct starts with INDIVIDUAL_
        if 'FamilyAcct' in non_rfin_closes.columns:
            is_individual = (
                non_rfin_closes['FamilyAcct'].isna() | 
                (non_rfin_closes['FamilyAcct'].astype(str) == '') |
                non_rfin_closes['FamilyAcct'].astype(str).str.startswith('INDIVIDUAL_')
            )
            individual_closes = non_rfin_closes[is_individual].copy()
            family_closes = non_rfin_closes[~is_individual].copy()
        else:
            individual_closes = non_rfin_closes.copy()
            family_closes = pd.DataFrame()
        
        # Individual closes (excluding manual programs, including INDIVIDUAL_ families)
        if len(individual_closes) > 0:
            individual_closes = individual_closes.sort_values(['Client_ID', 'New_Exit_Date'])
            individual_closes = add_family_member_count(individual_closes, family_structure)
            sheets_to_write['Enrollments to Close - Individual'] = individual_closes
            logger.info(f"  ✓ {len(individual_closes):,} Individual enrollments to close")
        else:
            sheets_to_write['Enrollments to Close - Individual'] = pd.DataFrame({
                'Message': ['No Individual enrollments need to be closed']
            })
        
        # Family closes (excluding manual programs, excluding INDIVIDUAL_ families)
        if len(family_closes) > 0:
            family_closes = family_closes.sort_values(['FamilyAcct', 'New_Exit_Date'])
            family_closes = add_family_member_count(family_closes, family_structure)
            sheets_to_write['Enrollments to Close - Family'] = family_closes
            logger.info(f"  ✓ {len(family_closes):,} Family enrollments to close")
        else:
            sheets_to_write['Enrollments to Close - Family'] = pd.DataFrame({
                'Message': ['No Family enrollments need to be closed']
            })
        
        # RFIN closes (separate sheet)
        if len(rfin_closes) > 0:
            rfin_closes = rfin_closes.sort_values(['Client_ID', 'New_Exit_Date'])
            rfin_closes = add_family_member_count(rfin_closes, family_structure)
            sheets_to_write['RFIN - Enrollments to Close'] = rfin_closes
            logger.info(f"  ✓ {len(rfin_closes):,} RFIN enrollments to close (manual processing)")
        else:
            sheets_to_write['RFIN - Enrollments to Close'] = pd.DataFrame({
                'Message': ['No RFIN enrollments need to be closed']
            })
        
        # RCA closes (separate sheet)
        if len(rca_closes) > 0:
            rca_closes = rca_closes.sort_values(['Client_ID', 'New_Exit_Date'])
            rca_closes = add_family_member_count(rca_closes, family_structure)
            sheets_to_write['RCA - Enrollments to Close'] = rca_closes
            logger.info(f"  ✓ {len(rca_closes):,} RCA enrollments to close (manual processing)")
        else:
            sheets_to_write['RCA - Enrollments to Close'] = pd.DataFrame({
                'Message': ['No RCA enrollments need to be closed']
            })
        
        # RSIG closes (separate sheet)
        if len(rsig_closes) > 0:
            rsig_closes = rsig_closes.sort_values(['Client_ID', 'New_Exit_Date'])
            rsig_closes = add_family_member_count(rsig_closes, family_structure)
            sheets_to_write['RSIG - Enrollments to Close'] = rsig_closes
            logger.info(f"  ✓ {len(rsig_closes):,} RSIG enrollments to close (manual processing)")
        else:
            sheets_to_write['RSIG - Enrollments to Close'] = pd.DataFrame({
                'Message': ['No RSIG enrollments need to be closed']
            })
        
        # RYMS closes (separate sheet)
        if len(ryms_closes) > 0:
            ryms_closes = ryms_closes.sort_values(['Client_ID', 'New_Exit_Date'])
            ryms_closes = add_family_member_count(ryms_closes, family_structure)
            sheets_to_write['RYMS - Enrollments to Close'] = ryms_closes
            logger.info(f"  ✓ {len(ryms_closes):,} RYMS enrollments to close (manual processing)")
        else:
            sheets_to_write['RYMS - Enrollments to Close'] = pd.DataFrame({
                'Message': ['No RYMS enrollments need to be closed']
            })
    else:
        sheets_to_write['Enrollments to Close - Individual'] = pd.DataFrame({
            'Message': ['No Individual enrollments need to be closed']
        })
        sheets_to_write['Enrollments to Close - Family'] = pd.DataFrame({
            'Message': ['No Family enrollments need to be closed']
        })
        sheets_to_write['RFIN - Enrollments to Close'] = pd.DataFrame({
            'Message': ['No RFIN enrollments need to be closed']
        })
        sheets_to_write['RCA - Enrollments to Close'] = pd.DataFrame({
            'Message': ['No RCA enrollments need to be closed']
        })
        sheets_to_write['RSIG - Enrollments to Close'] = pd.DataFrame({
            'Message': ['No RSIG enrollments need to be closed']
        })
        sheets_to_write['RYMS - Enrollments to Close'] = pd.DataFrame({
            'Message': ['No RYMS enrollments need to be closed']
        })
        logger.info("  ✓ No enrollments to close")
    
    # 3. Errors
    if results['errors']:
        errors_df = pd.DataFrame(results['errors'])
        # Sort by severity and type
        severity_order = {'High': 0, 'Medium': 1, 'Low': 2}
        errors_df['_severity_order'] = errors_df['Error_Severity'].map(severity_order)
        errors_df = errors_df.sort_values(['_severity_order', 'Error_Type', 'Client_ID'])
        errors_df = errors_df.drop('_severity_order', axis=1)
        sheets_to_write['Errors for Manual Review'] = errors_df
        logger.info(f"  ✓ {len(errors_df):,} errors flagged")
    else:
        sheets_to_write['Errors for Manual Review'] = pd.DataFrame({
            'Message': ['No errors flagged']
        })
        logger.info("  ✓ No errors flagged")
    
    # 4. Orphaned CT Enrollments — exclude funding-excluded rows (they have their own tab)
    if len(orphaned_ct) > 0:
        orphaned_ct_non_funding = orphaned_ct[orphaned_ct['Orphan_Reason'] != 'funding_excluded'].copy()
        orphaned_ct_sorted = orphaned_ct_non_funding.sort_values(['Client_ID', 'Enroll_Date'])
        n_funding_excl = len(orphaned_ct) - len(orphaned_ct_non_funding)
        sheets_to_write['Orphaned CT Enrollments'] = orphaned_ct_sorted
        logger.info(f"  ✓ {len(orphaned_ct_sorted):,} orphaned CT enrollments ({n_funding_excl:,} funding-excluded moved to separate tab)")
    else:
        sheets_to_write['Orphaned CT Enrollments'] = pd.DataFrame({
            'Message': ['No orphaned CT enrollments found']
        })
        logger.info("  ✓ No orphaned CT enrollments")

    # 4a-ii. Funding-Excluded Orphans — separate tab with ETO detail rows
    if funding_excluded_orphans:
        fe_df = pd.DataFrame(funding_excluded_orphans)
        fe_df = fe_df.sort_values(['CT_Program_Name', 'CT_Client_ID', 'ETO_Project_Start_Date'],
                                  key=lambda col: col.astype(str))
        sheets_to_write['Orphans - Funding Excluded'] = fe_df
        logger.info(f"  ✓ {len(fe_df):,} funding-excluded orphan detail rows")
    else:
        sheets_to_write['Orphans - Funding Excluded'] = pd.DataFrame({
            'Message': ['No funding-excluded orphans found']
        })
        logger.info("  ✓ No funding-excluded orphans")
    
    # 4b. Family Mixed Closeout Status (NEW - Phase 3)
    if results.get('mixed_closeout') and len(results['mixed_closeout']) > 0:
        mixed_closeout_df = pd.DataFrame(results['mixed_closeout'])
        mixed_closeout_df = mixed_closeout_df.sort_values(['FamilyAcct', 'CT_Program_Name'])
        sheets_to_write['Family Mixed Closeout Status'] = mixed_closeout_df
        logger.info(f"  ✓ {len(mixed_closeout_df):,} families with mixed closeout status")
    else:
        sheets_to_write['Family Mixed Closeout Status'] = pd.DataFrame({
            'Message': ['No families with mixed closeout status']
        })
        logger.info("  ✓ No families with mixed closeout status")
    
    # 4c. Skipped Pre-FY26 - Individual
    indiv_skipped = [r for r in results.get('skipped_pre_fy26', []) if r.get('Type') == 'Individual']
    if indiv_skipped:
        indiv_skipped_df = pd.DataFrame(indiv_skipped).drop(columns=['Type'], errors='ignore')
        indiv_skipped_df = indiv_skipped_df.sort_values(
            ['Client_ID', 'CT_Program_Name', 'ETO_Enroll_Date'],
            key=lambda col: col.astype(str)
        )
        sheets_to_write['Skipped Pre-FY26 - Individual'] = indiv_skipped_df
        logger.info(f"  ✓ {len(indiv_skipped_df):,} Individual enrollments skipped (pre-FY26)")
    else:
        sheets_to_write['Skipped Pre-FY26 - Individual'] = pd.DataFrame({
            'Message': ['No Individual enrollments were skipped for being outside FY26']
        })
        logger.info("  ✓ No Individual pre-FY26 skips")
    
    # 4d. Skipped Pre-FY26 - Family
    fam_skipped = [r for r in results.get('skipped_pre_fy26', []) if r.get('Type') == 'Family']
    if fam_skipped:
        fam_skipped_df = pd.DataFrame(fam_skipped).drop(columns=['Type'], errors='ignore')
        fam_skipped_df = fam_skipped_df.sort_values(
            ['FamilyAcct', 'CT_Program_Name'],
            key=lambda col: col.astype(str)
        )
        sheets_to_write['Skipped Pre-FY26 - Family'] = fam_skipped_df
        logger.info(f"  ✓ {len(fam_skipped_df):,} Family enrollments skipped (pre-FY26)")
    else:
        sheets_to_write['Skipped Pre-FY26 - Family'] = pd.DataFrame({
            'Message': ['No Family enrollments were skipped for being outside FY26']
        })
        logger.info("  ✓ No Family pre-FY26 skips")
    
    # 5. Excluded Non-NJOR Enrollments
    if len(eto_excluded) > 0:
        # Add exclusion reason
        eto_excluded_output = eto_excluded.copy()
        
        # Select relevant columns if they exist
        cols_to_keep = []
        possible_cols = ['Participant_Site_Identifier', 'First Name', 'Last Name', 'Project_Name', 
                        'Response_ID', 'Project_Start_Date', 'Project_End_Date', 
                        'Funding_Source', 'Secondary_Funding_Stream']
        
        for col in possible_cols:
            if col in eto_excluded_output.columns:
                cols_to_keep.append(col)
        
        if cols_to_keep:
            eto_excluded_output = eto_excluded_output[cols_to_keep].copy()
        
        # Add client name if we have first and last
        if 'First Name' in eto_excluded_output.columns and 'Last Name' in eto_excluded_output.columns:
            eto_excluded_output['Client_Name'] = eto_excluded_output['First Name'].astype(str) + ' ' + eto_excluded_output['Last Name'].astype(str)
        
        # Exclusion_Reason column may already exist from the filter function
        # If not, add a generic one
        if 'Exclusion_Reason' not in eto_excluded_output.columns:
            eto_excluded_output['Exclusion_Reason'] = 'Did not meet project-specific funding requirements'
        
        # Sort by funding source (nulls first)
        if 'Funding_Source' in eto_excluded_output.columns:
            eto_excluded_output = eto_excluded_output.sort_values('Funding_Source', na_position='first')
        
        sheets_to_write['Excluded - Funding Source'] = eto_excluded_output
        logger.info(f"  ✓ {len(eto_excluded_output):,} excluded enrollments")
    else:
        sheets_to_write['Excluded - Funding Source'] = pd.DataFrame({
            'Message': ['No enrollments excluded due to funding source requirements']
        })
        logger.info("  ✓ No enrollments excluded due to funding")
    
    # 6. QA Detailed Reconciliation
    if results['qa_details']:
        qa_df = pd.DataFrame(results['qa_details'])
        qa_df = qa_df.sort_values(['Client_ID', 'CT_Program_Name'])
        sheets_to_write['QA Detailed Reconciliation'] = qa_df
        logger.info(f"  ✓ {len(qa_df):,} QA detail records")
    else:
        sheets_to_write['QA Detailed Reconciliation'] = pd.DataFrame({
            'Message': ['No QA details available']
        })
        logger.info("  ✓ No QA details to write")
    
    # 7. Add diagnostic sheets
    for sheet_name, df in diagnostic_sheets.items():
        sheets_to_write[sheet_name] = df
    
    if diagnostic_sheets:
        logger.info(f"  ✓ {len(diagnostic_sheets)} diagnostic sheets")
    
    # 8. Add all summary tabs
    for tab_name, df in summary_tabs.items():
        # Prepend "Summary - " to distinguish summary tabs
        sheet_name = f'Summary - {tab_name}'
        sheets_to_write[sheet_name] = df
    
    logger.info(f"  ✓ {len(summary_tabs)} summary tabs")
    
    # 9. Add caseload projection sheets
    for sheet_name, df in caseload_sheets.items():
        # Prepend "CASELOAD - " to distinguish caseload projection tabs
        full_sheet_name = f'CASELOAD - {sheet_name}'
        sheets_to_write[full_sheet_name] = df
    
    logger.info(f"  ✓ {len(caseload_sheets)} caseload projection sheets")
    
    # 10. Add REMP exemption analysis sheets
    for sheet_name, df in remp_sheets.items():
        # Prepend "REMP - " to distinguish REMP analysis tabs
        full_sheet_name = f'REMP - {sheet_name}'
        sheets_to_write[full_sheet_name] = df
    
    if remp_sheets:
        logger.info(f"  ✓ {len(remp_sheets)} REMP exemption analysis sheets")
    else:
        logger.info("  ✓ No REMP exemption analysis (no REMP enrollments)")
    
    # 11. Add work-eligible caseload analysis sheets
    for sheet_name, df in work_eligible_sheets.items():
        # Prepend "WORK-ELIGIBLE - " to distinguish these tabs
        full_sheet_name = f'WORK-ELIGIBLE - {sheet_name}'
        sheets_to_write[full_sheet_name] = df
    
    if work_eligible_sheets:
        logger.info(f"  ✓ {len(work_eligible_sheets)} work-eligible caseload sheets")
    else:
        logger.info("  ✓ No work-eligible analysis (no exemptions data)")
    
    # 12. Add exit/end reason analysis sheets
    for sheet_name, df in exit_reason_sheets.items():
        # Prepend "EXIT REASONS - " to distinguish these tabs
        full_sheet_name = f'EXIT REASONS - {sheet_name}'
        sheets_to_write[full_sheet_name] = df
    
    if exit_reason_sheets:
        logger.info(f"  ✓ {len(exit_reason_sheets)} exit/end reason analysis sheets")
    else:
        logger.info("  ✓ No exit reason analysis")
    
    # 13. Add 60-month compliance analysis sheets
    for sheet_name, df in compliance_sheets.items():
        # Prepend "60 MONTH - " to distinguish these tabs
        full_sheet_name = f'60 MONTH - {sheet_name}'
        sheets_to_write[full_sheet_name] = df
    
    if compliance_sheets:
        logger.info(f"  ✓ {len(compliance_sheets)} 60-month compliance sheets")
    else:
        logger.info("  ✓ No 60-month compliance analysis")
    
    # 14. Add Phase 1 diagnostic sheets
    for sheet_name, df in phase1_sheets.items():
        sheets_to_write[sheet_name] = df
    
    if phase1_sheets:
        logger.info(f"  ✓ {len(phase1_sheets)} Phase 1 family diagnostic sheets")
    else:
        logger.info("  ✓ No Phase 1 diagnostics")
    
    # 15. Add Family Analysis sheets (Option B-Lite)
    for sheet_name, df in family_analysis_sheets.items():
        sheets_to_write[sheet_name] = df
    
    if family_analysis_sheets:
        logger.info(f"  ✓ {len(family_analysis_sheets)} family enrollment analysis sheets")
    else:
        logger.info("  ✓ No family analysis sheets")
    
    # Write all sheets to one workbook
    logger.info(f"\nWriting {len(sheets_to_write)} sheets to workbook...")
    logger.info("  Applying basic Excel formatting (auto-width columns, frozen headers)...")
    
    with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
        sheet_index = 0
        for sheet_name, df in sheets_to_write.items():
            # Excel sheet names have a 31 character limit
            original_sheet_name = sheet_name
            if len(sheet_name) > 31:
                sheet_name = sheet_name[:31]
            
            # Write the dataframe
            df.to_excel(writer, sheet_name=sheet_name, index=False)
            logger.info(f"    ✓ {sheet_name}")
            
            # Get the worksheet to apply formatting
            worksheet = writer.sheets[sheet_name]
            
            # Apply basic formatting if the sheet has data
            if len(df) > 0:
                # Auto-adjust column widths
                for column_cells in worksheet.columns:
                    length = 0
                    column = column_cells[0].column_letter
                    
                    for cell in column_cells:
                        try:
                            if cell.value:
                                cell_length = len(str(cell.value))
                                if cell_length > length:
                                    length = cell_length
                        except Exception:
                            pass
                    
                    # Set column width (with max of 50 to avoid super wide columns)
                    adjusted_width = min(length + 2, 50)
                    worksheet.column_dimensions[column].width = adjusted_width
                
                # Freeze header row
                worksheet.freeze_panes = "A2"
            
            sheet_index += 1
    
    logger.info(f"\n✓ Successfully wrote all outputs to: {output_file.name}")
    logger.info(f"  Total sheets: {len(sheets_to_write)}")
    logger.info(f"  File location: {output_file}")
    
    # Also write the processing log summary
    logger.info(f"\nProcessing log also available at:")
    logger.info(f"  processing_log_{timestamp}.txt")

    return str(output_file)


# ============================================================================
# MAIN EXECUTION
# ============================================================================

def main():
    """Main execution function"""
    
    # Initialize logger
    timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    Path(OUTPUT_FOLDER).mkdir(parents=True, exist_ok=True)
    log_file = Path(OUTPUT_FOLDER) / f'processing_log_{timestamp}.txt'
    logger = Logger(log_file)
    
    logger.section("ETO TO CLIENTTRACK RECONCILIATION - START")
    logger.info(f"Execution started at: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    logger.info(f"Python version: {sys.version}")
    logger.info(f"Pandas version: {pd.__version__}")
    logger.info(f"Output folder: {OUTPUT_FOLDER}")
    logger.info(f"Log file: {log_file}")
    
    try:
        # ====================================================================
        # STEP 1: LOAD ALL FILES
        # ====================================================================
        logger.section("STEP 1: LOADING FILES")
        
        files_loaded = {}
        files_modified = {}

        def _get_modified(path: str) -> str:
            """Return last-modified timestamp string for a file path, or '' if unavailable."""
            try:
                return datetime.fromtimestamp(Path(path).stat().st_mtime).strftime('%Y-%m-%d %H:%M:%S')
            except Exception:
                return ''
        
        # Load Key file
        logger.info("Loading Key file...")
        key_df, key_filename = load_specific_file(
            FILE_CONFIGS['key']['path'],
            FILE_CONFIGS['key']['sheet'],
            logger
        )
        if key_df is None:
            logger.error("Failed to load Key file - cannot proceed")
            show_file_error_popup('Key file', FILE_CONFIGS['key']['path'], 'File could not be loaded', critical=True)
            return
        files_loaded['Key'] = key_filename
        # Key file is a hardcoded specific path — not included in stale check
        key_df = standardize_column_names(key_df)
        
        # Load CT Enrollments
        logger.info("Loading CT Enrollments...")
        ct_enrollments, ct_filename = load_most_recent_file(
            FILE_CONFIGS['ct_enrollments']['path'],
            FILE_CONFIGS['ct_enrollments']['sheet'],
            logger
        )
        if ct_enrollments is None:
            logger.error("Failed to load CT Enrollments - cannot proceed")
            show_file_error_popup('CT Enrollments', FILE_CONFIGS['ct_enrollments']['path'], 'File could not be loaded', critical=True)
            return
        files_loaded['CT Enrollments'] = ct_filename
        files_modified['CT Enrollments'] = _get_modified(str(Path(FILE_CONFIGS['ct_enrollments']['path']) / ct_filename))
        ct_enrollments = standardize_column_names(ct_enrollments)
        
        # Deduplicate on EnrollID - remove duplicate enrollment records from source file glitches
        if 'EnrollID' in ct_enrollments.columns:
            initial_ct_count = len(ct_enrollments)
            ct_enrollments = ct_enrollments.drop_duplicates(subset=['EnrollID'], keep='first')
            dupes_removed = initial_ct_count - len(ct_enrollments)
            if dupes_removed > 0:
                logger.warning(f"  Removed {dupes_removed:,} duplicate EnrollIDs from CT enrollments (kept first occurrence)")
            else:
                logger.info(f"  No duplicate EnrollIDs found in CT enrollments")
        else:
            logger.warning("  EnrollID column not found in CT enrollments - skipping deduplication")
        
        # Parse dates in CT
        logger.info("Parsing CT dates...")
        ct_enrollments = parse_date_column(ct_enrollments, 'Enroll_Date', logger)
        ct_enrollments = parse_date_column(ct_enrollments, 'Exit_Date', logger)
        ct_enrollments = parse_date_column(ct_enrollments, 'Date_of_ORR_Eligibility', logger)
        
        # Keep a copy of unfiltered CT for checking previous enrollments
        ct_enrollments_all = ct_enrollments.copy()
        
        # Filter CT to FY26 for main reconciliation
        logger.info("Filtering CT enrollments to FY26...")
        ct_enrollments = filter_fy26(ct_enrollments, 'Enroll_Date', 'Exit_Date', logger)
        
        # Load Equivalencies
        logger.info("Loading Equivalencies table...")
        equivalencies_df, equiv_filename = load_specific_file(
            FILE_CONFIGS['equivalencies']['path'],
            FILE_CONFIGS['equivalencies']['sheet'],
            logger
        )
        if equivalencies_df is None:
            logger.error("Failed to load Equivalencies - cannot proceed")
            show_file_error_popup('Equivalencies', FILE_CONFIGS['equivalencies']['path'], 'File could not be loaded', critical=True)
            return
        files_loaded['Equivalencies'] = equiv_filename
        # Equivalencies is a hardcoded specific path — not included in stale check
        
        # Standardize equivalencies column names
        equivalencies_df = standardize_column_names(equivalencies_df)
        
        # Load Exit Reason Mapping from same Equivalencies file
        logger.info("Loading Exit Reason Mapping...")
        exit_reason_mapping_df, _ = load_specific_file(
            FILE_CONFIGS['equivalencies']['path'],
            'ETO Close Outs to CT Close Outs',
            logger
        )
        if exit_reason_mapping_df is not None:
            exit_reason_mapping_df = standardize_column_names(exit_reason_mapping_df)
            logger.info(f"  Loaded {len(exit_reason_mapping_df):,} exit reason mappings")
        else:
            logger.warning("Failed to load Exit Reason Mapping - close-out reasons will use raw ETO values")
            should_continue = show_file_error_popup(
                'Exit Reason Mapping',
                FILE_CONFIGS['equivalencies']['path'],
                "Sheet 'ETO Close Outs to CT Close Outs' could not be loaded. CT exit reasons on all closure records will fall back to raw ETO project end reasons instead of mapped CT values.",
                critical=False
            )
            if not should_continue:
                logger.error("User chose to abort after Exit Reason Mapping failed to load")
                return
            exit_reason_mapping_df = pd.DataFrame()
        
        # Load CT Exemptions
        logger.info("Loading CT Exemptions...")
        exemptions_df, exemptions_filename = load_most_recent_file(
            FILE_CONFIGS['ct_exemptions']['path'],
            FILE_CONFIGS['ct_exemptions']['sheet'],
            logger
        )
        if exemptions_df is not None:
            exemptions_df = standardize_column_names(exemptions_df)
            
            # Log available columns for debugging
            logger.info(f"  Exemptions columns after standardization: {', '.join(exemptions_df.columns[:10].tolist())}")
            if len(exemptions_df.columns) > 10:
                logger.info(f"  ... and {len(exemptions_df.columns) - 10} more columns")
            
            # Parse exemption dates
            if 'Exemption_Start_Date' in exemptions_df.columns:
                exemptions_df = parse_date_column(exemptions_df, 'Exemption_Start_Date', logger)
            
            if 'Exemption_Expiration_Date' in exemptions_df.columns:
                exemptions_df = parse_date_column(exemptions_df, 'Exemption_Expiration_Date', logger)
            
            files_loaded['CT Exemptions'] = exemptions_filename
            files_modified['CT Exemptions'] = _get_modified(str(Path(FILE_CONFIGS['ct_exemptions']['path']) / exemptions_filename))
            logger.info(f"  Loaded {len(exemptions_df):,} exemption records")
        else:
            logger.warning("Failed to load CT Exemptions - REMP exemption analysis will be skipped")
            should_continue = show_file_error_popup(
                'CT Exemptions',
                FILE_CONFIGS['ct_exemptions']['path'],
                'File could not be loaded. REMP exemption analysis and Work-Eligible caseload will be empty — all clients will appear as non-exempt.',
                critical=False
            )
            if not should_continue:
                logger.error("User chose to abort after CT Exemptions failed to load")
                return
            exemptions_df = pd.DataFrame()
        
        # Load ALL ClientTrack Participants for family structure
        logger.info("Loading ALL ClientTrack Participants...")
        ct_all_participants_df, ct_all_filename = load_most_recent_file(
            FILE_CONFIGS['ct_all_participants']['path'],
            FILE_CONFIGS['ct_all_participants']['sheet'],
            logger
        )
        if ct_all_participants_df is not None:
            ct_all_participants_df = standardize_column_names(ct_all_participants_df)
            
            # Deduplicate on Client_ID (keep first occurrence)
            initial_count = len(ct_all_participants_df)
            ct_all_participants_df = ct_all_participants_df.drop_duplicates(subset=['Client_ID'], keep='first')
            dupes_removed = initial_count - len(ct_all_participants_df)
            if dupes_removed > 0:
                logger.info(f"  Removed {dupes_removed:,} duplicate Client IDs (kept first occurrence)")
            
            # Parse Date of ORR Eligibility
            if 'Date_of_ORR_Eligibility' in ct_all_participants_df.columns:
                ct_all_participants_df = parse_date_column(ct_all_participants_df, 'Date_of_ORR_Eligibility', logger)
            
            files_loaded['ALL CT Participants'] = ct_all_filename
            files_modified['ALL CT Participants'] = _get_modified(str(Path(FILE_CONFIGS['ct_all_participants']['path']) / ct_all_filename))
            logger.info(f"  Loaded {len(ct_all_participants_df):,} unique participant records")
            
            # Build family structure
            family_structure = build_family_structure(ct_all_participants_df, logger)
        else:
            logger.error("Failed to load ALL CT Participants - family enrollment and 60-month compliance will be affected")
            should_continue = show_file_error_popup(
                'ALL CT Participants',
                FILE_CONFIGS['ct_all_participants']['path'],
                'File could not be loaded. Family enrollment processing will be disabled and 60-month ORR compliance analysis will be incomplete.',
                critical=False
            )
            if not should_continue:
                logger.error("User chose to abort after ALL CT Participants failed to load")
                return
            family_structure = {
                'families': {},
                'client_to_family': {},
                'family_details': {},
                'errors': []
            }
            ct_all_participants_df = pd.DataFrame()
        
        # Load all ETO files
        logger.info("Loading ETO files...")
        eto_dfs = {}
        
        for file_key in ['wfd', 'safety_wellness', 'adult_ed', 'youth', 'fincap']:
            logger.info(f"Loading {file_key}...")
            df, filename = load_most_recent_file(
                FILE_CONFIGS[file_key]['path'],
                FILE_CONFIGS[file_key]['sheet'],
                logger
            )
            if df is not None:
                df = standardize_column_names(df)
                eto_dfs[file_key] = df
                files_loaded[file_key] = filename
                files_modified[file_key] = _get_modified(str(Path(FILE_CONFIGS[file_key]['path']) / filename))
            else:
                logger.warning(f"Failed to load {file_key} - showing user prompt")
                should_continue = show_file_error_popup(
                    file_key,
                    FILE_CONFIGS[file_key]['path'],
                    'File could not be loaded (check log for details)',
                    critical=False
                )
                if not should_continue:
                    logger.error(f"User chose to abort after {file_key} failed to load")
                    return
                logger.warning(f"User chose to continue without {file_key}")
        
        if not eto_dfs:
            logger.error("No ETO files loaded - cannot proceed")
            return

        # ====================================================================
        # STALE FILE CHECK — warn if any loaded file was not modified today
        # ====================================================================
        today_date = datetime.now().date()
        stale_files = []
        for file_type, mod_str in files_modified.items():
            if not mod_str:
                continue  # no timestamp available, skip
            try:
                mod_date = datetime.strptime(mod_str, '%Y-%m-%d %H:%M:%S').date()
                if mod_date < today_date:
                    days_old = (today_date - mod_date).days
                    stale_files.append((file_type, files_loaded.get(file_type, ''), mod_str, days_old))
            except Exception:
                continue

        if stale_files:
            stale_lines = '\n'.join(
                f"  • {ft}: {fn}\n    Last modified: {mod} ({days}d ago)"
                for ft, fn, mod, days in stale_files
            )
            logger.warning(f"  {len(stale_files)} file(s) were not modified today:")
            for ft, fn, mod, days in stale_files:
                logger.warning(f"    {ft}: {fn} — {mod} ({days}d ago)")

            try:
                import tkinter as tk
                from tkinter import messagebox
                root = tk.Tk()
                root.withdraw()
                root.attributes('-topmost', True)
                title = f"⚠️ Stale File Warning — {len(stale_files)} file(s) not from today"
                message = (
                    f"The following file(s) were last modified BEFORE today ({today_date}).\n"
                    f"You may be using outdated data.\n\n"
                    f"{stale_lines}\n\n"
                    f"Click OK to abort and refresh your files,\n"
                    f"or Cancel to continue with the current files."
                )
                user_wants_abort = messagebox.askokcancel(title, message)
                root.destroy()
                if user_wants_abort:
                    logger.error("User chose to abort due to stale file(s)")
                    return
                else:
                    logger.warning("User chose to continue despite stale file(s)")
            except Exception:
                print(f"\n[POPUP FAILED] Stale file warning could not be shown.")
                print("Continuing — check log for stale file details.")


        logger.section("STEP 2: COMBINING AND FILTERING ETO FILES")
        
        # Combine all ETO files
        eto_combined = combine_eto_files(eto_dfs, logger)
        
        # Parse dates
        logger.info("Parsing ETO dates...")
        eto_combined = parse_date_column(eto_combined, 'Project_Start_Date', logger)
        eto_combined = parse_date_column(eto_combined, 'Project_End_Date', logger)
        
        # Validate dates
        logger.info("Validating ETO dates...")
        eto_combined = validate_dates(eto_combined, 'Project_Start_Date', 'Project_End_Date', logger)
        
        # Add FY26 flag (but don't filter yet - we need all enrollments to close CT records)
        logger.info("Flagging ETO enrollments in FY26...")
        eto_combined = flag_fy26(eto_combined, 'Project_Start_Date', 'Project_End_Date', logger)
        
        # Filter by funding source based on project-specific rules in equivalencies
        logger.info("Filtering ETO enrollments by project-specific funding rules...")
        eto_combined, eto_excluded, funding_errors = filter_by_project_funding_rules(eto_combined, equivalencies_df, logger)
        
        # ====================================================================
        # STEP 3: PROCESS ENROLLMENTS
        # ====================================================================
        results = process_enrollments(eto_combined, ct_enrollments, ct_enrollments_all, key_df, equivalencies_df, exit_reason_mapping_df, family_structure, logger)
        
        # Add funding filter errors to results
        if funding_errors:
            results['errors'].extend(funding_errors)
            logger.info(f"  Added {len(funding_errors)} funding filter errors to results")
        
        # ====================================================================
        # STEP 4: FIND ORPHANED CT ENROLLMENTS
        # ====================================================================
        orphaned_ct, orphaned_diagnostics, funding_excluded_orphans = find_orphaned_ct_enrollments(ct_enrollments, eto_combined, equivalencies_df, logger, eto_excluded=eto_excluded, key_df=key_df)
        
        # ====================================================================
        # STEP 5: CREATE SUMMARY REPORT
        # ====================================================================
        summary_tabs = create_summary_report(
            eto_combined, eto_excluded, ct_enrollments, results, orphaned_ct, files_loaded, logger,
            files_modified=files_modified
        )
        
        # ====================================================================
        # STEP 6: CREATE DIAGNOSTIC SHEETS
        # ====================================================================
        diagnostic_sheets = create_diagnostic_sheets(results, orphaned_diagnostics, eto_combined, logger)
        
        # ====================================================================
        # STEP 6a: CREATE PROJECTED CASELOAD ANALYSIS
        # ====================================================================
        caseload_sheets = create_projected_caseload_analysis(eto_combined, ct_enrollments, results, logger)
        
        # ====================================================================
        # STEP 6b: CREATE REMP EXEMPTION ANALYSIS
        # ====================================================================
        remp_sheets = create_remp_exemption_analysis(ct_enrollments, exemptions_df, logger)
        
        # ====================================================================
        # STEP 6c: CREATE WORK-ELIGIBLE CASELOAD ANALYSIS
        # ====================================================================
        work_eligible_sheets = create_work_eligible_caseload_analysis(ct_enrollments, exemptions_df, results, logger)
        
        # ====================================================================
        # STEP 6d: CREATE EXIT/END REASON ANALYSIS
        # ====================================================================
        exit_reason_sheets = create_exit_reason_analysis(ct_enrollments, eto_combined, logger)
        
        # ====================================================================
        # STEP 6e: CREATE 60-MONTH ORR ELIGIBILITY COMPLIANCE ANALYSIS
        # ====================================================================
        compliance_sheets, compliance_closures = create_60_month_compliance_analysis(
            ct_enrollments, eto_combined, key_df, logger,
            ct_enrollments_all=ct_enrollments_all
        )
        
        # Add 60-month limit closures to results
        if compliance_closures:
            results['to_close'].extend(compliance_closures)
            logger.info(f"  Added {len(compliance_closures)} closures from 60-month limit rule")
        
        # ====================================================================
        # STEP 6.5: CREATE PHASE 1 FAMILY DIAGNOSTICS
        # ====================================================================
        phase1_sheets = create_phase1_diagnostic_sheets(family_structure, ct_all_participants_df, logger)
        
        # ====================================================================
        # STEP 6.6: CREATE FAMILY ENROLLMENT ANALYSIS (OPTION B-LITE)
        # ====================================================================
        family_analysis_sheets = create_family_enrollment_analysis(
            results, family_structure, ct_enrollments, equivalencies_df, logger
        )
        
        # ====================================================================
        # STEP 7: WRITE OUTPUT FILES
        # ====================================================================
        output_file = write_output_files(results, orphaned_ct, eto_excluded, funding_excluded_orphans, summary_tabs, diagnostic_sheets, caseload_sheets, remp_sheets, work_eligible_sheets, exit_reason_sheets, compliance_sheets, phase1_sheets, family_analysis_sheets, family_structure, OUTPUT_FOLDER, logger)
        
        # ====================================================================
        # COMPLETION
        # ====================================================================
        logger.section("RECONCILIATION COMPLETE")
        logger.info(f"Execution completed at: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
        logger.info(f"All outputs saved to: {OUTPUT_FOLDER}")
        logger.info("\nNext steps:")
        logger.info("1. Review errors_for_manual_review file and resolve flagged issues")
        logger.info("2. Review qa_detailed_reconciliation file for data quality")
        logger.info("3. Use enrollments_to_add file in Power Automate flow")
        logger.info("4. Use enrollments_to_close file to update CT")
        logger.info("5. Investigate orphaned CT enrollments")
        
        print("\n" + "="*80)
        print("SUCCESS! Reconciliation completed.")
        print(f"Output file: {output_file}")
        print(f"Check log file for details: {log_file}")
        print("="*80)
        
    except Exception as e:
        logger.error(f"FATAL ERROR: {str(e)}")
        logger.error(f"Traceback: {traceback.format_exc()}")
        print("\n" + "="*80)
        print("ERROR! Reconciliation failed.")
        print(f"Check log file for details: {log_file}")
        print("="*80)
        raise


if __name__ == "__main__":
    import traceback
    main()