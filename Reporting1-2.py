import pandas as pd
import re
from datetime import datetime, time as dt_time
import os
import sys
import customtkinter as ctk
from tkinter import filedialog, messagebox
import openpyxl
import time
import logging
import threading
import schedule
from fuzzywuzzy import process
import random
try:
    import pyperclip
except ImportError:
    pyperclip = None
import subprocess

class TradeProcessorApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Trade Processor Pro")
        self.root.geometry("850x650")
        self.root.resizable(False, False)

        # Center the window
        self.root.update_idletasks()
        x = (self.root.winfo_screenwidth() // 2) - (850 // 2)
        y = (self.root.winfo_screenheight() // 2) - (650 // 2)
        self.root.geometry(f"850x650+{x}+{y}")
        
        self.input_file = None
        self.debug_mode = True
        self.transaction_refs = {}
        self.processing = False
        self.stop_processing = False
        self.user_lei_selections = {}  # Cache for user LEI selections
        
        # Configure basic logging to prevent errors
        logging.basicConfig(level=logging.WARNING, format='%(message)s')
        
        # Define columns
        self.template_columns = [
            'Report Status', 'Transaction Reference Number', 'Venue Transaction ID', 'Submitting Entity ID',
            'Executing Entity ID', 'Investment Firm Indicator', 'Buyer ID Type', 'Buyer ID Sub Type', 'Buyer ID',
            'Buyer Country of Branch', 'Buyer First Name', 'Buyer Surname', 'Buyer DOB', 'Buyer Decision Maker ID Type',
            'Buyer Decision Maker ID Sub Type', 'Buyer Decision Maker ID', 'Buyer Decision Maker First Name',
            'Buyer Decision Maker Surname', 'Buyer Decision Maker DOB', 'Seller ID Type', 'Seller ID Sub Type',
            'Seller ID', 'Seller Country of Branch', 'Seller First Name', 'Seller Surname', 'Seller DOB',
            'Seller Decision Maker ID Sub Type', 'Seller Decision Maker ID', 'Seller Decision Maker First Name',
            'Seller Decision Maker Surname', 'Seller Decision Maker DOB', 'Order Transmission Indicator',
            'Buyer Transmitter ID', 'Seller Transmitter ID', 'Trading Date Time', 'Trading Capacity', 'Quantity',
            'Quantity Type', 'Quantity Currency', 'Derivative Notional Change', 'Price', 'Price Type', 'Price Currency',
            'Net Amount', 'Venue', 'Up-Front Payment', 'Up-Front Payment Currency', 'Complex Trade Component ID',
            'Instrument ID Type', 'Instrument ID', 'Instrument Name', 'Instrument Classification',
            'Notional Currency 1', 'Notional Currency 2', 'Notional Currency 2 Type', 'Price Multiplier',
            'UV Instrument Classification', 'Underlying Index ID', 'Underlying Index Name', 'Underlying Index Term',
            'Option Type', 'Strike Price', 'Strike Price Type', 'Strike Price Currency', 'Option Style',
            'Maturity Date', 'Expiry Date', 'Delivery Type', 'Investment Decision ID Type',
            'Investment Decision ID Sub Type', 'Investment Decision ID', 'Investment Decision Country of Branch',
            'Firm Execution ID Type', 'Firm Execution ID Sub Type', 'Firm Execution ID', 'Firm Execution Country of Branch',
            'Waiver Indicator', 'Short Selling Indicator', 'OTC Post Trade Indicator',
            'Commodity Derivative Indicator', 'SFT Indicator', 'Internal Client Identification', 'Data Category'
        ]
        
        self.create_widgets()
        

        
    def create_widgets(self):
        self.root.grid_columnconfigure(0, weight=1)
        self.root.grid_rowconfigure(0, weight=1)

        main_frame = ctk.CTkFrame(self.root, fg_color="transparent")
        main_frame.grid(row=0, column=0, sticky="nsew", padx=20, pady=20)
        main_frame.grid_columnconfigure(0, weight=1)
        main_frame.grid_rowconfigure(1, weight=1)

        # Title
        title_label = ctk.CTkLabel(main_frame, text="Trade Processor Pro", font=ctk.CTkFont(size=28, weight="bold"))
        title_label.grid(row=0, column=0, columnspan=2, pady=(0, 20), sticky="w")

        # File Selection Card
        file_card = ctk.CTkFrame(main_frame)
        file_card.grid(row=1, column=0, sticky="new", pady=(0, 20))
        file_card.grid_columnconfigure(0, weight=1)

        card_title = ctk.CTkLabel(file_card, text="Input File", font=ctk.CTkFont(size=16, weight="bold"))
        card_title.grid(row=0, column=0, columnspan=2, pady=(10, 5), padx=20, sticky="w")

        self.file_label = ctk.CTkLabel(file_card, text="No file selected", anchor="w", font=ctk.CTkFont(size=12))
        self.file_label.grid(row=1, column=0, padx=20, pady=(5, 10), sticky="ew")
        
        browse_button = ctk.CTkButton(file_card, text="Browse for Excel File", command=self.browse_file)
        browse_button.grid(row=1, column=1, padx=20, pady=(5, 10), sticky="e")

        # Processing Card
        process_card = ctk.CTkFrame(main_frame)
        process_card.grid(row=2, column=0, sticky="new", pady=(0, 20))
        process_card.grid_columnconfigure(0, weight=1)

        card_title = ctk.CTkLabel(process_card, text="Processing Controls", font=ctk.CTkFont(size=16, weight="bold"))
        card_title.grid(row=0, column=0, columnspan=2, pady=(10, 5), padx=20, sticky="w")

        self.process_button = ctk.CTkButton(process_card, text="Process and Export Trades", command=self.start_processing, height=40)
        self.process_button.grid(row=1, column=0, padx=20, pady=(10,5), sticky="ew")

        self.stop_button = ctk.CTkButton(process_card, text="Stop Processing", command=self.stop_process, state="disabled", fg_color="#D32F2F", hover_color="#E57373")
        self.stop_button.grid(row=1, column=1, padx=20, pady=(10,5), sticky="ew")

        self.progress = ctk.CTkProgressBar(process_card, mode='indeterminate')
        self.progress.grid(row=2, column=0, columnspan=2, sticky="ew", padx=20, pady=(5, 10))
        self.progress.set(0)

        # Master File Management Card
        master_card = ctk.CTkFrame(main_frame)
        master_card.grid(row=3, column=0, sticky="new")
        master_card.grid_columnconfigure((0,1,2), weight=1)

        card_title = ctk.CTkLabel(master_card, text="Master Data Management", font=ctk.CTkFont(size=16, weight="bold"))
        card_title.grid(row=0, column=0, columnspan=3, pady=(10, 5), padx=20, sticky="w")

        ctk.CTkButton(master_card, text="Edit ISIN Metadata", command=self.edit_isin_metadata).grid(row=1, column=0, padx=(20,5), pady=10, sticky="ew")
        ctk.CTkButton(master_card, text="Edit LEI Master", command=self.edit_lei_master).grid(row=1, column=1, padx=5, pady=10, sticky="ew")
        ctk.CTkButton(master_card, text="Edit Country Metadata", command=self.edit_country_metadata).grid(row=1, column=2, padx=(5,20), pady=10, sticky="ew")

        # Status Bar
        status_frame = ctk.CTkFrame(main_frame, fg_color="transparent")
        status_frame.grid(row=4, column=0, columnspan=2, sticky="ew", pady=(10, 0))
        status_frame.grid_columnconfigure(0, weight=1)

        self.status_label = ctk.CTkLabel(status_frame, text="Ready to process trades", wraplength=780, font=ctk.CTkFont(size=12), anchor="w")
        self.status_label.grid(row=0, column=0, sticky="ew", padx=5)
        
    def browse_file(self):
        self.input_file = filedialog.askopenfilename(filetypes=[("Excel files", "*.xls *.xlsx")])
        if self.input_file:
            self.file_label.configure(text=os.path.basename(self.input_file))
            self.status_label.configure(text="File selected: " + os.path.basename(self.input_file))
            logging.info(f"Selected input file: {self.input_file}")
        else:
            self.file_label.configure(text="No file selected")
            self.status_label.configure(text="No file selected")
            logging.info("No input file selected")
    
    def edit_isin_metadata(self):
        self.open_excel_file('isin_metadata.xlsx')
    
    def edit_lei_master(self):
        self.open_excel_file('LEIMaster.xlsx')
    
    def edit_country_metadata(self):
        self.open_excel_file('country_metadata.xlsx')
    
    def open_excel_file(self, filename):
        try:
            if os.path.exists(filename):
                if os.name == 'nt':  # Windows
                    os.startfile(filename)
                elif os.name == 'posix':  # macOS or Linux
                    subprocess.call(['open' if sys.platform == 'darwin' else 'xdg-open', filename])
                logging.info(f"Opened {filename} for editing")
                self.status_label.configure(text=f"Opened {filename} for editing")
            else:
                messagebox.showwarning("Warning", f"{filename} does not exist. Create it first during processing.")
                logging.warning(f"Attempted to open non-existent file: {filename}")
        except Exception as e:
            messagebox.showerror("Error", f"Failed to open {filename}: {str(e)}")
            logging.error(f"Failed to open {filename}: {str(e)}")
    
    def clean_text(self, text):
        if not isinstance(text, str):
            logging.warning(f"Non-string input for clean_text: {type(text)}")
            return ""
        text = text.strip()
        return text
    
    def load_lei_mapping(self, lei_file='LEIMaster.xlsx'):
        """Load LEI mapping from Excel file with name and client_ref"""
        try:
            if os.path.exists(lei_file):
                df_lei = pd.read_excel(lei_file)
                lei_mapping = {}
                for _, row in df_lei.iterrows():
                    client_name = str(row.get('Name', '')).strip()
                    lei_number = str(row.get('LEI number', '')).strip()
                    client_ref = str(row.get('Client Ref', '')).strip() if 'Client Ref' in df_lei.columns else None
                    if client_name and lei_number and client_name != 'nan' and lei_number != 'nan':
                        lei_mapping[client_name] = {
                            'LEI number': lei_number,
                            'Client Ref': client_ref if client_ref and client_ref != 'nan' else None
                        }
                logging.info(f"Loaded LEI mapping from {lei_file} with {len(lei_mapping)} entries")
                return lei_mapping
            else:
                logging.warning(f"LEI file '{lei_file}' not found, returning empty mapping")
                return {}
        except Exception as e:
            messagebox.showerror("Error", f"Error loading LEI mapping: {str(e)}")
            logging.error(f"Error loading LEI mapping: {str(e)}")
            return {}
    
    def get_lei_for_client(self, client_name, lei_mapping, client_ref=None, allow_popup=True):
        """Get LEI for client using exact matching only to prevent wrong LEI assignments"""
        if not client_name or not lei_mapping:
            return None
            
        # Clean client name more thoroughly
        client_name_clean = re.sub(r'\s+', ' ', str(client_name).strip())
        
        # Check cache first for previous user selections
        cache_key = f"{client_name_clean.upper()}_{client_ref or 'NO_REF'}"
        if cache_key in self.user_lei_selections:
            return self.user_lei_selections[cache_key]
        
        # Try exact match only - no fuzzy matching to prevent wrong assignments
        for lei_name, lei_data in lei_mapping.items():
            lei_name_clean = re.sub(r'\s+', ' ', str(lei_name).strip())
            if lei_name_clean.upper() == client_name_clean.upper():
                # If client_ref is available, validate it
                if client_ref and lei_data.get('Client Ref'):
                    if str(lei_data['Client Ref']).strip() == str(client_ref).strip():
                        return lei_data['LEI number']
                    else:
                        continue  # Skip this match, client_ref doesn't match
                else:
                    # No client_ref to validate, use name match
                    return lei_data['LEI number']
        
        # Return None if no exact match found (leave buyer ID blank)
        return None
    
    def ask_user_for_lei(self, client_name):
        """Ask user to provide LEI when no match is found"""
        if self.stop_processing:
            return None
            
        popup = ctk.CTkToplevel(self.root)
        popup.title(f"LEI Required for: {client_name}")
        popup.geometry("400x200")
        popup_frame = ctk.CTkFrame(popup)
        popup_frame.grid(row=0, column=0, sticky="nsew", padx=10, pady=10)
        
        ctk.CTkLabel(popup_frame, text=f"No LEI found for: {client_name}", font=ctk.CTkFont(weight="bold")).pack(pady=10)
        ctk.CTkLabel(popup_frame, text="Please enter the LEI number:").pack(pady=5)
        
        lei_entry = ctk.CTkEntry(popup_frame, width=300)
        lei_entry.pack(pady=10)
        
        result = {'lei': None, 'cancelled': False}
        
        def submit():
            lei = lei_entry.get().strip()
            if lei and len(lei) == 20:
                result['lei'] = lei
                logging.info(f"User provided LEI for '{client_name}': {lei}")
                popup.destroy()
            else:
                messagebox.showerror("Error", "LEI must be exactly 20 characters!")
        
        def skip():
            result['cancelled'] = True
            popup.destroy()
        
        def check_stop():
            if self.stop_processing:
                result['cancelled'] = True
                popup.destroy()
            else:
                popup.after(100, check_stop)
        
        button_frame = ctk.CTkFrame(popup_frame)
        button_frame.pack(pady=10)
        ctk.CTkButton(button_frame, text="Submit", command=submit).pack(side="left", padx=5)
        ctk.CTkButton(button_frame, text="Skip", command=skip).pack(side="left", padx=5)
        
        popup.transient(self.root)
        popup.protocol("WM_DELETE_WINDOW", skip)
        popup.after(100, check_stop)
        popup.lift()
        popup.attributes('-topmost', True)
        
        self.root.wait_window(popup)
        
        return result['lei'] if not result['cancelled'] else None
    
    def ask_user_to_select_lei(self, client_name, client_ref, name_matches):
        """Ask user to select LEI from matching names"""
        if self.stop_processing:
            return None
            
        popup = ctk.CTkToplevel(self.root)
        popup.title(f"Select LEI for: {client_name}")
        popup.geometry("700x400")
        popup.resizable(True, True)
        popup.grid_columnconfigure(0, weight=1)
        popup.grid_rowconfigure(0, weight=1)
        popup_frame = ctk.CTkFrame(popup)
        popup_frame.grid(row=0, column=0, sticky="nsew", padx=10, pady=10)
        popup_frame.grid_columnconfigure(0, weight=1)
        popup_frame.grid_rowconfigure(2, weight=1)
        
        ctk.CTkLabel(popup_frame, text=f"Client: {client_name}", font=ctk.CTkFont(weight="bold")).grid(row=0, column=0, pady=5, sticky="w")
        ctk.CTkLabel(popup_frame, text=f"Client Ref: {client_ref or 'N/A'}").grid(row=1, column=0, pady=5, sticky="w")
        
        result = {'lei': None, 'cancelled': False}
        
        # Create scrollable frame for options
        scroll_frame = ctk.CTkScrollableFrame(popup_frame, height=200)
        scroll_frame.grid(row=2, column=0, pady=10, padx=10, sticky="nsew")
        
        selected_var = ctk.StringVar()
        
        for i, (lei_name, lei_data) in enumerate(name_matches):
            lei_number = lei_data['LEI number']
            master_client_ref = lei_data.get('Client Ref', 'N/A')
            option_text = f"{lei_name} | LEI: {lei_number} | Ref: {master_client_ref}"
            
            radio = ctk.CTkRadioButton(scroll_frame, text=option_text, variable=selected_var, value=lei_number)
            radio.pack(anchor="w", pady=2)
            
            if i == 0:  # Select first option by default
                selected_var.set(lei_number)
        
        def submit():
            selected_lei = selected_var.get()
            if selected_lei:
                result['lei'] = selected_lei
                popup.destroy()
            else:
                messagebox.showerror("Error", "Please select an LEI option!")
        
        def skip():
            result['cancelled'] = True
            popup.destroy()
        
        def check_stop():
            if self.stop_processing:
                result['cancelled'] = True
                popup.destroy()
            else:
                popup.after(100, check_stop)
        
        button_frame = ctk.CTkFrame(popup_frame)
        button_frame.grid(row=3, column=0, pady=10, sticky="ew")
        ctk.CTkButton(button_frame, text="Select", command=submit).pack(side="left", padx=5)
        ctk.CTkButton(button_frame, text="Skip", command=skip).pack(side="left", padx=5)
        
        popup.transient(self.root)
        popup.protocol("WM_DELETE_WINDOW", skip)
        popup.after(100, check_stop)
        popup.lift()
        popup.attributes('-topmost', True)
        
        self.root.wait_window(popup)
        
        return result['lei'] if not result['cancelled'] else None
    
    def load_country_mapping(self, country_file='country_metadata.xlsx'):
        try:
            df_country = pd.read_excel(country_file)
            df_country['Country Name'] = df_country['Country Name'].astype(str).str.strip().str.upper()
            df_country['Country Code'] = df_country['Country Code'].astype(str).str.strip()
            
            valid_rows = df_country[(df_country['Country Name'] != 'nan') & (df_country['Country Name'] != '') & 
                                   (df_country['Country Code'] != 'nan') & (df_country['Country Code'] != '')]
            
            country_mapping = {row['Country Name']: row['Country Code'] for _, row in valid_rows.iterrows()}
            
            skipped = len(df_country) - len(valid_rows)
            if skipped > 0:
                logging.warning(f"Skipped {skipped} invalid rows in {country_file}")
            
            logging.info(f"Loaded country mapping from {country_file} with {len(country_mapping)} entries")
            return country_mapping
        except FileNotFoundError:
            messagebox.showerror("Error", f"'{country_file}' file not found. Country codes will not be mapped.")
            logging.error(f"Country file '{country_file}' not found")
            return {}
        except Exception as e:
            messagebox.showerror("Error", f"Error loading country mapping: {str(e)}")
            logging.error(f"Error loading country mapping: {str(e)}")
            return {}
    
    def get_country_code(self, country_name, country_mapping):
        if not country_name or not isinstance(country_name, str):
            logging.warning(f"Invalid country name provided for mapping: {country_name}")
            return None
        country_name_clean = re.sub(r'[^\w\s]', '', country_name).strip()
        country_name_upper = country_name_clean.upper()
        
        country_code = country_mapping.get(country_name_upper)
        if country_code:
            logging.debug(f"Country '{country_name}' mapped to code '{country_code}'")
            return country_code
        
        abbreviation_map = {
            'UK': 'UNITED KINGDOM',
            'USA': 'UNITED STATES',
            'UAE': 'UNITED ARAB EMIRATES',
            'CAYMAN': 'CAYMAN ISLANDS',
            'US': 'UNITED STATES',
            'U K': 'UNITED KINGDOM',
            'U S': 'UNITED STATES'
        }
        if country_name_upper in abbreviation_map:
            country_code = country_mapping.get(abbreviation_map[country_name_upper])
            if country_code:
                logging.debug(f"Country abbreviation '{country_name}' mapped to '{abbreviation_map[country_name_upper]}' with code '{country_code}'")
                return country_code
        
        choices = list(country_mapping.keys())
        if choices:
            best_match, score = process.extractOne(country_name_upper, choices)
            if score >= 80:
                country_code = country_mapping.get(best_match)
                logging.info(f"Fuzzy matched country '{country_name}' to '{best_match}' with score {score}, code '{country_code}'")
                if self.debug_mode:
                    print(f"Fuzzy matched country '{country_name}' to '{best_match}' with score {score}, code '{country_code}'")
                return country_code
        
        logging.warning(f"No country code found for '{country_name}' in country_metadata.xlsx")
        if self.debug_mode:
            print(f"No country code found for '{country_name}' in country_metadata.xlsx")
        return None
    
    def load_isin_metadata(self, isin_file='isin_metadata.xlsx'):
        try:
            if os.path.exists(isin_file):
                df_isin = pd.read_excel(isin_file)
                isin_mapping = df_isin.set_index('isin_code').to_dict(orient='index')
                logging.info(f"Loaded ISIN metadata from {isin_file} with {len(isin_mapping)} entries")
                return isin_mapping
            else:
                logging.warning(f"ISIN file '{isin_file}' not found, returning empty mapping")
                return {}
        except Exception as e:
            messagebox.showerror("Error", f"Error loading ISIN metadata: {str(e)}")
            logging.error(f"Error loading ISIN metadata: {str(e)}")
            return {}
    
    def save_isin_metadata(self, isin_mapping, isin_file='isin_metadata.xlsx'):
        try:
            df_isin = pd.DataFrame.from_dict(isin_mapping, orient='index').reset_index()
            df_isin.columns = ['isin_code', 'instrument_classification', 'maturity_date']
            df_isin.to_excel(isin_file, index=False)
            logging.info(f"ISIN metadata saved to {isin_file}")
        except Exception as e:
            messagebox.showerror("Error", f"Error saving ISIN metadata: {str(e)}")
            logging.error(f"Error saving ISIN metadata: {str(e)}")
    
    def get_isin_metadata(self, isin_code, isin_mapping, security_name):
        if isin_code in isin_mapping:
            logging.info(f"Found ISIN metadata for {isin_code} in mapping")
            return isin_mapping[isin_code]['instrument_classification'], isin_mapping[isin_code]['maturity_date']
        
        if self.stop_processing:
            return None, None
        
        popup = ctk.CTkToplevel(self.root)
        popup.title(f"Enter Metadata for ISIN: {isin_code}")
        popup.geometry("500x400")
        popup.resizable(True, True)
        popup.grid_columnconfigure(0, weight=1)
        popup.grid_rowconfigure(0, weight=1)
        popup_frame = ctk.CTkFrame(popup)
        popup_frame.grid(row=0, column=0, sticky="nsew", padx=10, pady=10)
        popup_frame.grid_columnconfigure(0, weight=1)
        
        ctk.CTkLabel(popup_frame, text=f"ISIN Code: {isin_code}").pack(pady=5)
        ctk.CTkLabel(popup_frame, text=f"Security Name: {security_name or 'N/A'}", wraplength=260).pack(pady=5)
        
        cfi_frame = ctk.CTkFrame(popup_frame)
        cfi_frame.pack(pady=5)
        ctk.CTkLabel(cfi_frame, text="Instrument Classification:").pack(side="left", pady=5)
        class_entry = ctk.CTkEntry(cfi_frame)
        class_entry.pack(side="left", pady=5, padx=5)
        
        def set_default_cfi():
            class_entry.delete(0, "end")
            class_entry.insert(0, "DBFNFR")
            logging.info(f"Set default CFI 'DBFNFR' for ISIN {isin_code}")
        
        ctk.CTkButton(cfi_frame, text="Set DBFNFR", command=set_default_cfi).pack(side="left", pady=5)
        
        ctk.CTkLabel(popup_frame, text="Maturity Date (YYYY-MM-DD, optional):").pack(pady=5)
        date_entry = ctk.CTkEntry(popup_frame)
        date_entry.pack(pady=5)
        
        result = {'classification': None, 'date': None, 'cancelled': False}
        
        def copy_isin():
            try:
                if pyperclip:
                    pyperclip.copy(isin_code)
                    logging.info(f"Copied ISIN {isin_code} to clipboard using pyperclip")
                else:
                    popup.clipboard_clear()
                    popup.clipboard_append(isin_code)
                    logging.info(f"Copied ISIN {isin_code} to clipboard using tkinter")
            except Exception as e:
                logging.error(f"Failed to copy ISIN {isin_code}: {str(e)}")
        
        def submit():
            classification = class_entry.get().strip()
            if not classification:
                messagebox.showerror("Error", "Instrument Classification cannot be blank!")
                logging.warning(f"Empty instrument classification for ISIN: {isin_code}")
                return
            maturity_date = date_entry.get().strip()
            if maturity_date:
                try:
                    date_parts = re.sub(r'[^\d]', '', maturity_date)
                    if len(date_parts) == 8:
                        formatted_date = f"{date_parts[4:]}-{date_parts[2:4]}-{date_parts[:2]}"
                        datetime.strptime(formatted_date, '%Y-%m-%d')
                        result['date'] = formatted_date
                    elif len(date_parts) == 6:
                        year = f"20{date_parts[4:]}"
                        formatted_date = f"{year}-{date_parts[2:4]}-{date_parts[:2]}"
                        datetime.strptime(formatted_date, '%Y-%m-%d')
                        result['date'] = formatted_date
                    else:
                        raise ValueError("Invalid date length")
                except ValueError:
                    messagebox.showwarning("Warning", "Invalid date format. No maturity date will be recorded.")
                    logging.warning(f"Invalid maturity date format for ISIN {isin_code}: {maturity_date}")
                    result['date'] = None
            else:
                result['date'] = None
            
            result['classification'] = classification
            isin_mapping[isin_code] = {
                'instrument_classification': classification,
                'maturity_date': result['date'] if result['date'] else None
            }
            logging.info(f"User provided metadata for ISIN {isin_code}: classification={classification}, maturity_date={result['date']}")
            popup.destroy()
        
        def on_close():
            result['cancelled'] = True
            popup.destroy()
        
        def check_stop():
            if self.stop_processing:
                result['cancelled'] = True
                popup.destroy()
            else:
                popup.after(100, check_stop)
        
        button_frame = ctk.CTkFrame(popup_frame)
        button_frame.pack(pady=10)
        ctk.CTkButton(button_frame, text="Copy ISIN", command=copy_isin).pack(side="left", padx=5)
        ctk.CTkButton(button_frame, text="Submit", command=submit).pack(side="left", padx=5)
        
        popup.transient(self.root)
        popup.protocol("WM_DELETE_WINDOW", on_close)
        
        popup.after(100, check_stop)
        popup.lift()
        popup.attributes('-topmost', True)
        
        self.root.wait_window(popup)
        
        if result['cancelled']:
            return None, None
        
        return result['classification'], result['date']
    
    def generate_random_time(self):
        """Generate random time between 08:00:00 and 18:00:00"""
        hour = random.randint(8, 17)
        minute = random.randint(0, 59)
        second = random.randint(0, 59)
        return f"{hour:02d}:{minute:02d}:{second:02d}"
    
    def parse_trade_confirmation(self, text, sheet_name, country_mapping, isin_mapping, trade_pairs):
        trade_data = {'sheet_name': sheet_name}
        
        patterns = {
            'company': r'(Posco Capital Partners PLC)',
            'client_name': r'(?i)(?:Confirmation of Trade|To|Dear|Client Name|Customer Name|Party):?\s*([\w\s&,.()-]+?)(?=\s*(?:[0-9\s,]+[A-Z]|CAYMAN ISLANDS|UNITED KINGDOM|UNITED STATES|BAHRAIN|AUSTRIA|\n|$))',
            'address_line1': r'([0-9\s,-]+?)(?:\s*,\s*[A-Za-z\s]+,|\s+[A-Z]{2,3}\s+|[A-Z0-9-]+\s*$|[A-Za-z\s]+,\s*(?:UNITED KINGDOM|UNITED STATES|CAYMAN ISLANDS|BAHRAIN|AUSTRIA))',
            'address_line2': r'(?:[0-9\s,-]+,)?\s*([A-Za-z\s]+?)(?=\s*(?:UNITED KINGDOM|UNITED STATES|CAYMAN ISLANDS|BAHRAIN|AUSTRIA|[A-Z0-9-]+\s*$))',
            'city': r'(?i)(?:[0-9\s,-]+,)?\s*([A-Za-z\s]+?)(?=\s*(?:UNITED KINGDOM|UNITED STATES|CAYMAN ISLANDS|BAHRAIN|AUSTRIA|[A-Z0-9-]+\s*$))',
            'country': r'(?i)(?:Country(?: of Branch)?:?\s*|\b)((?:UNITED KINGDOM|UNITED STATES|CAYMAN ISLANDS|BAHRAIN|AUSTRIA|[A-Z]{2,3}))(?=\s*[A-Z0-9-]+\s*$|\s*\n|$|[.,])',
            'postal_code': r'(?:UNITED KINGDOM|UNITED STATES|CAYMAN ISLANDS|BAHRAIN|AUSTRIA|[A-Z\s]+)\s*([A-Z0-9-]+)',
            'trade_type': r'We confirm our (sell to you|buy from you) as principal \((you bought|you sold)\)',
            'trading_date': r'Trade Date:?\s*(\d{2}-\d{2}-\d{4})',
            'trading_time': r'Trade Time:?\s*(\d{2}:\d{2})',
            'settlement_date': r'Settlement Date:?\s*(\d{2}-\d{2}-\d{4})',
            'transaction_reference_number': r'Our Ref:?\s*([A-Z0-9]+)',
            'client_ref': r'Client Ref:?\s*([A-Z0-9]+)',
            'security': r'(?i)Security:?\s*([\w\s.,&%/\-\(\)\d:]+?)(?=\s*(?:ISIN|Currency|Trade Date|Maturity|Coupon|\n|$))',
            'isin_code': r'ISIN Code:?\s*([A-Z0-9]{12})',
            'price_currency': r'Currency:?\s*([A-Z]{3})',
            'quantity': r'(?:Nominal Value|Quantity):?\s*([\d,.]+)',
            'price': r'Price:?\s*([\d,.]+)',
            'consideration': r'Consideration:?\s*([\d,.]+)',
            'commission': r'Commission:?\s*([\d,.]+)',
            'accrued_interest': r'Accrued Interest:?\s*([\d,.]+)',
            'net_amount': r'Net amount (due to us|payable to you)\s*:?\s*(?:[A-Z]{3}\s*)?([\d,.]+)',
            'our_settlement_account': r'Our Settlement Account:?\s*([A-Z0-9]+)',
            'client_settlement_account': r'Client Settlement Account:?\s*([A-Z0-9]+)'
        }
        
        text = self.clean_text(text)
        logging.info(f"Parsing trade confirmation for sheet: {sheet_name}")
        
        lines = text.split('\n')
        client_country = None
        potential_countries = []
        valid_countries = set(country_mapping.keys())
        
        # Country detection logic
        address_fields = []
        for key in ['address_line1', 'address_line2', 'city']:
            match = re.search(patterns[key], text, re.IGNORECASE | re.DOTALL)
            if match and match.group(1):
                address_field = match.group(1).strip()
                address_fields.append(address_field)
                logging.debug(f"Extracted {key}: {address_field}")
        
        for idx, field in enumerate(address_fields):
            terms = re.split(r'[,\s]+', field.strip())
            for term in terms:
                term_clean = re.sub(r'[^\w\s]', '', term).strip().upper()
                if term_clean in valid_countries:
                    client_country = term_clean
                    potential_countries.append((client_country, f'address_field_{idx+1}'))
                    logging.debug(f"Country found in address field {idx+1}: {client_country}")
                    break
            if client_country:
                break
        
        if not client_country:
            for i, line in enumerate(lines):
                for country in valid_countries:
                    if re.search(r'\b' + re.escape(country) + r'\b', line, re.IGNORECASE):
                        client_country = country
                        potential_countries.append((client_country, i+1))
                        logging.debug(f"Country found in line {i+1}: {client_country}")
                        break
                if client_country:
                    break
        
        if client_country:
            trade_data['country'] = self.get_country_code(client_country, country_mapping)
            if trade_data['country']:
                logging.info(f"Country extracted: {client_country} -> {trade_data['country']} for sheet {sheet_name}")
        else:
            trade_data['country'] = None
            logging.warning(f"No valid country found in sheet {sheet_name}")
        
        # Extract all patterns
        for key, pattern in patterns.items():
            if key == 'country':
                continue
            match = re.search(pattern, text, re.IGNORECASE | re.DOTALL)
            if match and match.group(1) is not None:
                value = match.group(1).strip()
                if key in ['quantity', 'price', 'consideration', 'commission', 'accrued_interest', 'net_amount']:
                    value = value.replace(',', '')
                if key == 'settlement_date':
                    try:
                        date_obj = datetime.strptime(value, '%d-%m-%Y')
                        value = date_obj.strftime('%Y-%m-%d')
                        logging.debug(f"Formatted settlement_date: {value}")
                    except ValueError:
                        value = None
                        logging.warning(f"Invalid date format for {key} in sheet {sheet_name}: {value}")
                trade_data[key] = value
                logging.debug(f"Extracted {key}: {value}")
            else:
                trade_data[key] = None
                logging.debug(f"No match for {key} in sheet {sheet_name}")
        
        # Format Trading Date Time with mandatory time component
        trade_date = trade_data.get("trading_date")
        trade_time = trade_data.get("trading_time")

        if trade_date:
            try:
               trade_date_obj = datetime.strptime(trade_date, "%d-%m-%Y")
               trade_date_formatted = trade_date_obj.strftime("%Y-%m-%d")
               
               if trade_time:
                   try:
                       time_obj = datetime.strptime(trade_time, "%H:%M")
                       final_time = time_obj.strftime("%H:%M:%S")
                   except ValueError:
                       final_time = self.generate_random_time()
               else:
                   final_time = self.generate_random_time()
               
               trade_data["trading_datetime"] = f"{trade_date_formatted} {final_time}"
               logging.debug(f"Trading Date Time set to {trade_data['trading_datetime']} for sheet {sheet_name}")
            except ValueError as e:
                logging.error(f"Invalid Trade Date format in sheet {sheet_name}: {trade_date}, error={str(e)}")
                trade_data["trading_datetime"] = None
        else:
            logging.error(f"Trade Date missing in sheet {sheet_name}")
            trade_data["trading_datetime"] = None
        
        # Get LEI for client using client_name with client_ref validation
        client_name = trade_data.get('client_name')
        client_ref = trade_data.get('client_ref')
        lei_id = None
        if client_name:
            client_name = client_name.strip()
            logging.info(f"Processing LEI for client_name: '{client_name}' in sheet {sheet_name}")
            lei_mapping = self.load_lei_mapping()
            lei_id = self.get_lei_for_client(client_name, lei_mapping, client_ref, allow_popup=True)
        else:
            logging.warning(f"No client_name extracted for sheet {sheet_name}, cannot assign LEI")
        
        uk_country_code = country_mapping.get('UNITED KINGDOM', 'GB')
        
        # LEI assignment logic - Buyer is always client, seller comes from S transaction matching
        # Buyer is always the client from B transaction (leave blank if no LEI found)
        trade_data['buyer_id'] = lei_id  # Will be None if not found
        trade_data['buyer_country_of_branch'] = trade_data.get('country') if lei_id else None
        # Seller ID will be set later from matching S transaction
        trade_data['seller_id'] = None
        trade_data['seller_country_of_branch'] = None
        
        # Get ISIN metadata first to check instrument classification
        isin_code = trade_data.get('isin_code')
        security_name = trade_data.get('security')
        if isin_code:
            instrument_classification, maturity_date = self.get_isin_metadata(isin_code, isin_mapping, security_name)
            if self.stop_processing:
                return None
            trade_data['instrument_classification'] = instrument_classification
            trade_data['maturity_date'] = maturity_date
        else:
            trade_data['instrument_classification'] = None
            trade_data['maturity_date'] = None
        
        # Calculate amounts
        consideration = float(trade_data['consideration']) if trade_data.get('consideration') and trade_data['consideration'].replace('.', '', 1).isdigit() else 0
        commission = float(trade_data['commission']) if trade_data.get('commission') and trade_data['commission'].replace('.', '', 1).isdigit() else 0
        accrued_interest = float(trade_data['accrued_interest']) if trade_data.get('accrued_interest') and trade_data['accrued_interest'].replace('.', '', 1).isdigit() else 0
        
        if commission != 0 or accrued_interest != 0:
            trade_data['total_amount'] = consideration + commission + accrued_interest
        else:
            trade_data['total_amount'] = consideration
        
        # Rule 2 (Modified): Only calculate net amount if instrument classification starts with 'D'
        instrument_classification = trade_data.get('instrument_classification')
        if instrument_classification and instrument_classification.startswith('D'):
            trade_data['net_amount'] = trade_data['total_amount']
        else:
            trade_data['net_amount'] = None  # Blank for all other classifications
        
        # Set default values
        trade_data['report_status'] = 'NEWT'
        trade_data['submitting_entity_id'] = '213800D1EI4B9WTWWD28'
        trade_data['executing_entity_id'] = '213800XQQ7EZBHYC2G17'
        trade_data['investment_firm_indicator'] = True
        trade_data['buyer_id_type'] = 'L' if trade_data.get('buyer_id') else None
        trade_data['seller_id_type'] = 'L' if trade_data.get('seller_id') else None
        trade_data['buyer_decision_maker_id_type'] = None
        trade_data['buyer_decision_maker_id'] = None
        trade_data['seller_decision_maker_id'] = None
        trade_data['order_transmission_indicator'] = False
        trade_data['buyer_transmitter_id'] = None
        trade_data['seller_transmitter_id'] = None
        trade_data['quantity_type'] = 'NominalValue'
        trade_data['price_type'] = 'MntryValAmt'
        trade_data['venue'] = 'XOFF'
        trade_data['instrument_id_type'] = 'FinInstrm.Id'
        trade_data['complex_trade_component_id'] = None
        trade_data['instrument_id'] = trade_data.get('isin_code')
        trade_data['instrument_name'] = trade_data.get('security')
        trade_data['quantity_currency'] = trade_data.get('price_currency')
        trade_data['notional_currency_1'] = trade_data.get('price_currency')
        trade_data['price_multiplier'] = '1'
        trade_data['delivery_type'] = 'CASH'
        
        # Trading Capacity determination - Rule 1: If column E equals column I or V, then AJ is DEAL
        executing_entity_id = trade_data.get('executing_entity_id')
        buyer_id = trade_data.get('buyer_id')
        seller_id = trade_data.get('seller_id')
        instrument_id = trade_data.get('instrument_id')

        if executing_entity_id and (executing_entity_id == buyer_id or executing_entity_id == seller_id):
            trade_data['trading_capacity'] = 'DEAL'
        elif instrument_id and instrument_id.startswith('E') and executing_entity_id != buyer_id and executing_entity_id != seller_id:
            trade_data['trading_capacity'] = 'AOTC'
        else:
            trade_data['trading_capacity'] = 'MTCH'
        
        # Rule 2 & 4: If DEAL, populate investment decision and firm execution fields identically
        if trade_data['trading_capacity'] == 'DEAL':
            trade_data['investment_decision_id_type'] = 'N'
            trade_data['investment_decision_id_sub_type'] = 'CCPT'
            trade_data['investment_decision_id'] = 'GB524650547'
            trade_data['investment_decision_country_of_branch'] = 'GB'
            trade_data['firm_execution_id_type'] = 'N'
            trade_data['firm_execution_id_sub_type'] = 'CCPT'
            trade_data['firm_execution_id'] = 'GB524650547'  # Always GB524650547
        else:
            trade_data['investment_decision_id_type'] = None
            trade_data['investment_decision_id_sub_type'] = None
            trade_data['investment_decision_id'] = None
            trade_data['investment_decision_country_of_branch'] = None
            trade_data['firm_execution_id_type'] = 'N'
            trade_data['firm_execution_id_sub_type'] = 'CCPT'
            trade_data['firm_execution_id'] = 'GB524650547'  # Always GB524650547
        
        trade_data['firm_execution_country_of_branch'] = uk_country_code
        
        trade_data['otc_post_trade_indicator'] = 'XFPH'
        trade_data['sft_indicator'] = 'FALSE'
        trade_data['data_category'] = ''
        
        # Store trade data in pairs for cross-referencing
        transaction_ref = trade_data.get('transaction_reference_number')
        if transaction_ref and client_ref:
            trade_pairs[transaction_ref] = {
                'client_ref': client_ref,
                'lei_id': lei_id,
                'country': trade_data.get('country')
            }
        
        logging.info(f"Completed parsing for sheet {sheet_name}")
        return trade_data
    
    def start_processing(self):
        if self.processing:
            return
        self.processing = True
        self.stop_processing = False
        self.process_button.configure(state="disabled")
        self.stop_button.configure(state="normal")
        self.progress.start()
        self.status_label.configure(text="Processing trades...")
        
        threading.Thread(target=self.process_trades, daemon=True).start()
    
    def stop_process(self):
        self.stop_processing = True
        self.progress.stop()
        self.process_button.configure(state="normal")
        self.stop_button.configure(state="disabled")
        self.processing = False
        self.status_label.configure(text="Processing stopped by user")
        logging.info("Processing stopped by user")
    
    def process_trades(self):
        if not self.input_file:
            messagebox.showerror("Error", "Please select an input Excel file.")
            self.status_label.configure(text="Error: Please select an input Excel file.")
            logging.error("Processing error: No input file selected")
            return
        
        try:
            logging.info(f"Starting trade processing for file: {self.input_file}")
            country_mapping = self.load_country_mapping()
            isin_mapping = self.load_isin_metadata()
            trade_pairs = {}
            all_trade_data = []
            
            xl = pd.ExcelFile(self.input_file)
            total_sheets = len(xl.sheet_names)
            
            for i, sheet_name in enumerate(xl.sheet_names):
                if self.stop_processing:
                    return
                
                self.root.after(0, lambda s=sheet_name, idx=i+1, total=total_sheets: 
                               self.status_label.configure(text=f"Processing sheet {idx}/{total}: {s}"))
                
                df = pd.read_excel(xl, sheet_name=sheet_name, header=None, dtype=str)
                sheet_text = '\n'.join(df.fillna('').astype(str).apply(lambda x: ' '.join(x), axis=1))
                
                if not sheet_text.strip():
                    print(f"Warning: Sheet '{sheet_name}' is empty or contains no parseable data.")
                    logging.warning(f"Skipping empty sheet {sheet_name}")
                    continue
                
                trade_data = self.parse_trade_confirmation(sheet_text, sheet_name, country_mapping, isin_mapping, trade_pairs)
                if trade_data is None:
                    return
                if any(trade_data[key] for key in trade_data if key not in ['sheet_name', 'net_amount_currency', 'net_amount_value', 'net_amount_direction']):
                    transaction_ref = trade_data.get('transaction_reference_number')
                    if transaction_ref and transaction_ref[-1] in ['B', 'S']:
                        all_trade_data.append(trade_data)
                    else:
                        print(f"No valid transaction reference in sheet '{sheet_name}'.")
                        logging.warning(f"No valid transaction reference in sheet {sheet_name}")
                else:
                    print(f"No valid trade data extracted from sheet '{sheet_name}'.")
                    self.status_label.configure(text=f"Warning: No valid trade data extracted from sheet {sheet_name}.")
                    logging.warning(f"No valid trade data extracted from sheet {sheet_name}")
            
            if self.stop_processing:
                return
            
            self.root.after(0, lambda: self.status_label.configure(text="Filtering and processing trade data..."))
            
            # Process both B and S transactions, then filter for output
            # First, create lookup for S transactions
            s_transactions = {}
            for trade_data in all_trade_data:
                transaction_ref = trade_data.get('transaction_reference_number')
                if transaction_ref and transaction_ref.endswith('S'):
                    base_ref = transaction_ref[:-1]
                    s_transactions[base_ref] = trade_data
            
            # Now process B transactions and assign seller from matching S
            filtered_trade_data = []
            for trade_data in all_trade_data:
                if self.stop_processing:
                    return
                
                transaction_ref = trade_data.get('transaction_reference_number')
                if transaction_ref and transaction_ref.endswith('B'):
                    base_ref = transaction_ref[:-1]
                    # Find matching S transaction
                    if base_ref in s_transactions:
                        s_trade = s_transactions[base_ref]
                        s_client_name = s_trade.get('client_name')
                        s_client_ref = s_trade.get('client_ref')
                        if s_client_name:
                            lei_mapping = self.load_lei_mapping()
                            seller_lei = self.get_lei_for_client(s_client_name, lei_mapping, s_client_ref, allow_popup=True)
                            trade_data['seller_id'] = seller_lei
                            trade_data['seller_country_of_branch'] = s_trade.get('country')
                            # Set seller ID type when seller ID exists
                            if seller_lei:
                                trade_data['seller_id_type'] = 'L'
                    
                    filtered_trade_data.append(trade_data)
            
            if not filtered_trade_data:
                self.root.after(0, lambda: messagebox.showerror("Error", "No valid buy trade data found in any sheets of the Excel file."))
                self.root.after(0, lambda: self.status_label.configure(text="Error: No valid buy trade data found."))
                logging.error("No valid buy trade data found in any sheets")
                self.processing = False
                self.root.after(0, lambda: self.process_button.configure(state="normal"))
                self.root.after(0, lambda: self.stop_button.configure(state="disabled"))
                self.root.after(0, lambda: self.progress.stop())
                return
            
            # Ensure unique transaction references
            seen_refs = {}
            for trade in filtered_trade_data:
                ref = trade.get('transaction_reference_number')
                if ref:
                    if ref not in seen_refs:
                        seen_refs[ref] = 0
                    else:
                        seen_refs[ref] += 1
                        trade['transaction_reference_number'] = f"{ref}{seen_refs[ref]}"
            
            if self.stop_processing:
                return
            
            self.root.after(0, lambda: self.status_label.configure(text="Saving data..."))
            
            self.save_isin_metadata(isin_mapping)
            
            logging.info(f"Processed {len(filtered_trade_data)} trades")
            
            df_new = pd.DataFrame(filtered_trade_data)
            df_new = df_new.drop(columns=['net_amount_value', 'trade_type', 'trading_date'], errors='ignore')
            
            # Column mapping
            column_mapping = {
                'report_status': 'Report Status',
                'transaction_reference_number': 'Transaction Reference Number',
                'submitting_entity_id': 'Submitting Entity ID',
                'executing_entity_id': 'Executing Entity ID',
                'investment_firm_indicator': 'Investment Firm Indicator',
                'buyer_id_type': 'Buyer ID Type',
                'buyer_id': 'Buyer ID',
                'buyer_country_of_branch': 'Buyer Country of Branch',
                'buyer_decision_maker_id_type': 'Buyer Decision Maker ID Type',
                'buyer_decision_maker_id': 'Buyer Decision Maker ID',
                'seller_id_type': 'Seller ID Type',
                'seller_id': 'Seller ID',
                'seller_country_of_branch': 'Seller Country of Branch',
                'seller_decision_maker_id': 'Seller Decision Maker ID',
                'order_transmission_indicator': 'Order Transmission Indicator',
                'buyer_transmitter_id': 'Buyer Transmitter ID',
                'seller_transmitter_id': 'Seller Transmitter ID',
                'trading_datetime': 'Trading Date Time',
                'trading_capacity': 'Trading Capacity',
                'quantity': 'Quantity',
                'quantity_type': 'Quantity Type',
                'quantity_currency': 'Quantity Currency',
                'price': 'Price',
                'price_type': 'Price Type',
                'price_currency': 'Price Currency',
                'net_amount': 'Net Amount',
                'venue': 'Venue',
                'complex_trade_component_id': 'Complex Trade Component ID',
                'instrument_id_type': 'Instrument ID Type',
                'instrument_id': 'Instrument ID',
                'instrument_name': 'Instrument Name',
                'instrument_classification': 'Instrument Classification',
                'notional_currency_1': 'Notional Currency 1',
                'price_multiplier': 'Price Multiplier',
                'maturity_date': 'Maturity Date',
                'delivery_type': 'Delivery Type',
                'investment_decision_id_type': 'Investment Decision ID Type',
                'investment_decision_id_sub_type': 'Investment Decision ID Sub Type',
                'investment_decision_id': 'Investment Decision ID',
                'investment_decision_country_of_branch': 'Investment Decision Country of Branch',
                'firm_execution_id_type': 'Firm Execution ID Type',
                'firm_execution_id_sub_type': 'Firm Execution ID Sub Type',
                'firm_execution_id': 'Firm Execution ID',
                'firm_execution_country_of_branch': 'Firm Execution Country of Branch',
                'otc_post_trade_indicator': 'OTC Post Trade Indicator',
                'sft_indicator': 'SFT Indicator',
                'data_category': 'Data Category'
            }
            df_new.rename(columns=column_mapping, inplace=True)
            
            df_new = df_new.reindex(columns=self.template_columns)
            
            # Format numeric columns
            numeric_cols = ['Quantity', 'Price', 'Consideration', 'Commission', 'Net Amount', 'Total amount', 'Accrued Interest']
            for col in numeric_cols:
                if col in df_new.columns:
                    df_new[col] = pd.to_numeric(df_new[col], errors='coerce')
                    if col in ['Quantity', 'Net Amount']:
                        # Rule 1: Replace 0.00 values with blank
                        df_new[col] = df_new[col].apply(lambda x: "" if pd.notnull(x) and x == 0 else (f"{x:,.2f}" if pd.notnull(x) else ""))
            
            # Format date columns - Trading Date Time keeps YYYY-MM-DD HH:MM:SS, Maturity Date gets YYYY-MM-DD
            if 'Maturity Date' in df_new.columns:
                df_new['Maturity Date'] = df_new['Maturity Date'].apply(
                    lambda x: x.split(' ')[0] if isinstance(x, str) and ' ' in x else x
                )
            
            if self.stop_processing:
                return
            
            timestamp = time.strftime("%Y%m%d_%H%M%S")
            default_output = f"processed_trades_{timestamp}.xlsx"
            
            def save_file():
                output_file = filedialog.asksaveasfilename(
                    defaultextension=".xlsx",
                    filetypes=[("Excel files", "*.xlsx")],
                    initialfile=default_output
                )
                
                if output_file:
                    df_new.to_excel(output_file, index=False)
                    messagebox.showinfo("Success", f"Buy trade data from {len(filtered_trade_data)} sheets processed and saved to {output_file}")
                    self.status_label.configure(text=f"Success: Processed {len(filtered_trade_data)} buy trades.")
                    logging.info(f"Processed {len(filtered_trade_data)} buy trades, saved to {output_file}")
                else:
                    messagebox.showwarning("Warning", f"No output file selected. Processing completed but no file saved.")
                    self.status_label.configure(text=f"Warning: No output file selected.")
                    logging.warning(f"No output file selected, processing completed but no file saved")
                
                self.processing = False
                self.process_button.configure(state="normal")
                self.stop_button.configure(state="disabled")
                self.progress.stop()
            
            self.root.after(0, save_file)
                
        except Exception as e:
            self.root.after(0, lambda: messagebox.showerror("Error", f"An error occurred: {str(e)}"))
            self.root.after(0, lambda: self.status_label.configure(text=f"Error: {str(e)}"))
            logging.error(f"Processing error: {str(e)}")
            self.processing = False
            self.root.after(0, lambda: self.process_button.configure(state="normal"))
            self.root.after(0, lambda: self.stop_button.configure(state="disabled"))
            self.root.after(0, lambda: self.progress.stop())

if __name__ == "__main__":
    ctk.set_appearance_mode("System")
    ctk.set_default_color_theme("blue")

    root = ctk.CTk()
    try:
        app = TradeProcessorApp(root)
        root.mainloop()
    except Exception as e:
        messagebox.showerror("Error", f"Application error: {e}")