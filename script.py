import tkinter as tk
from tkinter import messagebox, Scrollbar, filedialog
from tkinter import ttk
from playwright.sync_api import sync_playwright
from dataclasses import dataclass, asdict, field
import pandas as pd
import os
import re
import threading
import requests
import platform
import random
import string
from datetime import datetime
import uuid 
import time
import json
import base64
import openpyxl 
import subprocess
import logging

# Configure logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s'
)
logger = logging.getLogger(__name__)

# Constants for the API URLs
ADMIN_SERVER_URL = "https://newmarketing.mediatechtemple.com/_api/userapi/get-api/"
DATA_SEND_URL = "https://newmarketing.mediatechtemple.com/_api/userapi/get-api/"

decoded_config_data = None  # Declare a global variable outside the class
business_list = None

class LicenseManager:
    def __init__(self):
        self.mac_address = self.get_mac_address()  # Get the machine's unique identifier (MAC Address)

    def get_mac_address(self):
        """Retrieve the MAC address of the machine."""
        mac = hex(uuid.getnode()).replace('0x', '').upper()
        return ':'.join(mac[i:i + 2] for i in range(0, 12, 2))

            
    def read_config_file(self):
        """Reads and decodes the Base64-encoded config.txt file and returns its contents as a dictionary."""
        global decoded_config_data  # Access the global variable

        config_file_path = os.path.join(os.getcwd(), 'config.txt')
        
        try:
            with open(config_file_path, "r") as file:
                # Read the Base64-encoded content
                encoded_config_data = file.read().strip()

            # Decode the Base64 content
            decoded_config_data = base64.b64decode(encoded_config_data).decode('utf-8')

            # Parse the decoded data into a dictionary
            config_dict = {}
            for line in decoded_config_data.splitlines():
                if "=" in line:  # Only process lines with key=value format
                    key, value = line.split("=", 1)  # Split only on the first '='
                    key = key.strip()
                    value = value.strip()
                    if key not in ['dummy_key', 'dummy_value']:  # Skip dummy data
                        config_dict[key] = value

            return config_dict

        except FileNotFoundError:
            print("Config file not found.")
            return None
        except base64.binascii.Error:
            print("Error decoding the Base64 config file. Please check the file format.")
            return None
        except Exception as e:
            print(f"Unexpected error reading config file: {e}")
            return None

    def validate_license(self, user_license_key):
        """Validates the license key by sending it to the server."""
        url = ADMIN_SERVER_URL
        
        headers = {
            "Accept": "application/json",
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/87.0.4280.88 Safari/537.36"
        }
        
        # Simulate sending a license key and mac_address
        data = {
            "license_key": user_license_key,
            "mac_address": self.mac_address,
            "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S")  # Current timestamp
        }
        
        try:
            # Send a POST request to validate the license key
            response = requests.post(url, json=data, headers=headers)
            print(f"Response Text: {response.text}")
            if response.status_code == 200:
                response_json = response.json()
                if response_json.get("status") == "success":
                    return response_json
                else:
                    return {"error": response_json["message"]}
            else:
                return {"error": f"Failed to validate license. Status code: {response.status_code}"}
        except requests.exceptions.RequestException as e:
            print(f"Error connecting to the API: {e}")
            return {"error": str(e)} 

    def send_machine_data(self, license_key):
        """Sends machine data (mac address, license key, timestamp) to the admin's portal."""
        current_datetime = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        data_payload = {
            "mac_address": self.mac_address,
            "license_key": license_key,  # Include license key in the payload
            "timestamp": current_datetime
        }
        
        headers = {
            "Accept": "application/json",
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/87.0.4280.88 Safari/537.36"
        }

        try: 
            response = requests.post(DATA_SEND_URL, json=data_payload, headers=headers)
            if response.status_code == 200:
                print("Machine data sent successfully.")
            else:
                print(f"Failed to send data. Status Code: {response.status_code}\n{response.text}")
        except requests.exceptions.RequestException as e:
            print(f"Error sending machine data: {e}")

    def write_config_file(self, auth_token, license_key, remaining_days, user_type):
        """Writes registration details to config.txt, updates `remain_days` based on time, and overwrites the file."""
        config_file_path = os.path.join(os.getcwd(), 'config.txt')

        try:
            # Check if the config file already exists
            if os.path.exists(config_file_path):
                # Decode and read existing data to retrieve the last write time and remaining days
                with open(config_file_path, 'r') as f:
                    encoded_content = f.read()
                    decoded_content = base64.b64decode(encoded_content).decode('utf-8')

                # Parse the existing config data
                lines = decoded_content.splitlines()
                last_write_time = None
                for line in lines:
                    if line.startswith("last_write_time="):
                        last_write_time = datetime.strptime(line.split('=')[1], '%Y-%m-%d %H:%M:%S')
                    elif line.startswith("remaining_days="):
                        remaining_days = int(line.split('=')[1])

                if last_write_time:
                    # Calculate elapsed time and reduce remaining days
                    elapsed_days = (datetime.now() - last_write_time).days
                    remaining_days = max(0, int(remaining_days) - elapsed_days)

            # Stop if remain_days is already zero
            remaining_days = int(remaining_days)
            if remaining_days <= 0:
                print("No remaining days left. Config file will not be updated.")
                return

            # Prepare the data to be written to the config file
            config_data = f"Registration_number={self.mac_address}\n"
            config_data += f"auth_token={auth_token}\n"
            config_data += f"license_key={license_key}\n"
            config_data += f"remaining_days={remaining_days}\n"
            config_data += f"user_type={user_type}\n"
            config_data += f"last_write_time={datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n"

            # Adding dummy data as placeholders
            for _ in range(10):
                dummy_key = ''.join(random.choices(string.ascii_letters + string.digits, k=100))
                dummy_value = ''.join(random.choices(string.ascii_letters + string.digits, k=116))
                config_data += f"{dummy_key}={dummy_value}\n"

            # Encode the config data in Base64
            encoded_config_data = base64.b64encode(config_data.encode('utf-8')).decode('utf-8')

            # Write the encoded content to the config file
            with open(config_file_path, 'w') as f:
                f.write(encoded_config_data)

            # Change the file to read-only
            os.chmod(config_file_path, 0o444)

            print(f"Config file successfully written and encoded in Base64 at {config_file_path}")

        except Exception as e:
            print(f"Error writing config file: {e}")
        except OSError as e:
            print(f"Error with file system (permission issue?): {e}")

class RegistrationApp:
    def __init__(self, license_manager, on_registration_complete):
        self.license_manager = license_manager
        self.on_registration_complete = on_registration_complete
        self.start_time = datetime.now()
        self.root = None

        if self.config_file_exists():
            if self.validate_existing_config():
                self.on_registration_complete()
            else:
                print("License validation failed. Please register again.")
                self.initialize_gui()
        else:
            self.initialize_gui()

    def config_file_exists(self):
        """Checks if the configuration file exists."""
        config_file_path = os.path.join(os.getcwd(), 'config.txt')
        return os.path.isfile(config_file_path)

    def validate_existing_config(self):
        """Validates the existing configuration file."""
        config_dict = self.license_manager.read_config_file()
        if config_dict:
            # Check if we have valid license data in config
            if all(key in config_dict for key in ['license_key', 'remaining_days', 'auth_token']):
                # Check if there are remaining days
                try:
                    remaining_days = int(config_dict.get('remaining_days', 0))
                    if remaining_days > 0:
                        return True
                except ValueError:
                    return False
        return False

    def initialize_gui(self):
        """Initializes the registration GUI."""
        self.root = tk.Tk()
        self.root.title("REGISTER YOURSELF!")
        self.root.geometry("450x300")
        self.root.resizable(0, 0)

        # License key label and entry box
        self.license_key_label = tk.Label(self.root, text="Enter License Key:", font=("Helvetica", 14))
        self.license_key_label.grid(row=0, column=0, padx=10, pady=(30, 10))

        self.license_key_entry = tk.Entry(self.root, font=('Helvetica', 16), width=30)
        self.license_key_entry.grid(row=1, column=0, padx=40, pady=(0, 30))

        # Submit button
        self.submit_button = tk.Button(self.root, text="Submit", bg='blue', fg='white', font=('Arial', 14), command=self.submit_form)
        self.submit_button.grid(row=2, column=0, padx=10, pady=20)

    def submit_form(self):
        """Handles form submission."""
        user_license_key = self.license_key_entry.get().strip()

        if not user_license_key:
            messagebox.showerror("Error", "Please enter a valid License Key.")
            return

        try:
            response_json = self.license_manager.validate_license(user_license_key)
            if "error" in response_json:
                messagebox.showerror("Error", response_json["error"])
            else:
                self.handle_response(response_json, user_license_key)
        except Exception as e:
            messagebox.showerror("Error", str(e))

    def handle_response(self, response_json, user_license_key):
        """Handles the server response."""
        if "error" in response_json:
            messagebox.showerror("Error", f"Server returned an error: {response_json['error']}")
            return

        if response_json.get('status') == "success" and 'data' in response_json:
            user_data = response_json['data'][0]
            license_key = user_data['license_key']
            remaining_days = user_data['remaining_days']
            user_type = user_data['user_type']

            if license_key.strip() != user_license_key.strip():
                messagebox.showerror("Error", "License Key does not match. Registration failed.")
                return

            messagebox.showinfo("Registration Successful", "License Key validated successfully!")
            self.license_manager.send_machine_data(license_key)
            self.license_manager.write_config_file(
                auth_token=response_json.get("auth_token"),
                license_key=license_key,
                remaining_days=remaining_days,
                user_type=user_type
            )
            self.root.destroy()
        else:
            messagebox.showerror("Error", "Invalid response from server.")

    def run(self):
        """Starts the registration GUI."""
        if hasattr(self, 'root') and self.root:
            self.root.mainloop()

@dataclass
class Business:
    dealer_name: str = None
    dealer_address: str = None
    dealer_phone: str = None
    dealer_website: str = None
    dealer_status: str = None
    dealer_reviews: str = None
    dealer_review_avg: str = None
    latitude: float = None
    longitude: float = None
    location: str = None
    keyword: str = None

@dataclass
class BusinessList:
    business_list: list[Business] = field(default_factory=list)

    def dataframe(self):
        df = pd.json_normalize((asdict(business) for business in self.business_list), sep="_")
        column_order = ['location', 'keyword'] + [col for col in df.columns if col not in ['location', 'keyword']]
        return df.reindex(columns=column_order)

    def save_to_excel(self, filename):
        self.dataframe().to_excel(filename, index=False)

def extract_coordinates_from_url(url: str) -> tuple:
    """Helper function to extract latitude and longitude from the URL."""
    try:
        coordinates_part = url.split('/@')[1].split('/')[0]
        latitude, longitude, _ = coordinates_part.split(',')
        return float(latitude), float(longitude)
    except Exception as e:
        print(f"Error extracting coordinates from URL: {url}. Error: {e}")
        return None, None

def extract_phone_number(text: list) -> str:
    """Uses regex to extract a phone number from the provided text."""
    phone_pattern = r"^\+?\d{1,3}[\s\-]?\(?\d{1,4}\)?[\s\-]?\d{1,4}[\s\-]?\d{1,4}[\s\-]?\d{1,4}$"
    phone_number = ""
    
    for line in text:
        match = re.search(phone_pattern, line)
        if match:
            phone_number = match.group(0)
            break
    return phone_number if phone_number else "N/A"

def extract_website_from_address(address_text: list) -> str:
    """Extracts a website URL from the dealer address using regex."""
    url_pattern = r"(?:https?://)?(?:www\.)?[a-zA-Z0-9-]+\.(com|net|org|in)(?:/[^\s]*)?"
    website_url = "N/A"
    
    for line in address_text:
        match = re.search(url_pattern, line)   
        if match:
            website_url = match.group(0)
            break
    return website_url

def extract_dealer_info(search_query, location, keyword, update_status, update_table, stop_event, business_list):
    update_status("Extracting data...")
    headless_mode = True  # Start with headless mode
    captcha_detected = False
    cookies = None
    session_data = None
    successful_searches = 0  # Counter for successful searches
    consecutive_failures = 0  # Counter for failures

    def create_browser_context(playwright, is_headless):
        browser = playwright.chromium.launch(
            headless=is_headless,
            args=[
                '--disable-blink-features=AutomationControlled',
                '--disable-infobars',
                '--start-maximized',
                '--no-sandbox',
                '--disable-setuid-sandbox',
                '--disable-notifications',
                '--disable-popup-blocking',
                '--window-size=1920,1080',
                '--disable-gpu',
                # Stealth mode args
                '--disable-features=IsolateOrigins,site-per-process',
                '--disable-site-isolation-trials',
                '--disable-web-security',
                '--disable-features=IsolateOrigins',
                '--disable-site-isolation-trials'
            ]
        )

        context = browser.new_context(
            viewport={'width': 1920, 'height': 1080},
            user_agent='Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/121.0.0.0 Safari/537.36',
            locale='en-US',
            timezone_id='America/New_York',
            geolocation={'latitude': 40.7128, 'longitude': -74.0060},
            permissions=['geolocation']
        )

        # Stealth mode script
        context.add_init_script("""
        Object.defineProperty(navigator, 'webdriver', {
            get: () => false,
        });
        Object.defineProperty(navigator, 'plugins', {
            get: () => [1, 2, 3, 4, 5],
        });
        window.chrome = {
            runtime: {},
        };
        """)

        return browser, context

    while True:
        try:
            with sync_playwright() as p:
                update_status(f"Starting browser in {'headless' if headless_mode else 'visible'} mode...")
                
                browser, context = create_browser_context(p, headless_mode)
                
                if cookies:
                    context.add_cookies(cookies)
                
                page = context.new_page()
                
                # Set up request interception
                page.route("**/*", lambda route: route.continue_() if route.request.resource_type == "document" else route.continue_())
                
                # Navigate to Google Maps
                update_status("Loading Google Maps...")
                response = page.goto("https://www.google.com/maps", wait_until='networkidle', timeout=60000)
                
                if not response.ok:
                    print(f"Failed to load page: {response.status}")
                    if headless_mode:
                        headless_mode = False
                        consecutive_failures += 1
                        continue
                
                # Wait for the page to be fully loaded
                page.wait_for_load_state('domcontentloaded')
                page.wait_for_load_state('networkidle')
                
                # Try to find the search box
                update_status("Looking for search box...")
                search_box = page.locator('xpath=//input[@id="searchboxinput"]')
                
                try:
                    search_box.wait_for(state='visible', timeout=10000)
                except Exception as e:
                    print(f"Search box not found in headless mode: {e}")
                    if headless_mode:
                        headless_mode = False
                        consecutive_failures += 1
                        cookies = context.cookies()
                        browser.close()
                        continue
                
                # Perform the search
                update_status(f"Searching for: {search_query}")
                search_box.click()
                search_box.fill(search_query)
                page.wait_for_timeout(1000)
                page.keyboard.press("Enter")
                
                # Wait for results
                page.wait_for_load_state('networkidle')
                page.wait_for_timeout(3000)

                # Check for CAPTCHA
                if page.locator("text='I\'m not a robot'").count() > 0 or page.locator('iframe[title*="reCAPTCHA"]').count() > 0:
                    if headless_mode:
                        update_status("⚠️ CAPTCHA detected! Switching to visible mode...")
                        headless_mode = False
                        consecutive_failures += 1
                        cookies = context.cookies()
                        browser.close()
                        continue
                    else:
                        update_status("Please solve the CAPTCHA manually...")
                        page.wait_for_timeout(120000)  # 2 minutes timeout
                        
                        if not page.locator("text='I\'m not a robot'").count() > 0 and not page.locator('iframe[title*="reCAPTCHA"]').count() > 0:
                            update_status("✅ CAPTCHA solved!")
                            cookies = context.cookies()
                            successful_searches += 1
                            consecutive_failures = 0  # Reset failure counter

                # Process search results
                processed_dealers = set()
                while True:
                    if stop_event.is_set():
                        update_status("Data extraction stopped by user.")
                        break

                    listings = page.locator('xpath=//a[@class="hfpxzc"]').all()
                    current_listing_count = len(listings)

                    print(f"Found {current_listing_count} dealers so far...")

                    for dealer in listings:
                        if stop_event.is_set():
                            update_status("Data extraction stopped by user.")
                            break
                        try:
                            dealer_url = dealer.get_attribute('href')
                            if dealer_url in processed_dealers:
                                continue
                            processed_dealers.add(dealer_url)

                            dealer.scroll_into_view_if_needed()
                            dealer.click(force=True)

                            page.wait_for_timeout(5000)
                            page.wait_for_selector('xpath=//h1[@class="DUwDvf lfPIob"]', timeout=5000)

                            business = Business()
                            business.dealer_name = page.locator('xpath=//h1[@class="DUwDvf lfPIob"]').first.inner_text() if page.locator('xpath=//h1[@class="DUwDvf lfPIob"]').count() > 0 else "N/A"
                            
                            address_text = page.locator('xpath=//div[@class="rogA2c "]').all_text_contents()
                            business.dealer_address = address_text[0] if address_text else "N/A"
                            business.dealer_phone = extract_phone_number(address_text)
                            business.dealer_status = page.locator('xpath=//span[@class="ZDu9vd"]').inner_text() if page.locator('xpath=//span[@class="ZDu9vd"]').count() > 0 else "N/A"
                            business.dealer_website = extract_website_from_address(address_text)
                            business.dealer_reviews = page.locator('xpath=//button[@class="HHrUdb fontTitleSmall rqjGif"]').inner_text() if page.locator('xpath=//button[@class="HHrUdb fontTitleSmall rqjGif"]').count() > 0 else "N/A"
                            business.dealer_review_avg = page.locator('xpath=//div[@class="fontDisplayLarge"]').inner_text() if page.locator('xpath=//div[@class="fontDisplayLarge"]').count() > 0 else "N/A"
                            business.latitude, business.longitude = extract_coordinates_from_url(page.url)

                            # Tag the business with location and keyword
                            business.location = location
                            business.keyword = keyword

                            business_list.business_list.append(business)

                            # Update the table with extracted data
                            update_table(business)

                        except Exception as e:
                            print(f"Error extracting details for a dealer: {e}")
                            # Check if error is due to CAPTCHA
                            if "recaptcha" in str(e).lower() or "captcha" in str(e).lower():
                                captcha_detected = True
                                headless_mode = False
                                # Store cookies before closing
                                cookies = context.cookies()
                                browser.close()
                                update_status("⚠️ CAPTCHA detected during extraction! Switching to visible mode...")
                                break

                    page.mouse.wheel(0, 10000)
                    page.wait_for_timeout(5000)

                    new_listings = page.locator('xpath=//a[@class="hfpxzc"]').all()
                    new_listing_count = len(new_listings)

                    if new_listing_count == current_listing_count:
                        print("No new dealers found after scrolling. Stopping...")
                        break

                # After successful processing of some dealers
                successful_searches += 1
                consecutive_failures = 0  # Reset failure counter

                # Try switching back to headless mode if conditions are met
                if not headless_mode and successful_searches >= 3 and consecutive_failures == 0:
                    update_status("Attempting to switch back to headless mode...")
                    headless_mode = True
                    cookies = context.cookies()
                    browser.close()
                    break  # Break the inner loop to restart with headless mode

                # Check if we should try switching back to headless mode
                if not headless_mode and successful_searches >= 3 and consecutive_failures == 0:
                    update_status("Attempting to switch back to headless mode after successful operations...")
                    headless_mode = True
                    successful_searches = 0  # Reset counter

        except Exception as e:
            print(f"Error during extraction: {e}")
            if headless_mode:
                print("Switching to non-headless mode due to error...")
                headless_mode = False
                consecutive_failures += 1
                if 'browser' in locals():
                    browser.close()
                continue
            else:
                consecutive_failures += 1
                update_status(f"Error: {str(e)}")
                if consecutive_failures >= 3:
                    break  # Stop if too many consecutive failures

        # Check if we should try switching back to headless mode
        if not headless_mode and successful_searches >= 3 and consecutive_failures == 0:
            update_status("Attempting to switch back to headless mode after successful operations...")
            headless_mode = True
            successful_searches = 0  # Reset counter

    update_status("✅ Data extraction complete.")

def get_user_input_gui():
    global decoded_config_data  # Access the global variable
    global business_list
    business_list = BusinessList()
    stop_event = threading.Event()

    def submit_action():
        # Reset the stop event
        stop_event.clear()

        # Get values from all entry fields
        state = state_entry.get().strip()
        cities = city_entry.get().split(',')
        keywords = keyword_entry.get().split(',')

        # Strip any extra spaces
        cities = [city.strip() for city in cities]
        keywords = [keyword.strip() for keyword in keywords]

        def search_for_all():
            for city in cities:
                for keyword in keywords:
                    if stop_event.is_set():
                        update_status("Extraction stopped by user.")
                        return

                    # Create search query including state if provided
                    if state:
                        search_query = f"{keyword} in {city}, {state}"
                    else:
                        search_query = f"{keyword} in {city}"
                        
                    print(f"Searching for {search_query}...")
                    update_status(f"Searching for {search_query}...")

                    # Start the search
                    extract_dealer_info(
                        search_query, city, keyword, update_status, update_table, stop_event, business_list
                    )

                    time.sleep(2)

            update_status("All searches completed.")

        threading.Thread(target=search_for_all).start()

    def stop_action():
        stop_event.set()  # Set the stop event to signal stopping the process
        update_status("Stopping extraction...")  # Update status in the GUI

    def update_row_counter():
        """Update the row counter label with current number of items in tree"""
        total_rows = len(tree.get_children())
        row_counter_label.config(text=f"Total Rows: {total_rows}")    

    def download_action():
        """Handle the download action for the Excel file."""
        if not business_list.business_list:
            messagebox.showerror("Error", "No data available to download. Please run the extraction first.")
            return

        # Prepare the filename based on user input
        filename = f"google_maps_data_{state_entry.get().replace(' ', '_')}_{city_entry.get().replace(' ', '_')}_{keyword_entry.get().replace(' ', '_')}.xlsx"
        file_path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel files", "*.xlsx")], initialfile=filename)
        
        if file_path:
            business_list.save_to_excel(file_path)
            messagebox.showinfo("Success", f"File saved to: {file_path}")

    def clear_results():
        """Clear the search results and sidebar information."""
        business_list.business_list.clear()  # Clear the business list
        tree.delete(*tree.get_children())  # Clear the Treeview
        update_status("Search results cleared.")
        update_row_counter()  # Update row counter after clearing

    def update_status(status):
        status_label.config(text=status.capitalize())  # Capitalize first letter

    def update_table(business: Business):
        """Updates the Treeview with new business data."""
        tree.insert('', 'end', values=(
            business.dealer_name,
            business.dealer_address,
            business.dealer_phone,
            business.dealer_website,
            business.dealer_status.capitalize(),
            business.dealer_reviews,
            business.dealer_review_avg
        ))

        # Update row counter and status
        update_row_counter()
    def update_table(business: Business):
        """Updates the Treeview with new business data."""
        tree.insert('', 'end', values=(
            business.dealer_name,
            business.dealer_address,
            business.dealer_phone,
            business.dealer_website,
            business.dealer_status.capitalize(),
            business.dealer_reviews,
            business.dealer_review_avg
        ))

        # Update row counter and status
        update_row_counter()
        # Update row counter and status
        total_rows = len(tree.get_children())
        row_counter_label.config(text=f"Total Rows: {total_rows}")
        status_label.config(text=f"Status: {len(business_list.business_list)} results found.".capitalize())

    # GUI setup
    main_window = tk.Tk()
    main_window.title("Google Maps Data Extractor (Version : 1.10.4)")
    main_window.geometry("800x600")

    # Center Frame
    center_frame = tk.Frame(main_window)
    center_frame.pack(pady=10)

    # Input fields
    state_label = tk.Label(center_frame, text="State:", font=('Helvetica', 12))
    state_label.grid(row=0, column=0, padx=10)
    state_entry = tk.Entry(center_frame, font=('Helvetica', 12))
    state_entry.grid(row=0, column=1, padx=10)

    city_label = tk.Label(center_frame, text="City:", font=('Helvetica', 12))
    city_label.grid(row=1, column=0, padx=10)
    city_entry = tk.Entry(center_frame, font=('Helvetica', 12))
    city_entry.grid(row=1, column=1, padx=10)

    keyword_label = tk.Label(center_frame, text="Keyword:", font=('Helvetica', 12))
    keyword_label.grid(row=2, column=0, padx=10)
    keyword_entry = tk.Entry(center_frame, font=('Helvetica', 12))
    keyword_entry.grid(row=2, column=1, padx=10)

    # Setup for buttons in a horizontal arrangement
    button_frame = tk.Frame(center_frame)
    button_frame.grid(row=3, column=0, columnspan=2, pady=(10, 0))

    submit_button = tk.Button(button_frame, text="Search", font=('Helvetica', 14, 'bold'), bg='#4CAF50', fg='white', command=submit_action)
    submit_button.pack(side='left', padx=5)

    stop_button = tk.Button(button_frame, text="Stop", font=('Helvetica', 14, 'bold'), bg='#f44336', fg='white', command=stop_action)
    stop_button.pack(side='left', padx=5)

    download_button = tk.Button(button_frame, text="Download", font=('Helvetica', 14, 'bold'), bg='#2196F3', fg='white', command=download_action)
    download_button.pack(side='left', padx=5)

    clear_button = tk.Button(button_frame, text="Clear Results", font=('Helvetica', 14, 'bold'), bg='#FF9800', fg='white', command=clear_results)
    clear_button.pack(side='left', padx=5)

    # Status Label
    # Status Label and Row Counter Frame
    status_frame = tk.Frame(center_frame)
    status_frame.grid(row=4, column=0, columnspan=2, pady=5)

    status_label = tk.Label(status_frame, text="Status: Ready", font=('Helvetica', 12, 'bold'))
    status_label.pack(side='left', padx=10)

    row_counter_label = tk.Label(status_frame, text="Total Rows: 0", font=('Helvetica', 12, 'bold'))
    row_counter_label.pack(side='right', padx=10)

    # Treeview for results
    # Create frame for treeview and scrollbars
    tree_frame = tk.Frame(main_window)
    tree_frame.pack(expand=True, fill='both', padx=10, pady=5)

    # Treeview for results
    columns = ("Dealer Name", "Address", "Phone", "Website", "Status", "Reviews", "Avg Review")
    tree = ttk.Treeview(tree_frame, columns=columns, show='headings', height=20)

    # Configure column widths
    column_widths = {
        "Dealer Name": 200,
        "Address": 300,
        "Phone": 150,
        "Website": 200,
        "Status": 100,
        "Reviews": 100,
        "Avg Review": 100
    }

    # Configure the style
    style = ttk.Style()
    style.configure("Treeview.Heading", font=('Helvetica', 12, 'bold'))
    style.configure("Treeview", font=('Helvetica', 11))
    
    for col in columns:
        tree.heading(col, text=col, anchor='center')
        tree.column(col, width=column_widths[col], anchor="w", stretch=True)

    # Create scrollbars
    vsb = ttk.Scrollbar(tree_frame, orient="vertical", command=tree.yview)
    hsb = ttk.Scrollbar(tree_frame, orient="horizontal", command=tree.xview)
    tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

    # Grid layout
    tree.grid(row=0, column=0, sticky='nsew')
    vsb.grid(row=0, column=1, sticky='ns')
    hsb.grid(row=1, column=0, sticky='ew')

    # Configure grid weights
    tree_frame.grid_rowconfigure(0, weight=1)
    tree_frame.grid_columnconfigure(0, weight=1)

    main_window.mainloop()

def main():
    # License Manager setup
    license_manager = LicenseManager()

    def on_registration_complete():
        # Create the main window for Google Maps extraction
        get_user_input_gui()

    # Run the Registration app
    registration_app = RegistrationApp(license_manager, on_registration_complete)
    registration_app.run()

if __name__ == "__main__":
    license_manager = LicenseManager()
    config = license_manager.read_config_file()
    print("Global decoded_config_data:", decoded_config_data)
    main()
