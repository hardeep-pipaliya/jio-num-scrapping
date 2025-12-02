import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import pandas as pd
import undetected_chromedriver as uc
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.common.desired_capabilities import DesiredCapabilities
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException, NoSuchElementException
import time
import threading
from selenium.webdriver.common.action_chains import ActionChains
from selenium.webdriver.common.keys import Keys
from datetime import datetime
# import warnings
import json
import tempfile
import shutil


def suppress_undetected_chromedriver_del():
    try:
        import undetected_chromedriver as uc
        del_method = uc.Chrome.__del__
        def safe_del(self):
            try:
                del_method(self)
            except Exception:
                pass
        uc.Chrome.__del__ = safe_del
    except Exception:
        pass

suppress_undetected_chromedriver_del()


class JioAutomationGUI:
    def __init__(self, root):
        self.root = root
        self.root.title("Jio Number Automation")
        self.root.geometry("800x600")
        self.root.resizable(True, True)

        self.driver = None
        self.wait = None
        self.is_running = False
        self.stop_requested = False

        self.style = ttk.Style()
        self.style.configure('TButton', font=('Arial', 10))
        self.style.configure('TLabel', font=('Arial', 10))
        self.style.configure('Treeview', font=('Arial', 10), rowheight=25)
        self.style.configure('Accent.TButton', foreground='white', background='#0078d7')
        self.style.map('Accent.TButton', background=[('active', '#106ebe')])
        self.style.configure("green.Horizontal.TProgressbar", foreground='green', background='green')

        main_frame = tk.Frame(root, padx=10, pady=10)
        main_frame.pack(fill=tk.BOTH, expand=True)

        control_frame = tk.Frame(main_frame, width=300)
        control_frame.pack(side=tk.LEFT, fill=tk.Y, padx=5)

        btn_frame = tk.Frame(control_frame)
        btn_frame.pack(pady=5)
        ttk.Button(btn_frame, text="📅 Import Data", command=self.import_data).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="📤 Export Results", command=self.export_data).pack(side=tk.LEFT, padx=5)

        # Mobile number and Request OTP in one row
        mobile_frame = tk.Frame(control_frame)
        mobile_frame.pack(pady=(10, 0), fill=tk.X)
        ttk.Label(mobile_frame, text="📱 Your Jio Mobile Number:").pack(side=tk.LEFT, padx=(0, 5))
        self.mobile_var = tk.StringVar()
        mobile_entry = ttk.Entry(mobile_frame, textvariable=self.mobile_var, width=15)
        mobile_entry.pack(side=tk.LEFT, padx=5)
        self.request_otp_btn = ttk.Button(mobile_frame, text="Request OTP", command=self.request_otp)
        self.request_otp_btn.pack(side=tk.LEFT, padx=5)

        # OTP Verification and Start Automation in one row (initially hidden)
        self.otp_start_frame = tk.Frame(control_frame)
        ttk.Label(self.otp_start_frame, text="🔑 OTP Verification:").pack(side=tk.LEFT, padx=(0, 5))
        self.otp_var = tk.StringVar()
        self.otp_entry = ttk.Entry(self.otp_start_frame, textvariable=self.otp_var, width=10)
        self.otp_entry.pack(side=tk.LEFT, padx=5)
        self.start_btn = ttk.Button(self.otp_start_frame, text="Start Automation", command=self.start_automation)
        self.start_btn.pack(side=tk.LEFT, padx=5)
        self.otp_start_frame.pack_forget()

        self.stop_btn = ttk.Button(control_frame, text="🛑 Stop", command=self.stop_automation, state=tk.DISABLED)
        self.stop_btn.pack(pady=5)

        self.status_var = tk.StringVar(value="Ready")
        ttk.Label(control_frame, textvariable=self.status_var, wraplength=280).pack(pady=5)
        self.progress = ttk.Progressbar(control_frame, orient="horizontal", length=280, mode="determinate", maximum=100)
        self.progress.configure(style="green.Horizontal.TProgressbar")
        self.progress.pack(pady=5)

        result_frame = tk.Frame(main_frame)
        result_frame.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True, padx=5)

        self.log_text = tk.Text(result_frame, height=10, state=tk.DISABLED)
        self.log_text.pack(fill=tk.BOTH, expand=True, pady=(5, 0))

        self.data = []
        self.current_index = 0

        self.root.protocol("WM_DELETE_WINDOW", self.on_closing)
        
    def on_closing(self):
        self.quit_driver()
        self.root.destroy()


    def log_message(self, message):
        self.log_text.config(state=tk.NORMAL)
        self.log_text.insert(tk.END, message + "\n")
        self.log_text.see(tk.END)
        self.log_text.config(state=tk.DISABLED)
        self.root.update()

    def update_status(self, message):
        # self.status_var.set(message)
        self.log_message(f'[{datetime.now().strftime("%H:%M:%S")}] {message}')
        self.root.update()
    
    def update_status_var(self, message):
        self.status_var.set(message)
        self.root.update()

    def import_data(self):
        if self.is_running:
            messagebox.showwarning("Warning", "Please wait until current operation completes")
            return

        filepath = filedialog.askopenfilename(filetypes=[("Excel Files", "*.xlsx"), ("CSV Files", "*.csv")])
        if not filepath:
            return

        try:
            if filepath.endswith(".csv"):
                df = pd.read_csv(filepath)
            else:
                df = pd.read_excel(filepath)

            # Normalize column names
            df.columns = [col.strip().upper().replace("MO NUMBER", "NUMBER").replace("PIN CODE", "PINCODE") 
                         for col in df.columns]

            self.data = []
            for _, row in df.iterrows():
                if 'NUMBER' in row and 'PINCODE' in row:
                    self.data.append({
                        'number': str(row['NUMBER']).strip(),
                        'pincode': str(row['PINCODE']).strip(),
                        'status': "Pending"
                    })

            if self.data:
                # self.update_table()
                self.update_status(f"Imported {len(self.data)} records")
                messagebox.showinfo("Success", f"Successfully imported {len(self.data)} records")
            else:
                messagebox.showwarning("Warning", "No valid records found in the file")

        except Exception as e:
            messagebox.showerror("Error", f"Failed to import file: {str(e)}")

    def export_data(self):
        if not self.data:
            messagebox.showwarning("Warning", "No data to export")
            return

        filepath = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel Files", "*.xlsx"), ("CSV Files", "*.csv")]
        )
        if not filepath:
            return

        try:
            df = pd.DataFrame(self.data)
            if filepath.endswith(".csv"):
                df.to_csv(filepath, index=False)
            else:
                df.to_excel(filepath, index=False)
            
            self.update_status(f"Exported results to {filepath}")
            messagebox.showinfo("Success", "Data exported successfully")
        except Exception as e:
            messagebox.showerror("Error", f"Failed to export: {str(e)}")

    def update_table(self):
        self.tree.delete(*self.tree.get_children())
        for idx, entry in enumerate(self.data):
            status = entry['status']
            status_text = {
                "Pending": "⏳ Pending",
                "Success": "✅ Success",
                "Failed": "❌ Failed",
                "Processing": "⚙ Processing"
            }.get(status, status)
            
            self.tree.insert("", tk.END, iid=str(idx), values=(
                entry['number'],
                entry['pincode'],
                status_text
            ))
        
    def initialize_driver(self):
        options = uc.ChromeOptions()
        options.add_argument("--disable-gpu")
        options.add_argument("--no-sandbox")
        options.add_argument("--disable-dev-shm-usage")
        options.add_argument("--disable-extensions")
        options.add_argument("--disable-features=VizDisplayCompositor")
        options.add_argument("--start-maximized")

         
        temp_profile = tempfile.mkdtemp()
        options.add_argument(f"--user-data-dir={temp_profile}")

        prefs = {
            "profile.default_content_setting_values.geolocation": 2
        }
        options.add_experimental_option("prefs", prefs)
        d = DesiredCapabilities.CHROME
        d['goog:loggingPrefs'] = { 'browszer':'ALL' }
        driver = uc.Chrome(
            options=options,
            headless=False,
            use_subprocess=True,
            version_main=142,
            desired_capabilities=d
        )
        return driver

    def request_otp(self):
        if self.is_running:
            messagebox.showwarning("Warning", "Operation already in progress")
            return

        mobile_number = self.mobile_var.get().strip()
        self.entered_mobile_number = mobile_number
        if len(mobile_number) != 10 or not mobile_number.isdigit():
            messagebox.showerror("Error", "Please enter a valid 10-digit Jio mobile number")
            return

        thread = threading.Thread(target=self._request_otp_thread)
        thread.start()
        
        self.otp_start_frame.pack(fill=tk.X, pady=5)
        self.otp_entry.focus_set()


    def _request_otp_thread(self):
        self.is_running = True
        self.stop_requested = False
        mobile_number = self.mobile_var.get().strip()

        try:
            self.update_status("Initializing browser...")
            self.quit_driver()
            self.driver = self.initialize_driver()
            self.wait = WebDriverWait(self.driver, 20)
            
            self.update_status("Opening Jio website...")
            self.driver.get("https://www.jio.com/selfcare/choice-number/?action=preferred-number")
            time.sleep(0.2)

            try:
                accept_btn = self.wait.until(EC.element_to_be_clickable(
                    (By.XPATH, '//button[contains(., "Accept") or contains(., "AGREE")]')))
                accept_btn.click()
                self.update_status("Accepted cookies")
                time.sleep(0.2)
            except TimeoutException:
                pass

            self.update_status("Entering mobile number...")
            mobile_input = self.wait.until(EC.visibility_of_element_located(
                (By.XPATH, '//input[contains(@placeholder, "mobile") or @type="tel"]')))
            
             
            self.simulate_typing(mobile_input, mobile_number)
            time.sleep(0.2)

            
            verify_btn = self.wait.until(EC.element_to_be_clickable(
                (By.XPATH, '//button[contains(., "Verify") or contains(., "Send OTP")]')))
            verify_btn.click()
            self.update_status("OTP request sent")

             
            self.wait.until(EC.visibility_of_element_located(
                (By.XPATH, '//input[@type="tel" and @maxlength="6"]')))
            
            self.update_status("OTP sent to your mobile. Please check and enter above")
            messagebox.showinfo("OTP Sent", "OTP has been sent to your mobile. Please enter it in the OTP field.")

        except Exception as e:
            self.update_status(f"Error: {str(e)}")
            messagebox.showerror("Error", f"Failed to request OTP: {str(e)}")
        finally:
            self.is_running = False

    def start_automation(self):
        if self.is_running:
            messagebox.showwarning("Warning", "Operation already in progress")
            return

        otp = self.otp_var.get().strip()
        if len(otp) != 6 or not otp.isdigit():
            messagebox.showerror("Error", "Please enter a valid 6-digit OTP")
            return

        if not self.data:
            messagebox.showwarning("Warning", "Please import data first")
            return

        thread = threading.Thread(target=self._automation_thread)
        thread.start()
        
    def _automation_thread(self):
        self.is_running = True
        self.stop_requested = False
        self.root.after(0, self.stop_btn.config, {'state': tk.NORMAL})
        otp = self.otp_var.get().strip()
        temp_profile = tempfile.mkdtemp()

        try:
            if not self.driver:
                self.update_status("Initializing browser...")
                options = uc.ChromeOptions()
                options.add_argument("--disable-gpu")
                options.add_argument("--no-sandbox")
                options.add_argument("--disable-dev-shm-usage")
                options.add_argument("--disable-blink-features=AutomationControlled")
                options.add_argument(f"--user-data-dir={temp_profile}")
                self.driver = uc.Chrome(options=options, headless=False)
                self.wait = WebDriverWait(self.driver, 20)
                self.driver.get("https://www.jio.com/selfcare/choice-number/?action=preferred-number")
                time.sleep(0.2)

            # Enter OTP
            self.update_status("Verifying OTP...")
            otp_input = self.wait.until(EC.visibility_of_element_located((By.XPATH, '//input[@type="tel" and @maxlength="6"]')))
            self.simulate_typing(otp_input, otp)
            verify_btn = self.wait.until(EC.element_to_be_clickable((By.XPATH, '//button[contains(., "Verify") or contains(@id, "verifyOtp")]')))
            verify_btn.click()
            self.update_status("OTP submitted. Waiting for redirection...")

            total = len(self.data)
            self.driver.execute_script("window.x_number_data = {};")
            for idx, entry in enumerate(self.data):
                if self.stop_requested:
                    self.update_status("Automation stopped by user.")
                    break

                try:
                    time.sleep(1)
                    self.wait.until(EC.presence_of_element_located((By.XPATH, '//input[@type="checkbox"]')))
                    if (idx + 1) % 20 == 0:
                        self.refresh_pg(entry, idx)
                        self.update_status("Refreshing page before processing 20th entry...")
                        
                    preferred_number = str(entry['number']).strip()
                    self.update_status(f"Checking for {preferred_number} (entry {idx + 1})")
                    success = self._fill_form_and_proceed(entry, idx)
                    time.sleep(2)

                    try:
                        result_data = self.driver.execute_script("return window.x_number_data;")
                        self.update_status(str(result_data))   
                        response_str = result_data.get(entry['number'])
                        if response_str:
                            try:
                                response_json = json.loads(response_str)
                                is_available = response_json.get('preferredNumberExists', False)
                                entry['status'] = "Available" if is_available else "Unavailable"
                            except json.JSONDecodeError:
                                entry['status'] = "Failed (Invalid JSON)"
                            # self.update_table()
                            self.driver.execute_script("window.x_number_data = {};")
                            
                    except Exception as e:
                        self.update_status(f"Error while processing results: {e}")

                   

                except Exception as e:
                    self.update_status(f"[ERROR] Entry {idx + 1}: {e}")
                    self.data[idx]['status'] = f"Failed ({str(e)})"

            self.update_status("Automation completed!")
            self.root.after(0, messagebox.showinfo, "Done", "All entries processed")
            
        except Exception as e:
            self.update_status(f"Automation failed: {str(e)}")
            self.root.after(0, messagebox.showerror, "Error", f"An error occurred: {str(e)}")
            self.stop_requested = True
                    
        finally:
            self.is_running = False
            self.root.after(0, self.stop_btn.config, {'state': tk.DISABLED})
            # self.update_table()
            if self.driver:
                try:
                    self.driver.quit()
                except:
                    pass
            self.driver = None
            try:
                shutil.rmtree(temp_profile, ignore_errors=True)
            except:
                pass
            
    def refresh_pg(self, entry, idx):
        try:
             
            dynamic_number = self.entered_mobile_number
            static_pincode = "360006"   

            self.update_status(f"Processing row {idx + 1} with number {dynamic_number}")

            checkbox = self.wait.until(EC.presence_of_element_located((By.XPATH, '//input[@type="checkbox"]')))
            self.driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", checkbox)
            self.driver.execute_script("arguments[0].click();", checkbox)
            time.sleep(0.3)
            if not self.driver.execute_script("return arguments[0].checked;", checkbox):
                raise Exception("Checkbox not selected")

            number_input = self.wait.until(EC.element_to_be_clickable((By.ID, "submitTenDigit")))
            pin_input = self.wait.until(EC.element_to_be_clickable((By.ID, "submitPincode")))

            for attempt in range(3):
                number_input.clear()
                pin_input.clear()
                self.simulate_typing(number_input, dynamic_number)
                self.simulate_typing(pin_input, static_pincode)
                time.sleep(0.2)
                
                current_number = number_input.get_attribute("value").strip()
                current_pin = pin_input.get_attribute("value").strip()
                if current_number == dynamic_number and current_pin == static_pincode:
                    break
                else:
                    self.update_status(f"Retrying form input ({attempt+1}/3)...")
                    time.sleep(0.5)

            proceed_btn = self.wait.until(EC.element_to_be_clickable((
                By.XPATH, '//*[@id="card"]/div/div/div/section/div[2]/button'
            )))
            self.driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", proceed_btn)
            time.sleep(0.3)
            self.driver.execute_script("arguments[0].click();", proceed_btn)
            self.update_status("Clicked Proceed with static data. Waiting for response...")
            time.sleep(3)

            page_source = self.driver.page_source.lower()
            if "unavailable" in page_source or "sorry" in page_source:
                self.data[idx]['status'] = "Unavailable"
                self.update_status(f"Number {dynamic_number} is unavailable.")
                try:
                    time.sleep(0.5)
                    find_another_button = self.wait.until(EC.element_to_be_clickable((
                        By.XPATH, "//*[@id='card']/div/div/div/section[3]/section/section/section/button[2]"
                    )))
                    self.driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", find_another_button)
                    self.driver.execute_script("arguments[0].click();", find_another_button)
                    self.update_status("Clicked 'Find another number'. Waiting for pop-up...")
                    time.sleep(1)
                    try_another_button = self.wait.until(EC.element_to_be_clickable((
                        By.XPATH, "//button[.//div[contains(text(),'Try another 10 digits')]]"
                    )))
                    self.driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", try_another_button)
                    self.driver.execute_script("arguments[0].click();", try_another_button)
                    self.update_status("Clicked 'Try another 10 digits'. Waiting for page redirect...")
                    time.sleep(0.5)
                    return True
                
                except Exception as e:
                    self.update_status(f"[WARNING] Could not click 'Find another number' or 'Try another 10 digits': {e}")
                    self.data[idx]['status'] = f"Failed (Navigation Error: {str(e)})"
                    return False
                
            elif "congrats" in page_source or "is reserved for you!" in page_source:
                self.data[idx]['status'] = "Available"
                self.update_status(f"Number {dynamic_number} is available and reserved.")
                self.driver.back()
                time.sleep(2)
                self.wait.until(EC.presence_of_element_located((By.XPATH, '//input[@type="checkbox"]')))
                self.update_status("Form page reloaded, continuing to next entry...")
                
                return True
            
            else:
                self.data[idx]['status'] = "Failed (Unknown Response)"
                self.update_status(f"Number {dynamic_number} response unclear.")
                return False

        except Exception as e:
            self.update_status(f"[ERROR] While processing row {idx + 1} for {dynamic_number}: {e}")
            self.data[idx]['status'] = f"Failed (Processing Error: {str(e)})"
            return False

    def _fill_form_and_proceed(self, entry, idx):
        try:
            self.update_status_var(f"Checking Number Of  - {idx + 1}/{len(self.data)}")
            if len(self.data) > 0:
                self.progress['value'] = round((idx * 100) / (len(self.data)))
                root.update_idletasks()
            
            js_code = """
           
            var xhttp = new XMLHttpRequest();
            xhttp.onreadystatechange = function() {
            if (this.readyState == 4 && this.status == 200) {
                data = JSON.parse(this.responseText);
                // Extract city and state
                city_data = data.cityStateList[0].city;
                state = data.cityStateList[0].state;
                xhr = new XMLHttpRequest();
                url = "https://www.jio.com/api/jio-numbermanagement-service/number/choicenumber/submit-details";
                // Prepare data to be sent
                data = {
                    city: city_data,
                    customerName: "Dhami Dhaval Rameshbhai",
                    pincode: """+str(entry['pincode'])+""",
                    preferredNumber: true,
                    searchNumber: """+str(entry['number'])+"""
                };
                // Open the request
                xhr.open("POST", url, false);
                // Set the request header for JSON
                xhr.setRequestHeader("Content-Type", "application/json");
                // Set up a callback to handle the response
                xhr.onreadystatechange = function () {
  if (xhr.readyState === XMLHttpRequest.DONE) {
    if (xhr.status === 200) {
        window.x_number_data["""+str(entry['number'])+"""] = xhr.responseText;
      console.log("Response:", xhr.responseText);
    } else {
      console.error("Error:", xhr.status, xhr.statusText);
    }
  }
};

// Send the request with JSON stringified data
 xhr.send(JSON.stringify(data));

}
};
xhttp.open("GET", "https://www.jio.com/api/jio-numbermanagement-service/number/choicenumber/get-area/"""+str(entry['pincode'])+"""", false);
return xhttp.send();
                """
            
            abc = self.driver.execute_script(js_code)
        except Exception as e:
            self.update_status(f"[ERROR] While filling form row {idx + 1}: {str(e)}")
            entry['status'] = f"Failed (Form Error: {str(e)})"
            return False

    def stop_automation(self):
        self.stop_requested = True
        self.update_status("Stopping after current item...")
        self.stop_btn.config(state=tk.DISABLED)

    def simulate_typing(self, element, text, delay=0.1):
        element.clear()
        for char in text:
            element.send_keys(char)
            time.sleep(delay)

    def simulate_click(self, element):
        action = ActionChains(self.driver)
        action.move_to_element(element).pause(0.2).click().perform()

    def quit_driver(self):
        try:
            if self.driver:
                self.driver.quit()
                self.driver = None
                self.wait = None
                self.update_status("Browser closed")
        except Exception as e:
            self.update_status(f"Error closing browser: {e}")

if __name__ == "__main__":
    root = tk.Tk()
    app = JioAutomationGUI(root)
    root.mainloop()
