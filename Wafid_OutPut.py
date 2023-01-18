import os
import time
from datetime import datetime
import pandas as pd
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from webdriver_manager.chrome import ChromeDriverManager
import tkinter as tk
from tkinter import filedialog
import openpyxl
from openpyxl.styles import Alignment, Font, Border, Side
import subprocess
from openpyxl.utils import get_column_letter

def save_to_excel(data, headers, output_dir):
    from openpyxl.styles import Alignment, Border, Side, Font
    from openpyxl.utils import get_column_letter

    # Generate filename with timestamp
    timestamp = datetime.now().strftime("%d-%m-%Y %H-%M-%S")
    filename = os.path.join(output_dir, f"Medical_Status_{timestamp}.xlsx")

    # Create DataFrame and save to Excel
    df = pd.DataFrame(data, columns=headers)
    df.to_excel(filename, index=False, startrow=1, header=True)

    # Open the saved workbook to apply formatting
    wb = openpyxl.load_workbook(filename)
    ws = wb.active

    # Add title with merging and styling
    title = f"Medical Status as on {datetime.now().strftime('%d-%b-%Y %H:%M:%S')}"
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    ws.cell(row=1, column=1).value = title
    ws.cell(row=1, column=1).alignment = Alignment(horizontal="center", vertical="center")
    ws.cell(row=1, column=1).font = Font(bold=True, size=14)

    # Add Sr# column
    ws.insert_cols(1)
    ws.cell(row=2, column=1, value="Sr#")
    for i, _ in enumerate(data, start=1):
        ws.cell(row=i + 2, column=1, value=i)

    # Apply borders to all cells
    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin'),
    )
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=1, max_col=ws.max_column):
        for cell in row:
            cell.border = thin_border

    # Auto-adjust column width
    for col in ws.columns:
        max_length = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            if cell.value:
                max_length = max(max_length, len(str(cell.value)))
        ws.column_dimensions[col_letter].width = max_length + 2

    # Save workbook with all formatting
    wb.save(filename)
    wb.close()

    print(f"Data successfully saved to: {filename}")
    return filename


def upload_excel_file():
    root = tk.Tk()
    root.withdraw()
    file_path = filedialog.askopenfilename(title="Select Excel file", filetypes=[("Excel files", "*.xlsx;*.xls")])
    if not file_path:
        print("No file selected. Exiting.")
        exit()
    return file_path

def download_pdf(driver, passport_no, download_dir):
    try:
        pdf_button = WebDriverWait(driver, 2).until(
            EC.element_to_be_clickable((By.XPATH, "//a[contains(@onclick, 'window.open') and contains(@class, 'primary')]"))
        )
        pdf_button.click()
        time.sleep(2)

        # Check if any PDF exists
        for file in os.listdir(download_dir):
            if file.endswith(".pdf"):
                print(f"PDF successfully downloaded for Passport No {passport_no}")
                return True

        print(f"Failed to download PDF for Passport No {passport_no}.")
    except Exception as e:
        print(f"Error downloading PDF for Passport No {passport_no}: {e}")
    return False

def setup_download_directory(base_folder):
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    download_dir = os.path.join(base_folder, f"Medical_Status_{timestamp}")
    os.makedirs(download_dir, exist_ok=True)
    return download_dir

def main():
    options = webdriver.ChromeOptions()
    input_file = upload_excel_file()
    base_folder = os.path.join(os.path.expanduser("~"), "Downloads")  # Change to "Documents" if needed.
    download_dir = setup_download_directory(base_folder)

    prefs = {"download.default_directory": download_dir, "plugins.always_open_pdf_externally": True}
    options.add_experimental_option("prefs", prefs)

    try:
        driver = webdriver.Chrome(service=Service(ChromeDriverManager().install()), options=options)
        wait = WebDriverWait(driver, 4)

        driver.get("https://wafid.com/medical-status-search/")
        data = pd.read_excel(input_file)

        # Detect relevant column names for Passport Number
        passport_column = next(
            (col for col in data.columns if col.strip().lower() in 
             {"passport no", "passport", "passport#", "pp#", "pp", "ppno", "passport number", "PASSPORT #"}), None)

        if not passport_column:
            print("Error: No valid column for Passport Number detected.")
            driver.quit()
            exit()

        results = []
        for idx, row in data.iterrows():
            passport_no = row[passport_column]

            try:
                checkbox = wait.until(EC.element_to_be_clickable((By.XPATH, '//*[@id="id_search_variant_0"]')))
                checkbox.click()

                passport_input = wait.until(EC.presence_of_element_located((By.XPATH, '//*[@id="id_passport"]')))
                passport_input.clear()
                passport_input.send_keys(passport_no)

                nationality_dropdown = wait.until(EC.presence_of_element_located((By.XPATH, '//*[@id="id_nationality"]')))
                nationality_dropdown.click()
                nationality_dropdown.find_element(By.XPATH, "//option[@value='135']").click()

                check_button = wait.until(EC.element_to_be_clickable((By.XPATH, '//*[@id="med-status-form-submit"]')))
                check_button.click()

                # Extract Data
                WebDriverWait(driver, 3).until(
                    EC.presence_of_element_located((By.XPATH, '//*[@id="name"]'))
                )
                extracted_data = {
                    "Passport No": passport_no,
                    "Name": driver.find_element(By.XPATH, '//*[@id="name"]').get_attribute("value"),
                    "Medical Center": driver.find_element(By.XPATH, '//*[@id="medical_center"]').get_attribute("value"),
                    "Medical Exam Date": driver.find_element(By.XPATH, '//*[@id="medical_examination_date"]').get_attribute("value"),
                    "Status": "No Record"
                }

                # Handle status extraction
                try:
                    status_div = driver.find_element(By.XPATH, "//div[@class='left floated']/span")
                    status_text = status_div.text.strip().upper()
                    extracted_data["Status"] = status_text

                    if "UNFIT" in status_text or "FIT" in status_text:
                        download_pdf(driver, passport_no, download_dir)

                except Exception:
                    pass

                results.append(extracted_data)
                print(f"Processed Passport No {passport_no}: {extracted_data}")

            except Exception as e:
                print(f"Error processing Passport No {passport_no}: {e}")
                results.append({
                    "Passport No": passport_no,
                    "Name": "No Record",
                    "Medical Center": "No Record",
                    "Medical Exam Date": "No Record",
                    "Status": " ",
                })

            driver.back()
            time.sleep(1)

        driver.quit()

        excel_file = save_to_excel(
            results, headers=["Passport No", "Name", "Medical Center", "Medical Exam Date", "Status"], output_dir=download_dir
        )

        print(f"Opening folder: {download_dir}")
        subprocess.Popen(f'explorer "{download_dir}"', shell=True)

    except Exception as e:
        print(f"Critical error: {e}")

if __name__ == "__main__":
    main()
