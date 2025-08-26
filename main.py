# -*- coding: utf-8 -*-
"""
Receipt Reading and Excel Conversion Application
This application reads receipts in PDF and image formats using Gemini AI and converts them to Excel.

Required libraries:
pip install tkinter pillow pandas openpyxl google-generativeai pymupdf

To create an EXE with PyInstaller:
pip install pyinstaller
pyinstaller --onefile --windowed main.py
"""
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import pandas as pd
import json
import os
from PIL import Image
import fitz  # PyMuPDF
import google.generativeai as genai
from io import BytesIO
import threading
import openpyxl


class ReceiptReaderApp:
    def __init__(self):
        self.root = tk.Tk()
        self.root.title("Receipt Reader and Excel Converter")
        self.root.geometry("600x500")
        self.root.resizable(True, True)

        # Enter your API Key here (can also be taken from an environment variable for security)
        self.api_key = ""
        # Alternatively, from an environment variable: os.getenv("GEMINI_API_KEY")

        self.selected_files = []
        self.processing_results = []

        self.create_interface()

    def create_interface(self):
        """Creates the user interface with a modern, dark theme"""

        # Root background dark gray
        self.root.configure(bg="#2b2b2b")  # dark theme

        # Main title
        title = tk.Label(self.root, text="Receipt Reader and Excel Converter",
                         font=("Verdana", 18, "bold"),
                         fg="#ffffff", bg="#2b2b2b")
        title.pack(pady=15)

        # Description
        description = tk.Label(self.root,
                               text="Select your PDF and image receipts, let AI read them, and convert to Excel",
                               font=("Verdana", 11),
                               fg="#cccccc", bg="#2b2b2b")
        description.pack(pady=(0, 15))

        # API Key input area
        api_frame = tk.Frame(self.root, bg="#2b2b2b")
        api_frame.pack(pady=10, padx=20, fill="x")

        tk.Label(api_frame, text="Gemini API Key:", font=("Verdana", 11, "bold"),
                 fg="#ffffff", bg="#2b2b2b").pack(anchor="w")
        self.api_entry = tk.Entry(api_frame, width=50, show="*", font=("Verdana", 11))
        self.api_entry.pack(fill="x", pady=2)
        self.api_entry.insert(0, self.api_key)

        # File selection area
        file_frame = tk.Frame(self.root, bg="#2b2b2b")
        file_frame.pack(pady=20, padx=20, fill="both", expand=True)

        # File selection button
        self.select_files_btn = tk.Button(file_frame, text="📁 SELECT FILES",
                                          command=self.select_files,
                                          font=("Verdana", 12, "bold"),
                                          bg="#4CAF50", fg="white",
                                          activebackground="#45a049",
                                          height=2)
        self.select_files_btn.pack(fill="x", pady=5)

        # Selected files list
        tk.Label(file_frame, text="Selected Files:", font=("Verdana", 11, "bold"),
                 fg="#ffffff", bg="#2b2b2b").pack(anchor="w", pady=(10, 0))

        list_frame = tk.Frame(file_frame, bg="#2b2b2b")
        list_frame.pack(fill="both", expand=True, pady=5)

        scrollbar = tk.Scrollbar(list_frame)
        scrollbar.pack(side="right", fill="y")

        self.file_listbox = tk.Listbox(list_frame, yscrollcommand=scrollbar.set,
                                       font=("Verdana", 10),
                                       bg="#3c3f41", fg="#ffffff",
                                       selectbackground="#6a6aff",
                                       activestyle="none",
                                       highlightthickness=0,
                                       bd=0)
        self.file_listbox.pack(fill="both", expand=True)
        scrollbar.config(command=self.file_listbox.yview)

        # Action buttons
        button_frame = tk.Frame(self.root, bg="#2b2b2b")
        button_frame.pack(pady=20, padx=20, fill="x")

        self.process_btn = tk.Button(button_frame, text="🔍 PROCESS RECEIPTS",
                                     command=self.process_receipts_thread,
                                     font=("Verdana", 12, "bold"),
                                     bg="#2196F3", fg="white",
                                     activebackground="#1976D2",
                                     height=2, state="disabled")
        self.process_btn.pack(fill="x", pady=5)

        self.excel_btn = tk.Button(button_frame, text="📊 Save to Excel",
                                  command=self.save_to_excel,
                                  font=("Verdana", 12, "bold"),
                                  bg="#FF9800", fg="white",
                                  activebackground="#FB8C00",
                                  height=2, state="disabled")
        self.excel_btn.pack(fill="x", pady=5)

        # Progress bar
        style = ttk.Style()
        style.theme_use('default')
        style.configure("TProgressbar", troughcolor="#3c3f41", bordercolor="#3c3f41",
                        background="#2196F3", lightcolor="#2196F3", darkcolor="#2196F3")
        self.progress = ttk.Progressbar(self.root, mode='indeterminate', style="TProgressbar")
        self.progress.pack(pady=10, padx=20, fill="x")

        # Status message
        self.status_label = tk.Label(self.root, text="Click the button above to select files",
                                     font=("Verdana", 10), fg="#a0a0a0", bg="#2b2b2b")
        self.status_label.pack(pady=5)

    def select_files(self):
        """Opens the file selection dialog"""
        file_types = [
            ("All Supported", "*.pdf;*.jpg;*.jpeg;*.png;*.bmp;*.tiff"),
            ("PDF Files", "*.pdf"),
            ("Image Files", "*.jpg;*.jpeg;*.png;*.bmp;*.tiff")
        ]

        files = filedialog.askopenfilenames(
            title="Select Receipt Files",
            filetypes=file_types
        )

        if files:
            self.selected_files = list(files)
            self.update_file_listbox()
            self.process_btn.config(state="normal")
            self.status_label.config(text=f"{len(files)} files selected", fg="green")

    def update_file_listbox(self):
        """Updates the file listbox"""
        self.file_listbox.delete(0, tk.END)
        for file in self.selected_files:
            file_name = os.path.basename(file)
            self.file_listbox.insert(tk.END, file_name)

    def process_receipts_thread(self):
        """Runs the receipt processing function in a separate thread"""
        threading.Thread(target=self.process_receipts, daemon=True).start()

    def process_receipts(self):
        """Processes the selected receipts with Gemini AI"""
        if not self.selected_files:
            messagebox.showwarning("Warning", "You must select files first!")
            return

        api_key = self.api_entry.get().strip()
        if not api_key or api_key == "ENTER_YOUR_GEMINI_API_KEY_HERE":
            messagebox.showerror("Error", "You must enter a Gemini API Key!")
            return

        # Configure Gemini AI
        genai.configure(api_key=api_key)

        try:
            model = genai.GenerativeModel('gemini-1.5-flash')
        except Exception as e:
            messagebox.showerror("API Error", f"Could not connect to Gemini AI: {str(e)}")
            return

        # Update UI
        self.progress.start()
        self.process_btn.config(state="disabled")
        self.select_files_btn.config(state="disabled")
        self.status_label.config(text="Processing receipts... Please wait", fg="orange")

        self.processing_results = []
        successful = 0
        failed = 0

        for i, file_path in enumerate(self.selected_files):
            try:
                self.status_label.config(
                    text=f"Processing: {os.path.basename(file_path)} ({i + 1}/{len(self.selected_files)})")
                self.root.update()

                # Process file
                result = self.process_single_receipt(model, file_path)
                if result:
                    result['file_name'] = os.path.basename(file_path)
                    self.processing_results.append(result)
                    successful += 1
                else:
                    failed += 1

            except Exception as e:
                print(f"Error processing file: {file_path} - {str(e)}")
                failed += 1

        # Update UI
        self.progress.stop()
        self.process_btn.config(state="normal")
        self.select_files_btn.config(state="normal")

        if self.processing_results:
            self.excel_btn.config(state="normal")
            self.status_label.config(text=f"Processing complete! Successful: {successful}, Failed: {failed}", fg="green")
        else:
            self.status_label.config(text="No receipts could be processed. Check your API Key and files.", fg="red")

        # Result message
        messagebox.showinfo("Processing Complete",
                            f"Successful: {successful}\nFailed: {failed}\n\n"
                            f"Click 'Save to Excel' to save the results.")

    def process_single_receipt(self, model, file_path):
        """Processes a single receipt"""
        try:
            # Get image based on file type
            if file_path.lower().endswith('.pdf'):
                image = self.pdf_to_image(file_path)
            else:
                image = Image.open(file_path)

            if image is None:
                return None

            # Prompt for Gemini
            prompt = """
Analyze this receipt/invoice image and return the result ONLY as a JSON object with the following fields. Do not write any explanation other than the JSON.

Rules:
- All amounts should be numbers only; do not write currency symbols; use a period instead of a comma for decimals (e.g., 1799.90).
- "tax_id" should consist only of digits (no spaces/letters/TR etc.).
- "vat_rate" should be written with a percentage sign (e.g., %20, %10, %1). If there are multiple rates, write the rate corresponding to the highest amount.
- "subtotal" is the total amount excluding VAT.
- "vat_amount" is the sum of all VAT amounts on the receipt (if there are multiple rates, sum them up).
- "total" = subtotal + vat_amount. If it's missing or incorrect on the receipt, calculate it correctly.
- "tax_base" = total - vat_amount (i.e., the amount excluding VAT). If not found, write "Not Found".
- For any field that cannot be found, the value should be "Not Found".

Requested JSON fields:
{
  "tax_id": "",
  "company_name": "",
  "receipt_no": "",
  "subtotal": "",
  "total": "",
  "vat_rate": "",
  "vat_amount": "",
  "tax_base": ""
}
"""

            # Send to Gemini AI
            response = model.generate_content([prompt, image])

            # Parse JSON
            json_text = response.text.strip()
            if json_text.startswith('```json'):
                json_text = json_text[7:-3].strip()
            elif json_text.startswith('```'):
                json_text = json_text[3:-3].strip()

            return json.loads(json_text)

        except Exception as e:
            print(f"Receipt processing error: {str(e)}")
            return None

    def pdf_to_image(self, pdf_path):
        """Converts the first page of a PDF to an image"""
        try:
            pdf_document = fitz.open(pdf_path)
            page = pdf_document[0]  # First page
            mat = fitz.Matrix(2.0, 2.0)  # Increase resolution
            pix = page.get_pixmap(matrix=mat)
            img_data = pix.tobytes("png")
            pdf_document.close()

            return Image.open(BytesIO(img_data))
        except Exception as e:
            print(f"PDF to image conversion error: {str(e)}")
            return None

    def save_to_excel(self):
        """Saves the processing results to an Excel file"""
        if not self.processing_results:
            messagebox.showwarning("Warning", "You must process the receipts first!")
            return

        # Save dialog
        file_path = filedialog.asksaveasfilename(
            title="Save Excel File",
            defaultextension=".xlsx",
            filetypes=[("Excel File", "*.xlsx")]
        )

        if file_path:
            try:
                # Create DataFrame
                df = pd.DataFrame(self.processing_results)

                # Column order
                columns = [
                    'file_name',
                    'company_name',
                    'tax_id',
                    'receipt_no',
                    'subtotal',
                    'total',
                    'vat_rate',
                    'vat_amount',
                    'tax_base'
                ]

                # Get existing columns
                existing_columns = [c for c in columns if c in df.columns]
                df = df[existing_columns]

                # Rename columns
                column_names = {
                    'file_name': 'File Name',
                    'company_name': 'Company Name',
                    'tax_id': 'Tax ID',
                    'receipt_no': 'Receipt No',
                    'subtotal': 'Subtotal',
                    'total': 'Total',
                    'vat_rate': 'VAT Rate',
                    'vat_amount': 'VAT Amount',
                    'tax_base': 'Tax Base'
                }

                df = df.rename(columns=column_names)

                # Save to Excel
                df.to_excel(file_path, index=False, engine='openpyxl')

                self.status_label.config(text=f"Excel file saved: {os.path.basename(file_path)}", fg="green")
                messagebox.showinfo("Success", f"Excel file saved successfully:\n{file_path}")

                # Option to open the file
                answer = messagebox.askyesno("Open File", "Do you want to open the Excel file now?")
                if answer:
                    os.startfile(file_path)

            except Exception as e:
                messagebox.showerror("Error", f"Excel save error:\n{str(e)}")

    def run(self):
        """Starts the application"""
        # Welcome message
        messagebox.showinfo("Welcome",
                            "Welcome to the Receipt Reader Application!\n\n"
                            "1. First, enter your Gemini API Key\n"
                            "2. Select your PDF or image receipt files\n"
                            "3. Click the 'Process Receipts' button\n"
                            "4. When processing is finished, save to Excel")

        self.root.mainloop()


# Run the application
if __name__ == "__main__":
    app = ReceiptReaderApp()
    app.run()
