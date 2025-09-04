import os
import re
import tkinter as tk
from tkinter import filedialog, messagebox
from tkinter import ttk
from docx import Document

class BatchWordContentTransferTool:
    def __init__(self, master):
        self.master = master
        master.title("Batch Word Content Transfer Tool")
        master.geometry("500x300")
        master.configure(bg="#f7f7f7")  # Light background for a modern look

        # Title label
        self.title_label = tk.Label(master, text="Innodata Word Combine Tool", font=("Helvetica", 16, "bold"), bg="#3b5998", fg="white", pady=10)
        self.title_label.pack(fill=tk.X)

        # Select folder label
        self.label1 = tk.Label(master, text="Select Folder with Word Files:", font=("Helvetica", 12), bg="#f7f7f7")
        self.label1.pack(pady=(20, 5))

        # Browse folder button
        self.folder_button = ttk.Button(master, text="Browse Folder", command=self.load_folder)
        self.folder_button.pack()

        # Display selected folder
        self.label2 = tk.Label(master, text="Selected Folder: None", font=("Helvetica", 10), bg="#f7f7f7")
        self.label2.pack(pady=10)

        # Process files button
        self.process_button = ttk.Button(master, text="Process Files", command=self.process_files)
        self.process_button.pack(pady=20)

        # Styling for ttk widgets
        style = ttk.Style()
        style.configure('TButton', font=("Helvetica", 10), padding=6)
        style.configure('TLabel', background="#f7f7f7")

        self.folder_path = None

    def load_folder(self):
        self.folder_path = filedialog.askdirectory()
        self.label2.config(text=f"Selected Folder: {self.folder_path if self.folder_path else 'None'}")

    def extract_content(self, source_file):
        doc = Document(source_file)
        return doc.paragraphs

    def include_content(self, destination_file, paragraphs):
        doc = Document(destination_file)
        for para in paragraphs:
            new_paragraph = doc.add_paragraph()
            for run in para.runs:
                new_run = new_paragraph.add_run(run.text)
                new_run.bold = run.bold
                new_run.italic = run.italic
                new_run.underline = run.underline
                new_run.font.size = run.font.size
                new_run.font.name = run.font.name
                new_run.font.color.rgb = run.font.color.rgb
            new_paragraph.alignment = para.alignment
        doc.save(destination_file)

    def process_files(self):
        if not self.folder_path:
            messagebox.showerror("Error", "Please select a folder.")
            return

        # Regular expressions to match '-J' and '-a' files
        pattern_j = re.compile(r'^(TVERMI-\d{5}-\d{2})-j\.docx$', re.IGNORECASE)
        pattern_a = re.compile(r'^(TVERMI-\d{5}-\d{2})-a\.docx$', re.IGNORECASE)

        files = os.listdir(self.folder_path)
        processed_files = 0

        for file in files:
            match_j = pattern_j.match(file)
            if match_j:
                base_name = match_j.group(1)  # e.g., "TVERMI-23001-02"
                j_file = os.path.join(self.folder_path, file)
                a_file = os.path.join(self.folder_path, f"{base_name}-a.docx")

                if os.path.exists(a_file):
                    paragraphs = self.extract_content(j_file)
                    self.include_content(a_file, paragraphs)

                    # Rename the combined destination file with '_Full'
                    new_a_file = os.path.join(self.folder_path, f"{base_name}_Full.docx")
                    os.rename(a_file, new_a_file)

                    processed_files += 1
                    print(f"Processed pair: {file} and {base_name}-a.docx")

        messagebox.showinfo("Success", f"Processed {processed_files} file pairs successfully!")

if __name__ == "__main__":
    root = tk.Tk()

    # Set window to a fixed size and add padding around widgets
    root.geometry("500x300")
    root.resizable(False, False)

    app = BatchWordContentTransferTool(root)
    root.mainloop()
