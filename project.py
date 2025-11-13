
import os
import re
from tkinter import *
from tkinter import filedialog, messagebox, scrolledtext
from docx import Document as DocxDocument
from PyPDF2 import PdfReader

# ------------------- FILE LOADING -------------------

def load_file(filepath):
    """Load content from .txt, .pdf, or .docx file."""
    text = ""
    try:
        ext = os.path.splitext(filepath)[1].lower()

        if ext == ".txt":
            with open(filepath, "r", encoding="utf-8") as f:
                text = f.read()

        elif ext == ".pdf":
            reader = PdfReader(filepath)
            for page in reader.pages:
                if page.extract_text():
                    text += page.extract_text() + "\n"

        elif ext == ".docx":
            doc = DocxDocument(filepath)
            for para in doc.paragraphs:
                text += para.text + "\n"

        else:
            messagebox.showerror("Unsupported Format", f"Unsupported file: {filepath}")
            return None
    except Exception as e:
        messagebox.showerror("File Error", f"Error reading {os.path.basename(filepath)}: {e}")
        return None

    return text.strip()

# ------------------- SEARCH MODULE -------------------

def search_keyword(content, keyword):
    """Return all contexts around the keyword in the text."""
    results = []
    if not content or not keyword:
        return results

    pattern = re.compile(keyword, re.IGNORECASE)
    for match in re.finditer(pattern, content):
        start = max(match.start() - 80, 0)
        end = min(match.end() + 80, len(content))
        results.append(content[start:end])
    return results

# ------------------- SUMMARIZER -------------------

def summarize_text(text, keyword=None):
    """Summarize text with focus on keyword-related sentences."""
    sentences = text.split('.')
    sentences = [s.strip() for s in sentences if s.strip()]
    if not sentences:
        return "Summary not generated (text too short)."

    selected = []
    # Include keyword sentences first
    if keyword:
        for s in sentences:
            if keyword.lower() in s.lower():
                selected.append(s)

    # Fill remaining sentences
    for s in sentences:
        if len(selected) >= 20:
            break
        if s not in selected:
            selected.append(s)

    return '. '.join(selected[:20]) + '.'

# ------------------- EXPORT -------------------

def export_results(results, save_path):
    """Save keyword search and summary into a text file."""
    try:
        with open(save_path, "w", encoding="utf-8") as f:
            f.write("===== DOCUMENT SUMMARIZER AND SEARCH SYSTEM =====\n\n")
            for file_result in results:
                filename = file_result["file"]
                contexts = file_result["contexts"]
                summary = file_result["summary"]

                f.write(f"File: {os.path.basename(filename)}\n")
                f.write("-" * 60 + "\n")

                if contexts:
                    for i, c in enumerate(contexts, 1):
                        f.write(f"Match {i}: ...{c}...\n")
                else:
                    f.write("No matches found.\n")

                f.write("\nSummary:\n")
                f.write(summary + "\n")
                f.write("=" * 60 + "\n\n")
        return True
    except Exception as e:
        messagebox.showerror("Export Error", str(e))
        return False

# ------------------- GUI SECTION -------------------

class SummarizerGUI:
    def __init__(self, root):
        self.root = root
        self.root.title("Document Summarizer and Search System (Multi-File Version)")
        self.root.geometry("900x650")
        self.root.configure(bg="#F2F2F2")

        self.file_paths = []  # list for multiple files
        self.keyword = StringVar()

        Label(root, text="📄 Document Summarizer and Search System (Multi-File Version)", 
              font=("Arial", 16, "bold"), bg="#F2F2F2").pack(pady=10)

        frame1 = Frame(root, bg="#F2F2F2")
        frame1.pack(pady=5)
        Button(frame1, text="Browse Files", command=self.browse_files).pack(side=LEFT, padx=5)
        Label(frame1, text="(You can select multiple files)", bg="#F2F2F2").pack(side=LEFT)

        frame2 = Frame(root, bg="#F2F2F2")
        frame2.pack(pady=5)
        Label(frame2, text="Enter Keyword:", bg="#F2F2F2").pack(side=LEFT)
        Entry(frame2, textvariable=self.keyword, width=30).pack(side=LEFT, padx=5)
        Button(frame2, text="Search & Summarize", command=self.run_search).pack(side=LEFT, padx=5)

        Label(root, text="Results:", font=("Arial", 12, "bold"), bg="#F2F2F2").pack(pady=5)
        self.text_area = scrolledtext.ScrolledText(root, wrap=WORD, width=105, height=25)
        self.text_area.pack(padx=10, pady=5)

        Button(root, text="Export Results", bg="#4CAF50", fg="white", command=self.export_file).pack(pady=10)

        self.results = []  # list of dictionaries: file, contexts, summary

    def browse_files(self):
        filetypes = [
            ("All Supported", "*.txt *.pdf *.docx"),
            ("Text Files", "*.txt"),
            ("PDF Files", "*.pdf"),
            ("Word Files", "*.docx")
        ]
        files = filedialog.askopenfilenames(title="Select Multiple Document Files", filetypes=filetypes)
        if files:
            self.file_paths = list(files)
            messagebox.showinfo("Files Selected", f"{len(files)} file(s) selected successfully!")

    def run_search(self):
        self.text_area.delete(1.0, END)
        key = self.keyword.get().strip()

        if not self.file_paths:
            messagebox.showerror("Error", "Please select one or more files.")
            return
        if not key:
            messagebox.showerror("Error", "Please enter a keyword.")
            return

        self.results.clear()

        for path in self.file_paths:
            content = load_file(path)
            if not content:
                continue

            contexts = search_keyword(content, key)
            summary = summarize_text(content, key)
            self.results.append({"file": path, "contexts": contexts, "summary": summary})

            self.text_area.insert(END, f"📄 File: {os.path.basename(path)}\n")
            self.text_area.insert(END, "-" * 40 + "\n")

            if not contexts:
                self.text_area.insert(END, "No matches found.\n")
            else:
                for i, c in enumerate(contexts, 1):
                    self.text_area.insert(END, f"Match {i}: ...{c}...\n")

            self.text_area.insert(END, "\nSummary:\n" + summary + "\n")
            self.text_area.insert(END, "=" * 60 + "\n\n")

        self.text_area.insert(END, "Process completed successfully!\n")

    def export_file(self):
        if not self.results:
            messagebox.showerror("Error", "No data to export!")
            return
        save_path = filedialog.asksaveasfilename(defaultextension=".txt",
                                                 filetypes=[("Text files", "*.txt")],
                                                 title="Save Results As")
        if save_path:
            success = export_results(self.results, save_path)
            if success:
                messagebox.showinfo("Success", "Results exported successfully!")

# ------------------- MAIN ENTRY -------------------

if __name__ == "__main__":
    root = Tk()
    app = SummarizerGUI(root)
    root.mainloop()