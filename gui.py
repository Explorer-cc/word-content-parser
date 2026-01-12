import os
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from tkinterdnd2 import DND_FILES, TkinterDnD
import threading

# Import from shared module
from docx_extractor import process_file


class OptionCard:
    """Toggle button with consistent green style for Extraction Options"""
    def __init__(self, parent, text, command=None):
        self.selected = tk.BooleanVar()
        self.command = command
        self.text = text

        # Button - fixed width based on longest text
        self.btn = tk.Button(
            parent,
            text=text,
            width=12,  # Fixed width for all options
            font=("Segoe UI", 9),
            relief="flat",
            cursor="hand2",
            command=self._toggle,
            bd=0
        )
        self.btn.pack(side="left", padx=2, pady=2)

        self._update_style()

    def _update_style(self):
        if self.selected.get():
            self.btn.config(bg="#81c784", fg="white", font=("Segoe UI", 9, "bold"))
        else:
            self.btn.config(bg="#e0e0e0", fg="#666666", font=("Segoe UI", 9))

    def _toggle(self, event=None):
        self.selected.set(not self.selected.get())
        self._update_style()
        if self.command:
            self.command()

    def get(self):
        return self.selected.get()

    def set(self, value):
        self.selected.set(value)
        self._update_style()


class DocxExtractorGUI:
    def __init__(self, root):
        self.root = root
        self.root.title("DOCX Content Extractor")
        self.root.geometry("750x580")
        self.root.minsize(650, 480)

        self.file_list = []
        self.options = {}

        self.setup_ui()

    def setup_ui(self):
        # Title
        tk.Label(
            self.root,
            text="DOCX Content Extractor",
            font=("Segoe UI", 16, "bold"),
            fg="#333333",
            bg=self.root.cget("bg")
        ).pack(pady=(12, 8))

        # File list frame
        list_frame = tk.LabelFrame(
            self.root,
            text="  Input Files  ",
            font=("Segoe UI", 10, "bold"),
            fg="#555555",
            bg="#f5f5f5",
            padx=12,
            pady=12
        )
        list_frame.pack(fill="both", expand=True, padx=12, pady=(0, 8))

        # Content frame with listbox and buttons
        content = tk.Frame(list_frame, bg="#f5f5f5")
        content.pack(fill="both", expand=True)

        # Left: Listbox (80%)
        listbox_frame = tk.Frame(content, bg="#f5f5f5")
        listbox_frame.pack(side="left", fill="both", expand=True)

        self.file_listbox = tk.Listbox(
            listbox_frame,
            selectmode="extended",
            font=("Segoe UI", 9),
            bg="white",
            fg="#333333",
            selectbackground="#0078d4",
            selectforeground="white",
            relief="solid",
            bd=1
        )
        self.file_listbox.pack(side="left", fill="both", expand=True)

        # Scrollbar
        scrollbar = ttk.Scrollbar(listbox_frame, orient="vertical", command=self.file_listbox.yview)
        scrollbar.pack(side="right", fill="y")
        self.file_listbox.config(yscrollcommand=scrollbar.set)

        # Enable drag and drop
        self.file_listbox.drop_target_register(DND_FILES)
        self.file_listbox.dnd_bind('<<Drop>>', self.on_drop)

        # Right: Buttons (20% with spacing)
        btn_frame = tk.Frame(content, width=130, bg="#f5f5f5")
        btn_frame.pack(side="right", fill="y", padx=(12, 0))
        btn_frame.pack_propagate(False)

        # Common button style - taller (blue to match EXTRACT button)
        button_style = {
            "font": ("Segoe UI", 9),
            "bg": "#0078d4",
            "fg": "white",
            "relief": "flat",
            "cursor": "hand2",
            "width": 13,
            "bd": 0
        }

        # Use grid for precise vertical centering and even distribution
        btn_container = tk.Frame(btn_frame, bg="#f5f5f5")
        btn_container.pack(fill="both", expand=True)

        # Configure grid weights for even distribution
        btn_container.grid_rowconfigure(0, weight=1)
        btn_container.grid_rowconfigure(1, weight=0)
        btn_container.grid_rowconfigure(2, weight=0)
        btn_container.grid_rowconfigure(3, weight=0)
        btn_container.grid_rowconfigure(4, weight=1)
        btn_container.grid_columnconfigure(0, weight=1)

        tk.Button(btn_container, text="Add Files", command=self.add_files, **button_style).grid(row=1, column=0, pady=6, ipady=8)
        tk.Button(btn_container, text="Remove", command=self.remove_files, **button_style).grid(row=2, column=0, pady=6, ipady=8)
        tk.Button(btn_container, text="Clear All", command=self.clear_files, **button_style).grid(row=3, column=0, pady=6, ipady=8)

        # Options frame
        options_frame = tk.LabelFrame(
            self.root,
            text="  Extraction Options  ",
            font=("Segoe UI", 10, "bold"),
            fg="#555555",
            bg="#f5f5f5",
            padx=12,
            pady=12
        )
        options_frame.pack(fill="x", padx=12, pady=(0, 8))

        # Row 1 - left aligned
        row1 = tk.Frame(options_frame, bg="#f5f5f5")
        row1.pack(fill="x", pady=4, anchor="w")
        self.options["header"] = OptionCard(row1, "Header")
        self.options["text"] = OptionCard(row1, "Body Text")
        self.options["text"].set(True)

        # Row 2 - left aligned
        row2 = tk.Frame(options_frame, bg="#f5f5f5")
        row2.pack(fill="x", pady=4, anchor="w")
        self.options["equations"] = OptionCard(row2, "Equations")
        self.options["footer"] = OptionCard(row2, "Footer")

        # Row 3 - left aligned
        row3 = tk.Frame(options_frame, bg="#f5f5f5")
        row3.pack(fill="x", pady=4, anchor="w")
        self.options["footnotes"] = OptionCard(row3, "Footnotes")
        self.options["endnotes"] = OptionCard(row3, "Endnotes")

        # Output frame
        output_frame = tk.LabelFrame(
            self.root,
            text="  Output  ",
            font=("Segoe UI", 10, "bold"),
            fg="#555555",
            bg="#f5f5f5",
            padx=12,
            pady=12
        )
        output_frame.pack(fill="x", padx=12, pady=(0, 8))

        out_inner = tk.Frame(output_frame, bg="#f5f5f5")
        out_inner.pack(fill="x")

        tk.Label(
            out_inner,
            text="File:",
            font=("Segoe UI", 9),
            fg="#555555",
            bg="#f5f5f5"
        ).grid(row=0, column=0, padx=(0, 8), sticky="e")

        self.output_entry = tk.Entry(
            out_inner,
            font=("Segoe UI", 9),
            relief="solid",
            bd=1,
            bg="white"
        )
        self.output_entry.grid(row=0, column=1, sticky="ew", padx=(0, 8))
        self.output_entry.insert(0, os.path.abspath("output_result.txt"))

        tk.Button(
            out_inner,
            text="Browse",
            command=self.browse_output,
            width=8,
            font=("Segoe UI", 9),
            bg="#ef5350",
            fg="white",
            relief="flat",
            bd=0,
            cursor="hand2"
        ).grid(row=0, column=2, sticky="e", ipady=4)

        # Configure grid weights
        out_inner.grid_columnconfigure(1, weight=1)

        # Extract button - fixed size with padding
        extract_btn = tk.Button(
            self.root,
            text="EXTRACT",
            font=("Segoe UI", 13, "bold"),
            bg="#0078d4",
            fg="white",
            relief="flat",
            cursor="hand2",
            command=self.start_extraction
        )
        extract_btn.pack(fill="x", padx=12, pady=(0, 8))
        # Add internal padding for height
        extract_btn.config(padx=10, pady=24)

        # Progress bar
        self.progress = ttk.Progressbar(self.root, mode="determinate")
        self.progress.pack(fill="x", padx=12, pady=(0, 6))

        # Status
        self.status_label = tk.Label(
            self.root,
            text="Ready",
            font=("Segoe UI", 9),
            fg="#888888"
        )
        self.status_label.pack(pady=(0, 12))

    def on_drop(self, event):
        files = self.root.tk.splitlist(event.data)
        for file_path in files:
            file_path = os.path.abspath(file_path)
            if file_path.endswith(".docx") and file_path not in self.file_list:
                self.file_list.append(file_path)
                self.file_listbox.insert("end", file_path)

    def add_files(self):
        files = filedialog.askopenfilenames(filetypes=[("Word Documents", "*.docx")])
        for file_path in files:
            file_path = os.path.abspath(file_path)
            if file_path not in self.file_list:
                self.file_list.append(file_path)
                self.file_listbox.insert("end", file_path)

    def remove_files(self):
        selection = self.file_listbox.curselection()
        for index in reversed(sorted(selection)):
            self.file_listbox.delete(index)
            del self.file_list[index]

    def clear_files(self):
        self.file_listbox.delete(0, "end")
        self.file_list.clear()

    def browse_output(self):
        file_path = filedialog.asksaveasfilename(
            defaultextension=".txt",
            filetypes=[("Text Files", "*.txt"), ("All Files", "*.*")]
        )
        if file_path:
            self.output_entry.delete(0, "end")
            self.output_entry.insert(0, os.path.abspath(file_path))

    def get_selected_parts(self):
        parts = []
        for key, option in self.options.items():
            if option.get():
                parts.append(key)
        return parts

    def start_extraction(self):
        if not self.file_list:
            messagebox.showwarning("Warning", "Please add files first!")
            return

        extract_parts = self.get_selected_parts()
        if not extract_parts:
            messagebox.showwarning("Warning", "Please select at least one extraction option!")
            return

        output_file = self.output_entry.get()
        if not output_file:
            messagebox.showwarning("Warning", "Please specify output file!")
            return

        thread = threading.Thread(target=self.extract_files, args=(extract_parts, output_file))
        thread.daemon = True
        thread.start()

    def extract_files(self, extract_parts, output_file):
        self.progress["maximum"] = len(self.file_list)
        self.progress["value"] = 0
        self.status_label.config(text="Processing...", fg="#333333")

        data = {"summary": {"total_files": len(self.file_list)}, "files": []}

        for i, file_path in enumerate(self.file_list):
            file_info = process_file(file_path, extract_parts)
            data["files"].append(file_info)
            self.progress["value"] = i + 1
            self.root.update()

        try:
            output_file = os.path.abspath(output_file)
            with open(output_file, 'w', encoding='utf-8') as f:
                f.write("=== Scan Results ===\n")
                f.write(f"Total Files: {data['summary']['total_files']}\n")
                f.write(f"\n=== Details ===\n\n")

                for file_info in data["files"]:
                    f.write(f"File: {file_info['filepath']}\n")
                    f.write(f"Status: {file_info['status']}\n")

                    if "header" in extract_parts and "header" in file_info:
                        f.write(f"\n[Header]\n{file_info['header']}\n")

                    if "text" in extract_parts and "text" in file_info:
                        f.write(f"\n[Body]\n{file_info['text']}\n")

                    if "equations" in extract_parts and "equations" in file_info and file_info["equations"]:
                        f.write(f"\n[Equations]\n{file_info['equations']}\n")

                    if "footer" in extract_parts and "footer" in file_info:
                        f.write(f"\n[Footer]\n{file_info['footer']}\n")

                    if "footnotes" in extract_parts and "footnotes" in file_info and file_info["footnotes"]:
                        f.write(f"\n[Footnotes]\n{file_info['footnotes']}\n")

                    if "endnotes" in extract_parts and "endnotes" in file_info and file_info["endnotes"]:
                        f.write(f"\n[Endnotes]\n{file_info['endnotes']}\n")

                    f.write(f"\n{'='*60}\n\n")

            self.status_label.config(text=f"Done! Output: {output_file}", fg="#107c10")
            messagebox.showinfo("Success", f"Extraction completed successfully!\n\nOutput saved to:\n{output_file}")
        except Exception as e:
            self.status_label.config(text=f"Error: {e}", fg="#d13438")


def main():
    root = TkinterDnD.Tk()
    app = DocxExtractorGUI(root)
    root.mainloop()


if __name__ == "__main__":
    main()
