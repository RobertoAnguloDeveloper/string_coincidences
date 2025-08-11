import tkinter as tk
from tkinter import ttk, filedialog, messagebox, OptionMenu
import pandas as pd
from itertools import combinations
import difflib
import math
import threading
import queue

# #############################################################################
# DATA PROCESSING CORE
# This section contains classes responsible for the business logic.
# #############################################################################

class ExcelProcessor:
    """
    Handles reading and accessing data from an Excel file using pandas.
    """
    def __init__(self, file_path):
        """
        Initializes the processor with the path to the Excel file.
        """
        if not file_path or not file_path.endswith(('.xlsx', '.xls')):
            raise ValueError("A valid Excel file path (.xlsx, .xls) must be provided.")
        try:
            self.file_path = file_path
            self.excel_file = pd.ExcelFile(file_path)
            self.dataframe = None
        except FileNotFoundError:
            raise FileNotFoundError(f"Error: The file was not found at {self.file_path}")
        except Exception as e:
            raise IOError(f"An error occurred while reading the Excel file: {e}")

    def get_sheet_names(self):
        """Returns a list of all sheet names in the Excel file."""
        return self.excel_file.sheet_names

    def load_sheet(self, sheet_name):
        """Loads a specific sheet into a pandas DataFrame."""
        self.dataframe = pd.read_excel(self.excel_file, sheet_name=sheet_name)

    def get_column_names(self):
        """Returns a list of column names from the loaded DataFrame."""
        if self.dataframe is None:
            raise RuntimeError("A sheet must be loaded before accessing column names.")
        return self.dataframe.columns.tolist()

    def get_column_data(self, column_name):
        """
        Retrieves data from a specific column, converting all values to strings
        for comparison.
        """
        if self.dataframe is None:
            raise RuntimeError("A sheet must be loaded before accessing column data.")
        if column_name not in self.dataframe.columns:
            raise ValueError(f"Column '{column_name}' not found.")
        
        return self.dataframe[column_name].dropna().astype(str)


class CoincidenceFinder:
    """
    Contains the logic for finding string coincidences based on similarity.
    """
    def _normalize_string(self, s):
        """Removes non-alphanumeric characters and converts to lowercase for a more robust comparison."""
        return ''.join(char for char in s if char.isalnum()).lower()

    def find_coincidences(self, data_series, tolerance_percent, progress_callback=None):
        """
        Finds groups of matching strings based on a normalized similarity ratio.
        """
        tolerance_ratio = tolerance_percent / 100.0
        items = list(data_series.items())
        total_items = len(items)
        
        normalized_items = {idx: self._normalize_string(val) for idx, val in items}

        matching_pairs = []
        
        # New progress tracking logic based on total comparisons
        comparisons_done = 0
        total_comparisons = (total_items * (total_items - 1)) // 2
        if total_comparisons == 0: total_comparisons = 1 # Avoid division by zero
        
        # Dynamically determine update frequency to aim for ~200 UI updates
        update_frequency = max(1, total_comparisons // 200)

        for i in range(total_items):
            idx1, val1 = items[i]
            for j in range(i + 1, total_items):
                comparisons_done += 1
                
                idx2, val2 = items[j]
                norm_val1, norm_val2 = normalized_items[idx1], normalized_items[idx2]
                if not norm_val1 or not norm_val2:
                    continue

                similarity = difflib.SequenceMatcher(None, norm_val1, norm_val2).ratio()
                if similarity >= tolerance_ratio:
                    matching_pairs.append((idx1, idx2))

                # Update progress periodically to avoid flooding the UI thread
                if progress_callback and (comparisons_done % update_frequency == 0 or comparisons_done == total_comparisons):
                    progress_callback(comparisons_done, total_comparisons, f"Checked {comparisons_done} of {total_comparisons} pairs...")

        if progress_callback:
            progress_callback(total_comparisons, total_comparisons, "Grouping results...")

        groups = self._group_matches(matching_pairs, [item[0] for item in items])
        index_to_group = {idx: grp for grp in groups for idx in grp}

        results = []
        for index, value in items:
            group = index_to_group.get(index, {index})
            other_values = [data_series[i] for i in group if i != index]
            results.append({
                'ID Searched': value,
                'String Matched': ", ".join(other_values),
                'Coincidences Quantity': len(group)
            })
        return results

    def _group_matches(self, pairs, all_indices):
        """
        Groups items into components using a connected components algorithm.
        """
        adj = {i: set() for i in all_indices}
        for u, v in pairs:
            adj[u].add(v)
            adj[v].add(u)

        visited, groups = set(), []
        for node in all_indices:
            if node not in visited:
                component, stack = set(), [node]
                visited.add(node)
                while stack:
                    current = stack.pop()
                    component.add(current)
                    for neighbor in adj.get(current, []):
                        if neighbor not in visited:
                            visited.add(neighbor)
                            stack.append(neighbor)
                groups.append(component)
        return groups

# #############################################################################
# GUI AND APPLICATION LOGIC
# #############################################################################

class ProgressWindow(tk.Toplevel):
    """A modal progress window that shows detailed progress."""
    def __init__(self, parent, title="Processing..."):
        super().__init__(parent)
        self.title(title)
        self.parent = parent
        parent_x, parent_y = parent.winfo_x(), parent.winfo_y()
        parent_w, parent_h = parent.winfo_width(), parent.winfo_height()
        my_w, my_h = 400, 120
        self.geometry(f"{my_w}x{my_h}+{parent_x + (parent_w - my_w) // 2}+{parent_y + (parent_h - my_h) // 2}")
        
        self.resizable(False, False)
        self.transient(parent)
        self.grab_set()

        self.progress_label = tk.Label(self, text="Initializing...", pady=5, anchor='w')
        self.progress_label.pack(fill='x', padx=10)
        
        self.progress_var = tk.DoubleVar()
        self.progress_bar = ttk.Progressbar(self, orient="horizontal", length=380, mode="determinate", variable=self.progress_var)
        self.progress_bar.pack(pady=5, padx=10)

        self.percent_label = tk.Label(self, text="0%", pady=5)
        self.percent_label.pack()

    def update_progress(self, current, total, text):
        if total > 0:
            percentage = (current / total) * 100
            self.progress_var.set(percentage)
            self.progress_label.config(text=text)
            self.percent_label.config(text=f"{percentage:.1f}%")
            self.update_idletasks()

    def close(self):
        self.grab_release()
        self.destroy()

class App(tk.Tk):
    """The main application class, which builds and runs the GUI."""
    def __init__(self):
        super().__init__()
        self.title("Excel Coincidence Finder")
        self.geometry("800x700")
        self.configure(bg="#f0f0f0")

        self.file_path, self.sheet_name, self.column_name = tk.StringVar(), tk.StringVar(), tk.StringVar()
        self.tolerance = tk.StringVar(value="80.0")
        self.results_df = None

        self.sheet_name.trace_add("write", self._update_column_menu)
        self._create_widgets()

    def _create_widgets(self):
        """Creates and arranges all the widgets in the main window."""
        main_frame = tk.Frame(self, padx=15, pady=15, bg="#f0f0f0")
        main_frame.pack(fill=tk.BOTH, expand=True)

        input_frame = tk.Frame(main_frame, bg="#ffffff", bd=2, relief=tk.GROOVE)
        input_frame.pack(fill=tk.X, pady=(0, 10))
        input_frame.columnconfigure(1, weight=1)

        tk.Label(input_frame, text="Excel File:", font=("Helvetica", 10, "bold"), bg="#ffffff").grid(row=0, column=0, padx=10, pady=10, sticky="w")
        tk.Entry(input_frame, textvariable=self.file_path, state="readonly").grid(row=0, column=1, padx=5, pady=10, sticky="ew")
        tk.Button(input_frame, text="Browse...", command=self._select_file, font=("Helvetica", 10)).grid(row=0, column=2, padx=10, pady=10)

        tk.Label(input_frame, text="Sheet/Table:", font=("Helvetica", 10, "bold"), bg="#ffffff").grid(row=1, column=0, padx=10, pady=10, sticky="w")
        self.sheet_menu = OptionMenu(input_frame, self.sheet_name, "No file selected")
        self.sheet_menu.config(state="disabled")
        self.sheet_menu.grid(row=1, column=1, columnspan=2, padx=5, pady=10, sticky="ew")

        tk.Label(input_frame, text="Column to Search:", font=("Helvetica", 10, "bold"), bg="#ffffff").grid(row=2, column=0, padx=10, pady=10, sticky="w")
        self.column_menu = OptionMenu(input_frame, self.column_name, "No sheet selected")
        self.column_menu.config(state="disabled")
        self.column_menu.grid(row=2, column=1, columnspan=2, padx=5, pady=10, sticky="ew")

        tk.Label(input_frame, text="Tolerance (%):", font=("Helvetica", 10, "bold"), bg="#ffffff").grid(row=3, column=0, padx=10, pady=10, sticky="w")
        tk.Entry(input_frame, textvariable=self.tolerance).grid(row=3, column=1, columnspan=2, padx=5, pady=10, sticky="ew")

        action_frame = tk.Frame(main_frame, bg="#f0f0f0")
        action_frame.pack(fill=tk.X, pady=5)
        action_frame.columnconfigure(0, weight=1)
        action_frame.columnconfigure(1, weight=1)

        find_button = tk.Button(action_frame, text="Find Coincidences", command=self._start_analysis, bg="#4CAF50", fg="white", font=("Helvetica", 12, "bold"))
        find_button.grid(row=0, column=0, sticky="ew", padx=(0, 5))
        
        self.export_button = tk.Button(action_frame, text="Export to Excel", command=self._start_export, bg="#008CBA", fg="white", font=("Helvetica", 12, "bold"), state="disabled")
        self.export_button.grid(row=0, column=1, sticky="ew", padx=(5, 0))

        results_frame = tk.Frame(main_frame)
        results_frame.pack(fill=tk.BOTH, expand=True)
        self.tree = ttk.Treeview(results_frame, show="headings")
        vsb = ttk.Scrollbar(results_frame, orient="vertical", command=self.tree.yview)
        hsb = ttk.Scrollbar(results_frame, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        vsb.pack(side='right', fill='y')
        hsb.pack(side='bottom', fill='x')
        self.tree.pack(fill='both', expand=True)
        self.tree.bind("<ButtonRelease-1>", self._on_treeview_click)

        # Add a status bar at the bottom of the main window
        self.status_bar = tk.Label(self, text="Ready", bd=1, relief=tk.SUNKEN, anchor='w', padx=5)
        self.status_bar.pack(side=tk.BOTTOM, fill=tk.X)

    def _on_treeview_click(self, event):
        """Handles click events on the results table to copy cell content."""
        region = self.tree.identify("region", event.x, event.y)
        
        # Proceed only if a cell is clicked (not a heading or empty space)
        if region != "cell":
            return

        row_id = self.tree.identify_row(event.y)
        column_id = self.tree.identify_column(event.x)
        
        try:
            column_index = int(column_id.replace('#', '')) - 1
        except (ValueError, AttributeError):
            return # Click was not on a valid column

        if row_id and column_index >= 0:
            try:
                values = self.tree.item(row_id, 'values')
                value_to_copy = values[column_index]
                
                self.clipboard_clear()
                self.clipboard_append(value_to_copy)
                
                self._set_status(f"Copied to clipboard: '{str(value_to_copy)[:50]}...'")
                self.after(2500, self._clear_status)
            except IndexError:
                pass # This can happen if the click is in a weird spot

    def _set_status(self, message):
        """Updates the status bar text."""
        self.status_bar.config(text=message)

    def _clear_status(self):
        """Clears the status bar text."""
        self.status_bar.config(text="Ready")

    def _select_file(self):
        path = filedialog.askopenfilename(title="Select an Excel File", filetypes=(("Excel Files", "*.xlsx *.xls"), ("All files", "*.*")))
        if not path: return
        self.file_path.set(path)
        self.sheet_name.set('') 
        menu = self.sheet_menu['menu']
        menu.delete(0, 'end')
        try:
            processor = ExcelProcessor(path)
            sheet_names = processor.get_sheet_names()
            if not sheet_names:
                messagebox.showwarning("File Warning", "The selected Excel file contains no sheets.")
                self.sheet_name.set("No sheets found")
                self.sheet_menu.config(state="disabled")
                return
            for name in sheet_names:
                menu.add_command(label=name, command=tk._setit(self.sheet_name, name))
            self.sheet_menu.config(state="normal")
            self.sheet_name.set(sheet_names[0])
        except Exception as e:
            messagebox.showerror("File Error", f"Could not read the Excel file: {e}")
            self.file_path.set('')
            self.sheet_name.set("No file selected")
            self.sheet_menu.config(state="disabled")

    def _update_column_menu(self, *args):
        file, sheet = self.file_path.get(), self.sheet_name.get()
        self.column_name.set('')
        menu = self.column_menu['menu']
        menu.delete(0, 'end')
        if not file or not sheet or sheet in ["No file selected", "No sheets found"]:
            self.column_name.set("No sheet selected")
            self.column_menu.config(state="disabled")
            return
        try:
            processor = ExcelProcessor(file)
            processor.load_sheet(sheet)
            column_names = processor.get_column_names()
            if not column_names:
                self.column_name.set("No columns found")
                self.column_menu.config(state="disabled")
            else:
                for name in column_names:
                    menu.add_command(label=name, command=tk._setit(self.column_name, name))
                self.column_name.set(column_names[0])
                self.column_menu.config(state="normal")
        except Exception as e:
            messagebox.showerror("Error", f"Failed to load columns for sheet '{sheet}': {e}")
            self.column_name.set("Error loading columns")
            self.column_menu.config(state="disabled")

    def _clear_treeview(self):
        self.tree.delete(*self.tree.get_children())
        self.tree["columns"] = []

    def _start_analysis(self):
        """Validates input and starts the analysis thread."""
        self._clear_treeview()
        self.export_button.config(state="disabled")
        self.results_df = None

        file, sheet, column = self.file_path.get(), self.sheet_name.get(), self.column_name.get()
        if not all([file, sheet, column]) or sheet.startswith("No") or column.startswith("No"):
            messagebox.showerror("Input Error", "Please ensure a file, sheet, and column are correctly selected.")
            return
        try:
            tolerance_val = float(self.tolerance.get())
        except ValueError:
            messagebox.showerror("Input Error", "Tolerance must be a valid number.")
            return

        progress = ProgressWindow(self, "Analyzing Data...")
        q = queue.Queue()
        
        thread = threading.Thread(target=self._perform_analysis_work, args=(q, file, sheet, column, tolerance_val))
        thread.start()
        
        self.after(100, self._check_thread_queue, q, progress)

    def _perform_analysis_work(self, q, file, sheet, column, tolerance_val):
        """Worker function for analysis, to be run in a separate thread."""
        try:
            def progress_callback(current, total, text):
                q.put(('progress', (current, total, text)))

            processor = ExcelProcessor(file)
            processor.load_sheet(sheet)
            finder = CoincidenceFinder()
            column_data = processor.get_column_data(column)
            
            if column_data.empty:
                q.put(('final', None))
                return

            results_list = finder.find_coincidences(column_data, tolerance_val, progress_callback)
            q.put(('final', results_list))
        except Exception as e:
            q.put(('error', e))

    def _start_export(self):
        """Validates results and starts the export thread."""
        if self.results_df is None or self.results_df.empty:
            messagebox.showerror("Export Error", "No results to export.")
            return
        
        save_path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel files", "*.xlsx")], title="Save Results As")
        if not save_path: return

        progress = ProgressWindow(self, "Exporting to Excel...")
        progress.update_progress(0, 1, "Preparing to export...")
        q = queue.Queue()

        thread = threading.Thread(target=self._perform_export_work, args=(q, self.results_df, save_path))
        thread.start()
        
        self.after(100, self._check_thread_queue, q, progress, f"Results exported to:\n{save_path}")

    def _perform_export_work(self, q, df, save_path):
        """Worker function for export, to be run in a separate thread."""
        try:
            with pd.ExcelWriter(save_path, engine='xlsxwriter') as writer:
                df.to_excel(writer, sheet_name='Coincidence_Results', index=False)
                workbook, worksheet = writer.book, writer.sheets['Coincidence_Results']
                (num_rows, num_cols) = df.shape
                column_settings = [{'header': col} for col in df.columns]
                worksheet.add_table(0, 0, num_rows, num_cols - 1, {'columns': column_settings, 'style': 'Table Style Medium 9'})
                for i, col in enumerate(df.columns):
                    max_len = max(df[col].astype(str).map(len).max(), len(col))
                    worksheet.set_column(i, i, max_len + 2)
            q.put(('final', "Success"))
        except Exception as e:
            q.put(('error', e))

    def _check_thread_queue(self, q, progress, success_message=""):
        """Checks the queue for a result from a worker thread."""
        try:
            msg_type, data = q.get_nowait()

            if msg_type == 'progress':
                current, total, text = data
                progress.update_progress(current, total, text)
                self.after(100, self._check_thread_queue, q, progress, success_message)
            elif msg_type == 'final':
                progress.close()
                if isinstance(data, list): # Analysis result
                    self._handle_analysis_result(data)
                elif data == "Success" and success_message: # Export result
                    messagebox.showinfo("Success", success_message)
                elif data is None: # No data found during analysis
                     messagebox.showinfo("No Data", "No data found in the selected column to analyze.")
            elif msg_type == 'error':
                progress.close()
                messagebox.showerror("An Error Occurred", str(data))

        except queue.Empty:
            self.after(100, self._check_thread_queue, q, progress, success_message)

    def _handle_analysis_result(self, results_list):
        """Populates the UI with the results from the analysis."""
        if not results_list:
            messagebox.showinfo("No Results", "No coincidences found with the given tolerance.")
            return

        df = pd.DataFrame(results_list)
        # Filter out rows that only match with themselves
        self.results_df = df[df['Coincidences Quantity'] > 1].copy()

        if self.results_df.empty:
            messagebox.showinfo("No Results", "No grouped coincidences found with the given tolerance.")
            return

        self.results_df['Tolerance %'] = float(self.tolerance.get())
        self.results_df = self.results_df[['ID Searched', 'String Matched', 'Coincidences Quantity', 'Tolerance %']]

        cols = self.results_df.columns.tolist()
        self.tree["columns"] = cols
        for col in cols:
            self.tree.heading(col, text=col)
            self.tree.column(col, width=150)
        for _, row in self.results_df.iterrows():
            self.tree.insert("", "end", values=row.tolist())
        
        self.export_button.config(state="normal")

# #############################################################################
# APPLICATION ENTRY POINT
# #############################################################################

if __name__ == "__main__":
    # Before running, ensure pandas, openpyxl, and xlsxwriter are installed:
    # pip install pandas openpyxl xlsxwriter
    app = App()
    app.mainloop()
