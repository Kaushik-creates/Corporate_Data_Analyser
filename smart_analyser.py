import os
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
import pandas as pd


class CorporateAnalyzerApp:

  def __init__(self, root):
    self.root = root
    self.root.title("Corporate Data Analyzer & Reporting Suite")
    self.root.geometry("1200x800")
    self.root.minsize(1000, 700)

    # Application State Variables
    self.file_path = None
    self.df = None
    self.report_df = None
    self.text_cols = []
    self.numeric_cols = []
    self.current_chart_fig = None
    self.canvas = None

    # Configure Styling
    self.setup_styles()

    # Build User Interface
    self.create_widgets()

  def setup_styles(self):
    """Configure modern corporate styling using ttk."""
    style = ttk.Style()
    style.theme_use("clam")

    # Custom font and color configurations
    style.configure("THeading.TLabel", font=("Arial", 12, "bold"))
    style.configure("TSubheading.TLabel", font=("Arial", 10, "bold"))
    style.configure("TButton", font=("Arial", 10), padding=6)
    style.configure("Primary.TButton", font=("Arial", 10, "bold"))

  def create_widgets(self):
    """Create the main notebook tabs and layout structure."""
    # Main Notebook for Tabbed Navigation
    self.notebook = ttk.Notebook(self.root)
    self.notebook.pack(fill="both", expand=True, padx=10, pady=10)

    # Tab 1: Data & Report Builder
    self.tab_report = ttk.Frame(self.notebook)
    self.notebook.add(self.tab_report, text=" 📊 Data & Report Builder ")

    # Tab 2: Chart & Visualization
    self.tab_chart = ttk.Frame(self.notebook)
    self.notebook.add(self.tab_chart, text=" 📈 Chart Visualization ")

    # Build Contents for Each Tab
    self.build_report_tab_contents()
    self.build_chart_tab_contents()

  # ==========================================
  # TAB 1: DATA & REPORT BUILDER
  # ==========================================
  def build_report_tab_contents(self):
    # --- Frame 1: File Selection & Info ---
    file_frame = ttk.LabelFrame(
        self.tab_report, text=" 1. File Selection & Dataset Info ", padding=10
    )
    file_frame.pack(fill="x", padx=10, pady=5)

    file_frame.columnconfigure(1, weight=1)

    ttk.Label(file_frame, text="Select File:").grid(
        row=0, column=0, sticky="w", padx=5, pady=5
    )
    self.path_entry = ttk.Entry(file_frame, width=70, state="readonly")
    self.path_entry.grid(row=0, column=1, sticky="ew", padx=5, pady=5)

    browse_btn = ttk.Button(
        file_frame, text="Browse...", command=self.browse_file
    )
    browse_btn.grid(row=0, column=2, padx=5, pady=5)

    read_btn = ttk.Button(
        file_frame,
        text="Read Dataset",
        style="Primary.TButton",
        command=self.read_dataset,
    )
    read_btn.grid(row=0, column=3, padx=5, pady=5)

    # Dataset Info Display Area
    self.info_label_var = tk.StringVar(
        value="No dataset loaded. Please select a CSV or Excel file and click 'Read Dataset'."
    )
    info_label = ttk.Label(
        file_frame,
        textvariable=self.info_label_var,
        foreground="#333333",
        justify="left",
    )
    info_label.grid(row=1, column=0, columnspan=4, sticky="w", padx=5, pady=5)

    # --- Frame 2: Interactive Report Builder ---
    report_frame = ttk.LabelFrame(
        self.tab_report, text=" 2. Interactive Report Builder ", padding=10
    )
    report_frame.pack(fill="x", padx=10, pady=5)

    # Grid layout for dropdowns & controls
    report_frame.columnconfigure(1, weight=1)
    report_frame.columnconfigure(3, weight=1)
    report_frame.columnconfigure(5, weight=1)

    # Group By
    ttk.Label(report_frame, text="Group By:").grid(
        row=0, column=0, sticky="w", padx=5, pady=5
    )
    self.groupby_combo = ttk.Combobox(
        report_frame, state="readonly", width=22
    )
    self.groupby_combo.grid(row=0, column=1, sticky="ew", padx=5, pady=5)

    # Aggregation Method
    ttk.Label(report_frame, text="Aggregation:").grid(
        row=0, column=2, sticky="w", padx=5, pady=5
    )
    self.agg_combo = ttk.Combobox(
        report_frame,
        state="readonly",
        width=22,
        values=[
            "sum",
            "mean",
            "average",
            "max",
            "min",
            "count",
            "median",
        ],
    )
    self.agg_combo.grid(row=0, column=3, sticky="ew", padx=5, pady=5)
    self.agg_combo.set("sum")  # default

    # Value Column
    ttk.Label(report_frame, text="Value Column:").grid(
        row=0, column=4, sticky="w", padx=5, pady=5
    )
    self.value_combo = ttk.Combobox(report_frame, state="readonly", width=22)
    self.value_combo.grid(row=0, column=5, sticky="ew", padx=5, pady=5)

    # Action Buttons Frame
    action_frame = ttk.Frame(report_frame)
    action_frame.grid(
        row=1, column=0, columnspan=6, sticky="ew", padx=5, pady=10
    )

    preview_btn = ttk.Button(
        action_frame,
        text="Preview Report",
        style="Primary.TButton",
        command=self.preview_report,
    )
    preview_btn.pack(side="left", padx=5)

    # Export Report Controls
    ttk.Label(action_frame, text="Format:").pack(
        side="left", padx=(20, 5), pady=5
    )
    self.export_format_combo = ttk.Combobox(
        action_frame, state="readonly", values=["Excel (.xlsx)", "CSV (.csv)"], width=15
    )
    self.export_format_combo.pack(side="left", padx=5)
    self.export_format_combo.set("Excel (.xlsx)")

    export_btn = ttk.Button(
        action_frame, text="Export Report", command=self.export_report
    )
    export_btn.pack(side="left", padx=5)

    # --- Frame 3: Result Table View ---
    table_frame = ttk.LabelFrame(
        self.tab_report, text=" 3. Report Preview Results ", padding=10
    )
    table_frame.pack(fill="both", expand=True, padx=10, pady=5)

    # Treeview with scrollbars
    self.tree_scroll_y = ttk.Scrollbar(table_frame, orient="vertical")
    self.tree_scroll_x = ttk.Scrollbar(table_frame, orient="horizontal")

    self.tree = ttk.Treeview(
        table_frame,
        yscrollcommand=self.tree_scroll_y.set,
        xscrollcommand=self.tree_scroll_x.set,
        selectmode="browse",
    )

    self.tree_scroll_y.config(command=self.tree.yview)
    self.tree_scroll_x.config(command=self.tree.xview)

    self.tree_scroll_y.pack(side="right", fill="y")
    self.tree_scroll_x.pack(side="bottom", fill="x")
    self.tree.pack(fill="both", expand=True)

  # ==========================================
  # TAB 2: CHART & VISUALIZATION
  # ==========================================
  def build_chart_tab_contents(self):
    chart_control_frame = ttk.LabelFrame(
        self.tab_chart, text=" Chart Configuration ", padding=10
    )
    chart_control_frame.pack(fill="x", padx=10, pady=5)

    ttk.Label(chart_control_frame, text="Chart Type:").pack(
        side="left", padx=5, pady=5
    )
    self.chart_type_combo = ttk.Combobox(
        chart_control_frame,
        state="readonly",
        values=["Bar chart", "Column chart", "Line chart", "Pie chart"],
        width=20,
    )
    self.chart_type_combo.pack(side="left", padx=5, pady=5)
    self.chart_type_combo.set("Column chart")

    preview_chart_btn = ttk.Button(
        chart_control_frame,
        text="Preview Chart",
        style="Primary.TButton",
        command=self.preview_chart,
    )
    preview_chart_btn.pack(side="left", padx=15, pady=5)

    export_chart_btn = ttk.Button(
        chart_control_frame, text="Export Chart (PNG)", command=self.export_chart
    )
    export_chart_btn.pack(side="left", padx=5, pady=5)

    # Chart Display Frame
    self.chart_display_frame = ttk.LabelFrame(
        self.tab_chart, text=" Chart View ", padding=10
    )
    self.chart_display_frame.pack(fill="both", expand=True, padx=10, pady=5)

    # Initial placeholder label
    self.chart_placeholder = ttk.Label(
        self.chart_display_frame,
        text="Generate a report first, then click 'Preview Chart' to visualize results here.",
        anchor="center",
    )
    self.chart_placeholder.pack(fill="both", expand=True)

  # ==========================================
  # FUNCTIONALITY & LOGIC
  # ==========================================
  def browse_file(self):
    """Browse and select CSV or Excel file."""
    filetypes = [
        ("Data Files", "*.csv *.xlsx *.xls"),
        ("CSV Files", "*.csv"),
        ("Excel Files", "*.xlsx *.xls"),
        ("All Files", "*.*"),
    ]
    filename = filedialog.askopenfilename(
        title="Select Dataset File", filetypes=filetypes
    )
    if filename:
      self.file_path = filename
      self.path_entry.config(state="normal")
      self.path_entry.delete(0, tk.END)
      self.path_entry.insert(0, self.file_path)
      self.path_entry.config(state="readonly")
      # Reset previous state
      self.reset_outputs()

  def reset_outputs(self):
    """Reset outputs when a new file or analysis is processed."""
    self.df = None
    self.report_df = None
    self.text_cols = []
    self.numeric_cols = []
    self.groupby_combo["values"] = []
    self.value_combo["values"] = []
    self.groupby_combo.set("")
    self.value_combo.set("")

    # Clear table
    self.tree.delete(*self.tree.get_children())
    self.tree["columns"] = ()

    # Clear chart canvas if present
    if self.canvas:
      self.canvas.get_tk_widget().destroy()
      self.canvas = None
    if self.current_chart_fig:
      plt.close(self.current_chart_fig)
      self.current_chart_fig = None

    # Reset chart placeholder
    for widget in self.chart_display_frame.winfo_children():
      widget.destroy()
    self.chart_placeholder = ttk.Label(
        self.chart_display_frame,
        text="Generate a report first, then click 'Preview Chart' to visualize results here.",
        anchor="center",
    )
    self.chart_placeholder.pack(fill="both", expand=True)

  def read_dataset(self):
    """Read the full dataset, count rows/cols, detect column types."""
    if not self.file_path:
      messagebox.showerror(
          "Error", "Please browse and select a file first before reading."
      )
      return

    try:
      file_ext = os.path.splitext(self.file_path)[1].lower()
      if file_ext == ".csv":
        self.df = pd.read_csv(self.file_path)
      elif file_ext in [".xlsx", ".xls"]:
        self.df = pd.read_excel(self.file_path)
      else:
        messagebox.showerror(
            "Error", "Unsupported file format. Please select CSV or Excel."
        )
        return

      # Reset previous reports/charts on new read
      self.report_df = None
      if self.canvas:
        self.canvas.get_tk_widget().destroy()
        self.canvas = None

      total_rows = self.df.shape[0]
      total_cols = self.df.shape[1]
      all_columns = list(self.df.columns)

      # Dynamic Column Detection
      # Text columns: object, category, string dtypes
      self.text_cols = self.df.select_dtypes(
          include=["object", "category", "string"]
      ).columns.tolist()

      # Numeric columns: int, float, or numeric-looking text converted or detected
      numeric_detected = self.df.select_dtypes(
          include=["number"]
      ).columns.tolist()

      # Also check object columns that can be safely coerced to numeric
      for col in self.df.select_dtypes(include=["object"]).columns:
        converted = pd.to_numeric(self.df[col], errors="coerce")
        if converted.notnull().sum() > 0.8 * len(self.df) and col not in numeric_detected:
          numeric_detected.append(col)

      self.numeric_cols = numeric_detected

      # Update Info Label
      info_text = (
          f"📁 Loaded File: {os.path.basename(self.file_path)}\n"
          f"📊 Total Rows: {total_rows:,}  |  Total Columns: {total_cols}\n"
          f"📑 Headings: {', '.join(all_columns)}"
      )
      self.info_label_var.set(info_text)

      # Populate Dropdowns
      self.groupby_combo["values"] = self.text_cols
      self.value_combo["values"] = self.numeric_cols

      if self.text_cols:
        self.groupby_combo.current(0)
      if self.numeric_cols:
        self.value_combo.current(0)

      messagebox.showinfo(
          "Success",
          f"Dataset successfully read!\nDetected {len(self.text_cols)} text"
          f" columns and {len(self.numeric_cols)} numeric columns.",
      )

    except Exception as e:
      messagebox.showerror(
          "Read Error", f"Failed to read the file.\nDetails: {str(e)}"
      )

  def preview_report(self):
    """Apply GroupBy + selected aggregation, sort descending, display in Treeview."""
    if self.df is None:
      messagebox.showerror(
          "Error", "No dataset loaded. Please click 'Read Dataset' first."
      )
      return

    group_col = self.groupby_combo.get()
    agg_meth = self.agg_combo.get()
    val_col = self.value_combo.get()

    if not group_col or not agg_meth or not val_col:
      messagebox.showerror(
          "Error",
          "Please ensure Group By, Aggregation Method, and Value Column are"
          " all selected.",
      )
      return

    try:
      # Handle 'average' alias for 'mean'
      method = "mean" if agg_meth == "average" else agg_meth

      # Ensure value column is numeric for calculations if possible
      if val_col in self.df.columns and not pd.api.types.is_numeric_dtype(
          self.df[val_col]
      ):
        self.df[val_col] = pd.to_numeric(self.df[val_col], errors="coerce")

      # Perform GroupBy and Aggregation
      grouped = (
          self.df.groupby(group_col)[val_col]
          .agg(method)
          .reset_index(name=f"{val_col}_{agg_meth}")
      )

      # Sort in descending order based on the aggregated value column
      sort_col = f"{val_col}_{agg_meth}"
      self.report_df = grouped.sort_values(by=sort_col, ascending=False)

      # Display in Treeview
      self.display_report_in_treeview()

    except Exception as e:
      messagebox.showerror(
          "Processing Error",
          f"An error occurred while building the report:\n{str(e)}",
      )

  def display_report_in_treeview(self):
    """Populate the Tkinter Treeview widget with report_df data."""
    # Clear previous treeview contents
    self.tree.delete(*self.tree.get_children())

    if self.report_df is None or self.report_df.empty:
      return

    # Configure columns
    columns = list(self.report_df.columns)
    self.tree["columns"] = columns
    self.tree["show"] = "headings"

    for col in columns:
      self.tree.heading(col, text=str(col), anchor="w")
      self.tree.column(col, anchor="w", width=150, stretch=True)

    # Insert rows
    for _, row in self.report_df.iterrows():
      values = [
          f"{val:,.2f}" if isinstance(val, (int, float)) else str(val)
          for val in row
      ]
      self.tree.insert("", "end", values=values)

  def export_report(self):
    """Export the generated report automatically into the same folder as the input file."""
    if self.report_df is None or self.report_df.empty:
      messagebox.showerror(
          "Error",
          "No report data available. Please click 'Preview Report' first.",
      )
      return

    if not self.file_path:
      messagebox.showerror("Error", "Input file path is missing.")
      return

    input_dir = os.path.dirname(self.file_path)
    base_name = os.path.splitext(os.path.basename(self.file_path))[0]
    export_format = self.export_format_combo.get()

    try:
      if "Excel" in export_format:
        out_path = os.path.join(input_dir, f"{base_name}_report.xlsx")
        self.report_df.to_excel(out_path, index=False)
      else:
        out_path = os.path.join(input_dir, f"{base_name}_report.csv")
        self.report_df.to_csv(out_path, index=False)

      messagebox.showinfo(
          "Export Successful",
          f"Report successfully exported to:\n{out_path}",
      )
    except Exception as e:
      messagebox.showerror(
          "Export Error", f"Failed to export report.\nDetails: {str(e)}"
      )

  def preview_chart(self):
    """Generate and display the selected chart using report data inside the GUI."""
    if self.report_df is None or self.report_df.empty:
      messagebox.showerror(
          "Error",
          "No report data found. Please generate the report in Tab 1 first.",
      )
      return

    chart_type = self.chart_type_combo.get()
    if not chart_type:
      messagebox.showerror("Error", "Please select a chart type.")
      return

    try:
      # Clear previous chart canvas
      if self.canvas:
        self.canvas.get_tk_widget().destroy()
        self.canvas = None
      if self.current_chart_fig:
        plt.close(self.current_chart_fig)
        self.current_chart_fig = None

      for widget in self.chart_display_frame.winfo_children():
        widget.destroy()

      # Extract x and y data (top 15 rows max for clean visualization)
      plot_data = self.report_df.head(15)
      x_col = plot_data.columns[0]
      y_col = plot_data.columns[1]

      fig, ax = plt.subplots(figsize=(9, 5), constrained_layout=True)

      x_vals = plot_data[x_col].astype(str).tolist()
      y_vals = plot_data[y_col].tolist()

      if chart_type == "Bar chart":
        ax.barh(x_vals[::-1], y_vals[::-1], color="#4C72B0")
        ax.set_xlabel(y_col)
        ax.set_ylabel(x_col)
      elif chart_type == "Column chart":
        ax.bar(x_vals, y_vals, color="#4C72B0")
        ax.set_ylabel(y_col)
        plt.xticks(rotation=45, ha="right")
      elif chart_type == "Line chart":
        ax.plot(
            x_vals,
            y_vals,
            marker="o",
            color="#4C72B0",
            linewidth=2,
            markersize=6,
        )
        ax.set_ylabel(y_col)
        plt.xticks(rotation=45, ha="right")
      elif chart_type == "Pie chart":
        # For pie chart, limit to top 8 for readability
        pie_data = plot_data.head(8)
        ax.pie(
            pie_data[y_col],
            labels=pie_data[x_col].astype(str),
            autopct="%1.1f%%",
            startangle=140,
        )
        ax.axis("equal")

      ax.set_title(f"{chart_type}: {y_col} by {x_col}", fontsize=12, pad=10)

      self.current_chart_fig = fig

      # Embed matplotlib figure into Tkinter window
      self.canvas = FigureCanvasTkAgg(fig, master=self.chart_display_frame)
      self.canvas.draw()
      self.canvas.get_tk_widget().pack(fill="both", expand=True)

    except Exception as e:
      messagebox.showerror(
          "Charting Error",
          f"Failed to generate chart visualization.\nDetails: {str(e)}",
      )

  def export_chart(self):
    """Export the current chart as a PNG image into the input file folder."""
    if self.current_chart_fig is None:
      messagebox.showerror(
          "Error", "No chart preview available to export. Preview a chart first."
      )
      return

    if not self.file_path:
      messagebox.showerror("Error", "Input file path is missing.")
      return

    input_dir = os.path.dirname(self.file_path)
    base_name = os.path.splitext(os.path.basename(self.file_path))[0]
    chart_type_clean = self.chart_type_combo.get().lower().replace(" ", "_")
    out_path = os.path.join(input_dir, f"{base_name}_{chart_type_clean}.png")

    try:
      self.current_chart_fig.savefig(out_path, dpi=300, bbox_inches="tight")
      messagebox.showinfo(
          "Chart Export Successful", f"Chart successfully saved to:\n{out_path}"
      )
    except Exception as e:
      messagebox.showerror(
          "Export Error", f"Failed to export chart image.\nDetails: {str(e)}"
      )


if __name__ == "__main__":
  root = tk.Tk()
  app = CorporateAnalyzerApp(root)
  root.mainloop()