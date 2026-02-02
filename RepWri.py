# RepWri.py
# A Python script that analyzes data from CSV, Excel, and Word files and generates a professional PDF report.
# Libraries: pandas, matplotlib, seaborn, fpdf, python-docx, textblob

import pandas as pd # Data processing and analysis
import matplotlib.pyplot as plt # Data visualization
import seaborn as sns # Data visualization
from fpdf import FPDF # PDF generation
import os # File operations
from datetime import datetime # Date and time operations
import tkinter as tk # GUI for file selection
from tkinter import filedialog # GUI for file selection
import sys # System operations
from docx import Document # For Word document processing
from textblob import TextBlob # For sentiment analysis
import sqlite3 # For database connectivity
import json # For JSON file handling

# --- Configuration & Aesthetics ---
sns.set_theme(style="whitegrid", palette="muted") # Set seaborn theme
BAR_CHART_FILE = 'analysis_bar.png' # Bar plot file name
SCATTER_CHART_FILE = 'analysis_scatter.png' # Scatter plot file name
REPORT_TITLE = 'DYNAMIC BUSINESS INTELLIGENCE REPORT' # Report title

class DataEngine: # Core engine for adaptive data processing and cleaning
    """Core engine for adaptive data processing and cleaning."""
    def __init__(self, file_path):
        self.file_path = file_path
        self.df = None
        self.meta = {
            'numeric_cols': [],
            'categorical_cols': [],
            'date_cols': [],
            'potential_target': None
        }

    def load_data(self): # Load data from file
        ext = os.path.splitext(self.file_path)[1].lower()
        try:
            if ext == '.csv':
                self.df = pd.read_csv(self.file_path, low_memory=False)
            elif ext in ['.xlsx', '.xls']:
                self.df = pd.read_excel(self.file_path)
            elif ext == '.json':
                with open(self.file_path, 'r') as f:
                    data = json.load(f)
                    self.df = pd.json_normalize(data) # Handle nested JSON
            elif ext in ['.db', '.sqlite', '.sqlite3']:
                conn = sqlite3.connect(self.file_path)
                # Auto-detect the first table in the database
                cursor = conn.cursor()
                cursor.execute("SELECT name FROM sqlite_master WHERE type='table';")
                tables = cursor.fetchall()
                if not tables: raise ValueError("No tables found in database.")
                self.df = pd.read_sql_query(f"SELECT * FROM {tables[0][0]}", conn)
                conn.close()
            elif ext == '.docx':
                return self.extract_docx_data()
            else:
                raise ValueError(f"Unsupported format: {ext}")
            return True
        except Exception as e:
            print(f"Loading Error: {e}")
            return False

    def clean_and_map(self): # Clean and map data
        if self.df is None or self.df.empty:
            return False

        # 1. Identify and Normalize Dates
        for col in self.df.columns:
            if 'date' in col.lower() or 'hire' in col.lower():
                self.df[col] = pd.to_datetime(self.df[col], errors='coerce')
                self.meta['date_cols'].append(col)

        # 2. Identify and Clean Numerics
        for col in self.df.columns:
            if col in self.meta['date_cols']: continue
            converted = pd.to_numeric(self.df[col], errors='coerce')
            if converted.notnull().mean() > 0.4: 
                self.df[col] = converted.fillna(0)
                if 'salary' in col.lower() or 'revenue' in col.lower():
                    self.df[col] = self.df[col].apply(lambda x: abs(x) if x < 0 else x)
                self.meta['numeric_cols'].append(col)
            else:
                self.meta['categorical_cols'].append(col)

        # 3. Heuristic for Target Metric
        keywords = ['revenue', 'salary', 'cost', 'total', 'count', 'sales']
        for key in keywords:
            matches = [c for c in self.meta['numeric_cols'] if key in c.lower()]
            if matches:
                self.meta['potential_target'] = matches[0]
                break
        if not self.meta['potential_target'] and self.meta['numeric_cols']:
            self.meta['potential_target'] = self.meta['numeric_cols'][0]

        return True

    def extract_docx_data(self): # Extract data from Word document
        doc = Document(self.file_path)
        all_data = []
        for table in doc.tables:
            for i, row in enumerate(table.rows):
                text = [cell.text.strip() for cell in row.cells]
                all_data.append(text)
        
        if all_data:
            self.df = pd.DataFrame(all_data[1:], columns=all_data[0])
        
        full_text = "\n".join([para.text for para in doc.paragraphs])
        blob = TextBlob(full_text)
        self.text_stats = {
            'word_count': len(full_text.split()),
            'sentiment': blob.sentiment.polarity,
            'subjectivity': blob.sentiment.subjectivity,
            'summary': str(blob.sentences[:3]) if len(blob.sentences) > 0 else "No text found."
        }
        return True

# --- Step 1: File Selection ---
def get_input_file(): # Get input file path
    root = tk.Tk()
    root.withdraw()
    file_path = filedialog.askopenfilename(
        title="Select Data File",
        filetypes=[
            ("All Compatible Files", "*.csv *.xlsx *.xls *.docx *.json *.db *.sqlite"),
            ("Data Files", "*.csv *.json"), 
            ("Excel files", "*.xlsx *.xls"),
            ("Database files", "*.db *.sqlite"),
            ("Word documents", "*.docx"),
            ("All files", "*.*")
        ]
    )
    root.destroy() # Close tkinter window
    return file_path

def get_save_path():
    root = tk.Tk()
    root.withdraw()
    file_path = filedialog.asksaveasfilename(
        title="Save Report As",
        defaultextension=".pdf",
        filetypes=[("PDF files", "*.pdf")],
        initialfile="Analysis_Report.pdf"
    )
    root.destroy()
    return file_path

# --- Analysis & Visuals ---
def run_advanced_analysis(engine): # Run advanced analysis
    df = engine.df
    target = engine.meta['potential_target']
    analysis = {
        'total_rows': len(df),
        'metrics': {},
        'insights': [],
        'correlation': None
    }
    
    if target: # If target column exists
        analysis['metrics']['total_sum'] = df[target].sum()
        analysis['metrics']['avg_val'] = df[target].mean()
        
        # 1. Categorical Breakdown
        for cat in engine.meta['categorical_cols']:
            if df[cat].nunique() > 1 and df[cat].nunique() < 25: 
                top_performer = df.groupby(cat)[target].sum().idxmax()
                analysis['insights'].append(f"Performance Leader: '{top_performer}' generated the highest {target} across {cat}.")
                analysis['breakdown'] = df.groupby(cat)[target].sum().sort_values(ascending=False).reset_index()
                analysis['breakdown_col'] = cat
                break
        
        # 2. Correlation Analysis (e.g., Experience vs Salary)
        numeric_others = [c for c in engine.meta['numeric_cols'] if c != target]
        if numeric_others: # If numeric columns exist
            # Pick the most interesting numeric (e.g., experience, count, etc)
            second_metric = numeric_others[0]
            corr_val = df[target].corr(df[second_metric])
            analysis['correlation'] = {
                'col1': second_metric,
                'col2': target,
                'value': corr_val
            }
            strength = "strong" if abs(corr_val) > 0.7 else "moderate" if abs(corr_val) > 0.4 else "weak"
            analysis['insights'].append(f"Statistical Note: There is a {strength} correlation ({corr_val:.2f}) between {second_metric} and {target}.")

        # 3. Temporal Trends
        if engine.meta['date_cols']:
            date_col = engine.meta['date_cols'][0]
            df['year_month'] = df[date_col].dt.to_period('M')
            trend = df.groupby('year_month')[target].sum().reset_index()
            # Heuristic for growth
            if len(trend) > 1:
                growth = ((trend[target].iloc[-1] - trend[target].iloc[0]) / trend[target].iloc[0]) * 100
                analysis['insights'].append(f"Trend Analysis: Data shows a {growth:.1f}% change in {target} over the tracked period.")

    if hasattr(engine, 'text_stats'):
        analysis['text_stats'] = engine.text_stats
        
    return analysis

def create_dynamic_visuals(engine, analysis):
    visuals_created = []
    
    # 1. Bar Chart: Categorical Distribution
    if 'breakdown' in analysis: # If breakdown exists
        plt.figure(figsize=(12, 7))
        target = engine.meta['potential_target']
        cat_col = analysis['breakdown_col']
        data = analysis['breakdown'].head(10)
        
        sns.barplot(data=data, x=cat_col, y=target, hue=cat_col, palette='magma', legend=False)
        plt.title(f'Key Distribution: {target} by {cat_col}', fontsize=18, fontweight='bold', pad=25)
        plt.xticks(rotation=45, ha='right')
        plt.xlabel(cat_col.replace('_', ' ').title(), fontsize=12)
        plt.ylabel(target.replace('_', ' ').title(), fontsize=12)
        plt.tight_layout()
        plt.savefig(BAR_CHART_FILE, dpi=300)
        plt.close()
        visuals_created.append(BAR_CHART_FILE)

    # 2. Scatter Plot: Correlation
    if analysis.get('correlation'): # If correlation exists
        plt.figure(figsize=(12, 7))
        corr = analysis['correlation']
        sns.regplot(data=engine.df, x=corr['col1'], y=corr['col2'], 
                    scatter_kws={'alpha':0.5, 'color':'#2980b9'}, 
                    line_kws={'color':'#c0392b'})
        plt.title(f'Correlation Analysis: {corr["col1"]} vs {corr["col2"]}', fontsize=18, fontweight='bold', pad=25)
        plt.xlabel(corr['col1'].replace('_', ' ').title())
        plt.ylabel(corr['col2'].replace('_', ' ').title())
        plt.tight_layout()
        plt.savefig(SCATTER_CHART_FILE, dpi=300)
        plt.close()
        visuals_created.append(SCATTER_CHART_FILE)
        
    return visuals_created

# --- PDF Generation ---
class ProfessionalReport(FPDF): # PDF report class
    def header(self):
        self.set_fill_color(41, 128, 185)
        self.rect(0, 0, 210, 40, 'F')
        self.set_text_color(255, 255, 255)
        self.set_font('Arial', 'B', 24)
        self.cell(0, 20, REPORT_TITLE, ln=True, align='C')
        self.set_font('Arial', 'I', 10)
        self.cell(0, 5, f'Generated on: {datetime.now().strftime("%Y-%m-%d %H:%M")}', ln=True, align='C')
        self.ln(15)

    def footer(self): # PDF footer
        self.set_y(-15)
        self.set_font('Arial', 'I', 8)
        self.set_text_color(128, 128, 128)
        self.cell(0, 10, f'Page {self.page_no()} | Confidential Business Intelligence', align='C')

    def chapter_title(self, label):
        self.set_font('Arial', 'B', 14)
        self.set_text_color(41, 128, 185)
        self.cell(0, 10, label, ln=True, align='L')
        self.line(self.get_x(), self.get_y(), self.get_x() + 190, self.get_y())
        self.ln(5)

    def chapter_body(self, body):
        self.set_font('Arial', '', 11)
        self.set_text_color(0, 0, 0)
        self.multi_cell(0, 7, body)
        self.ln()

def generate_premium_report(engine, analysis, output_file, visuals): # Generate premium report
    pdf = ProfessionalReport()
    pdf.add_page()
    
    pdf.chapter_title('Executive Overview')
    summary_text = (
        f"This report provides an automated multi-dimensional analysis of '{os.path.basename(engine.file_path)}'. "
        f"The engine processed {analysis['total_rows']:,} records. "
    )
    if 'total_sum' in analysis['metrics']:
        target = engine.meta['potential_target']
        summary_text += (
            f"Key Metric: The total {target} reached {analysis['metrics']['total_sum']:,.2f} "
            f"with an average unit value of {analysis['metrics']['avg_val']:,.2f}."
        )
    pdf.chapter_body(summary_text)

    if analysis['insights']:
        pdf.chapter_title('Strategic Business Insights')
        for insight in analysis['insights']:
            pdf.chapter_body(f"- {insight}")

    # Visualizations
    for img in visuals:
        pdf.add_page()
        title = "Data Distribution" if "bar" in img else "Correlation Analysis"
        pdf.chapter_title(f'Visual Insight: {title}')
        pdf.image(img, x=15, y=pdf.get_y(), w=181)
        pdf.ln(115)

    if 'text_stats' in analysis:
        pdf.add_page()
        pdf.chapter_title('Content & Sentiment Analysis')
        stats = analysis['text_stats']
        sentiment_label = "Positive" if stats['sentiment'] > 0 else "Negative" if stats['sentiment'] < 0 else "Neutral"
        docx_summary = (
            f"Overall Tone: {sentiment_label} (Polarity Score: {stats['sentiment']:.2f})\n"
            f"Subjectivity Level: {stats['subjectivity']:.2f} (0=Fact, 1=Opinion)\n"
            f"Total Word Count: {stats['word_count']}\n"
            f"Core Context Preview: {stats['summary']}"
        )
        pdf.chapter_body(docx_summary)

    pdf.add_page()
    pdf.chapter_title('Raw Data Audit (Core Sample)')
    pdf.set_font('Arial', '', 8)
    cols = engine.df.columns.tolist()[:7] 
    col_width = 190 / len(cols)
    
    pdf.set_fill_color(245, 245, 245)
    pdf.set_font('Arial', 'B', 9)
    for col in cols:
        pdf.cell(col_width, 10, str(col)[:10], border=1, fill=True)
    pdf.ln()
    
    pdf.set_font('Arial', '', 8)
    for _, row in engine.df.head(50).iterrows():
        for col in cols:
            val = str(row[col])
            if len(val) > 15: val = val[:12] + "..."
            pdf.cell(col_width, 8, val, border=1)
        pdf.ln()

    pdf.output(output_file)

def main(): # Main function
    print("Initializing Omni-Analyst Engine...")
    
    # Check for CLI arguments
    if len(sys.argv) > 2:
        input_file = sys.argv[1]
        output_file = sys.argv[2]
    else:
        input_file = get_input_file()
        if not input_file: return
        output_file = get_save_path()
        if not output_file: return

    engine = DataEngine(input_file)
    if not engine.load_data(): return
    
    print(f"Processing {os.path.basename(input_file)}...")
    if not engine.clean_and_map():
        print("Empty or invalid dataset. Exiting.")
        return

    analysis = run_advanced_analysis(engine)

    print("Generating interactive visuals...")
    visuals = create_dynamic_visuals(engine, analysis)
    
    print("Designing PDF report...")
    generate_premium_report(engine, analysis, output_file, visuals)
    
    for v in visuals:
        if os.path.exists(v): os.remove(v)
    print(f"Success! Report ready: {output_file}")

if __name__ == "__main__":
    main()
