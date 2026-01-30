# RepWri.py
# A Python script that analyzes data from CSV, Excel, and Word files and generates a professional PDF report.
# Libraries: pandas, matplotlib, seaborn, fpdf, python-docx, textblob

import pandas as pd
import matplotlib.pyplot as plt
import seaborn as sns
from fpdf import FPDF 
import os
from datetime import datetime
import tkinter as tk
from tkinter import filedialog
import sys
from docx import Document # For Word document processing
from textblob import TextBlob # For sentiment analysis

# --- Configuration & Setup ---
CHART_FILE = 'revenue_chart.png'

# Column Mappings (Change these to match your CSV structure)
COL_DATE = 'Date'
COL_SERVICE = 'Service'
COL_COST = 'Cost'
COL_CUSTOMER = 'Customer'

# Report Settings
REPORT_TITLE = 'EXECUTIVE DATA REPORT'

# Ensure fonts and aesthetics are set
sns.set_theme(style="whitegrid")


# --- Step 1: File Selection ---
def get_input_file():
    root = tk.Tk()
    root.withdraw()
    file_path = filedialog.askopenfilename(
        title="Select Data File",
        filetypes=[
            ("All Compatible Files", "*.csv *.xlsx *.xls *.docx"),
            ("CSV files", "*.csv"), 
            ("Excel files", "*.xlsx *.xls"),
            ("Word documents", "*.docx"),
            ("All files", "*.*")
        ]
    )
    root.destroy()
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


# --- Main Logic ---
def main():
    input_file = get_input_file()
    if not input_file:
        print("No input file selected. Exiting.")
        return

    print("Starting Data Analysis Engine...")

    output_file = "Analysis_Report.pdf" # Default if get_save_path fails or user cancels
    # To keep it simple for now, we'll use a dialog if possible
    try:
        root = tk.Tk()
        root.withdraw()
        output_file = filedialog.asksaveasfilename(
            title="Save Report As",
            defaultextension=".pdf",
            filetypes=[("PDF files", "*.pdf")],
            initialfile="Analysis_Report.pdf"
        )
        root.destroy()
    except:
        pass

    if not output_file:
        print("No output location selected. Exiting.")
        return

    # 3. Analyze Data
    results = analyze_data(input_file)
    if not results:
        return
        
    data_df, data_analysis = results
    
    # 4. Create Visuals (Only if we have a dataframe with data)
    has_visuals = False
    if data_df is not None and not data_df.empty and 'service_revenue' in data_analysis:
        print(f"Data loaded from {input_file}. Creating visualizations...")
        create_visuals(data_df, data_analysis)
        has_visuals = True
    
    # 5. Generate Report
    print("Compiling PDF report...")
    generate_report(data_df, data_analysis, output_file, has_visuals)
    
    # Cleanup temp files
    if os.path.exists(CHART_FILE):
        os.remove(CHART_FILE)
    print("Done!")


# --- Helper: Word Doc Data Extraction ---
def extract_docx_data(file_path):
    doc = Document(file_path)
    
    # 1. Table Analysis (Structured)
    all_data = []
    for table in doc.tables:
        for i, row in enumerate(table.rows):
            text = [cell.text.strip() for cell in row.cells]
            if i == 0: # Assume first row is header if it contains our keywords
                headers = text
            else:
                all_data.append(text)
    
    df = pd.DataFrame(all_data)
    # Simple heuristic to find columns if they match our expected names
    # (In a real scenario, we'd need more robust mapping or user input)
    if not df.empty and len(df.columns) >= 3:
        # Placeholder column names for now
        df.columns = [COL_DATE, COL_SERVICE, COL_COST, COL_CUSTOMER][:len(df.columns)]
    
    # 2. Text Analysis (Unstructured)
    full_text = "\n".join([para.text for para in doc.paragraphs])
    blob = TextBlob(full_text)
    
    text_stats = {
        'word_count': len(full_text.split()),
        'sentiment': blob.sentiment.polarity, # -1 to 1
        'subjectivity': blob.sentiment.subjectivity, # 0 to 1
        'summary': str(blob.sentences[:3]) if len(blob.sentences) > 0 else "No text found."
    }
    
    return df, text_stats


# --- Step 2: Data Ingestion & Analysis ---
def analyze_data(file_path):
    if not os.path.exists(file_path):
        print(f"Error: {file_path} not found.")
        return None

    df = None
    text_analysis = None

    # Load data based on extension
    if file_path.endswith('.csv'):
        df = pd.read_csv(file_path)
    elif file_path.endswith(('.xlsx', '.xls')):
        df = pd.read_excel(file_path)
    elif file_path.endswith('.docx'):
        df, text_analysis = extract_docx_data(file_path)
    else:
        print(f"Error: Unsupported file format {file_path}")
        return None

    # Process DataFrame if it exists
    analysis = {}
    if df is not None and not df.empty:
        try:
            # Basic cleanup
            df[COL_DATE] = pd.to_datetime(df[COL_DATE], dayfirst=True, errors='coerce') 
            df = df.dropna(subset=[COL_DATE, COL_SERVICE]) 
            df[COL_COST] = pd.to_numeric(df[COL_COST], errors='coerce').fillna(0) 
            
            # Analysis
            analysis['total_revenue'] = df[COL_COST].sum() 
            analysis['avg_transaction'] = df[COL_COST].mean()
            analysis['top_service'] = df.groupby(COL_SERVICE)[COL_COST].sum().idxmax()
            analysis['top_service_val'] = df.groupby(COL_SERVICE)[COL_COST].sum().max()
            analysis['service_counts'] = df[COL_SERVICE].value_counts()
            analysis['service_revenue'] = df.groupby(COL_SERVICE)[COL_COST].sum().reset_index()
            
            # Identify a "Key Insight"
            if COL_CUSTOMER in df.columns:
                best_customer = df.groupby(COL_CUSTOMER)[COL_COST].sum().idxmax() 
                analysis['insight'] = f"The most valuable customer this period was {best_customer}, contributing significantly to revenue."
            else:
                analysis['insight'] = f"The most successful service was {analysis['top_service']}."
        except Exception as e:
            print(f"Warning: Could not process table data fully: {e}")

    # Add text analysis to the dictionary
    if text_analysis:
        analysis['text_stats'] = text_analysis

    return df, analysis

# --- Step 3: Visualization Handling ---
def create_visuals(df, analysis):
    plt.figure(figsize=(10, 6))
    order = analysis['service_revenue'].sort_values(COL_COST, ascending=False)[COL_SERVICE]
    sns.barplot(data=analysis['service_revenue'], x=COL_SERVICE, y=COL_COST, palette='viridis', order=order)
    plt.title('Revenue by Service Category', fontsize=16, pad=20)
    plt.ylabel('Total Revenue ($)', fontsize=12)
    plt.xlabel('Service Type', fontsize=12)
    plt.tight_layout()
    plt.savefig(CHART_FILE, dpi=300)
    plt.close()

# --- Step 4: PDF Generation ---
class ProfessionalReport(FPDF):
    def header(self):
        self.set_fill_color(41, 128, 185)
        self.rect(0, 0, 210, 40, 'F')
        self.set_text_color(255, 255, 255)
        self.set_font('Arial', 'B', 24)
        self.cell(0, 20, REPORT_TITLE, ln=True, align='C')
        self.set_font('Arial', 'I', 10)
        self.cell(0, 5, f'Generated on: {datetime.now().strftime("%Y-%m-%d %H:%M")}', ln=True, align='C')
        self.ln(15)

    def footer(self):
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

def generate_report(df, analysis, output_file, has_visuals):
    pdf = ProfessionalReport()
    pdf.add_page()
    
    # 1. Executive Summary / Text Analysis
    pdf.chapter_title('1. Document Analysis')
    
    if 'text_stats' in analysis:
        stats = analysis['text_stats']
        sentiment_label = "Positive" if stats['sentiment'] > 0 else "Negative" if stats['sentiment'] < 0 else "Neutral"
        docx_summary = (
            f"Word Count: {stats['word_count']} words\n"
            f"Tone/Sentiment: {sentiment_label} ({stats['sentiment']:.2f})\n"
            f"Subjectivity: {stats['subjectivity']:.2f} (0=Objective, 1=Subjective)\n\n"
            f"Content Preview:\n{stats['summary']}"
        )
        pdf.chapter_body(docx_summary)
    
    if 'total_revenue' in analysis:
        summary = (
            f"Financial Summary: Total revenue generated stands at ${analysis['total_revenue']:.2f}, "
            f"with an average transaction value of ${analysis['avg_transaction']:.2f}.\n"
            f"Top Performer: The '{analysis['top_service']}' category contributed ${analysis['top_service_val']:.2f}."
        )
        pdf.chapter_body(summary) 
    
    # 2. Visual Analysis
    if has_visuals:
        pdf.chapter_title('2. Revenue Visualization')
        pdf.image(CHART_FILE, x=15, y=pdf.get_y(), w=180)
        pdf.ln(100) 
    
    # 3. Key Insights
    if 'insight' in analysis:
        pdf.chapter_title('3. Business Insights')
        pdf.chapter_body(analysis['insight'])
    
    # 4. Detailed Audit Table
    if df is not None and not df.empty:
        pdf.add_page()
        pdf.chapter_title('4. Detailed Transaction Log')
        
        pdf.set_fill_color(240, 240, 240)
        pdf.set_font('Arial', 'B', 10)
        # Use columns available in df
        cols = df.columns.tolist()
        width = 190 / len(cols)
        
        for col in cols:
            pdf.cell(width, 10, str(col), border=1, fill=True, align='C')
        pdf.ln()
        
        pdf.set_font('Arial', '', 9)
        for _, row in df.head(50).iterrows(): # Limit to first 50 for formatting
            for col in cols:
                val = str(row[col])
                if len(val) > 30: val = val[:27] + "..."
                pdf.cell(width, 8, val, border=1)
            pdf.ln()

    # Save Output
    pdf.output(output_file)
    print(f"Report generated successfully: {output_file}") 


if __name__ == "__main__":
    main()
