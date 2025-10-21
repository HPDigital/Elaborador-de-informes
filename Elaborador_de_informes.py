"""
Elaborador_de_informes
"""

import pandas as pd
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_BREAK

# Define the path to the uploaded file
file_path = r"C:\Users\HP\Desktop\EDIFICIO JUAN BOSCO\EXPENSAS\EXPENSAS CON CONCILIACION BANCARIA\INFOMRE DE ADEUDOS PYTHON.xlsx"

# Load the Excel sheets into a dictionary of DataFrames
sheets = {"AGUA": "Agua_df", "EXPENSAS": "Expensas_df", "EXTRACTO": "Extracto_df"}
data_frames = {name: pd.read_excel(file_path, sheet_name=sheet) for sheet, name in sheets.items()}

# Extract DataFrames from the dictionary
Agua_df = data_frames["Agua_df"]
Expensas_df = data_frames["Expensas_df"]
Extracto_df = data_frames["Extracto_df"]

# List of department codes
department_codes = [
    "T1", "T2", "T3", "T4", "T5",
    "1A", "1B", "1C", "1D", "1E",
    "2A", "2B", "2C", "2D", "2E",
    "3A", "3B", "3C", "3D", "3E",
    "4A", "4B", "4C", "4D", "4E",
    "5A", "5B", "5C", "5D", "5E",
    "6A", "6B", "6C", "6D", "6E",
    "7A", "7B", "7C", "7D", "7E",
    "8A", "8B", "8C", "8D", "8E",
    "9A", "9B", "9C", "9D", "9E"
]

# Filter data by department code
def filter_by_department(df, code):
    return df[df["Departamento"] == code].reset_index(drop=True)

# Add a page break to the document
def add_page_break(doc):
    paragraph = doc.add_paragraph()
    run = paragraph.add_run()
    run.add_break(WD_BREAK.PAGE)

# Set font size for all paragraphs in a document
def set_font_size(doc, size):
    for paragraph in doc.paragraphs:
        for run in paragraph.runs:
            run.font.size = Pt(size)

# Adjust margins of the document
def set_narrow_margins(doc):
    sections = doc.sections
    for section in sections:
        section.top_margin = Cm(1)
        section.bottom_margin = Cm(1)
        section.left_margin = Cm(1)
        section.right_margin = Cm(1)

# Create a Word document for all reports
doc = Document()
doc.add_heading("Reporte Consolidado de Todas las Unidades Habitacionales", level=1)

# Function to create a report for a single department
def create_report(department_code):
    Agua_filtered = filter_by_department(Agua_df, department_code)
    Expensas_filtered = filter_by_department(Expensas_df, department_code)
    Extracto_filtered = filter_by_department(Extracto_df, department_code)

    # Format specific columns
    if "Fecha" in Extracto_filtered:
        Extracto_filtered["Fecha"] = pd.to_datetime(Extracto_filtered["Fecha"], errors="coerce").dt.strftime('%d/%m/%Y')

    if "Hora" in Extracto_filtered:
        Extracto_filtered["Hora"] = pd.to_timedelta(Extracto_filtered["Hora"], errors="coerce")
        Extracto_filtered["Hora"] = Extracto_filtered["Hora"].apply(lambda x: f"{x.components.hours:02}:{x.components.minutes:02}" if pd.notnull(x) else None)

    if "Nota" in Extracto_filtered:
        Extracto_filtered["Nota"] = Extracto_filtered["Nota"].astype(str).str[:20]

    if "Monto" in Expensas_filtered:
        Expensas_filtered["Monto"] = Expensas_filtered["Monto"].apply(lambda x: round(float(x), 2) if pd.notnull(x) else 0)

    if "Monto" in Agua_filtered:
        Agua_filtered["Monto"] = Agua_filtered["Monto"].apply(lambda x: round(float(x), 2) if pd.notnull(x) else 0)

    if "Total Deuda Consumo" in Agua_filtered:
        Agua_filtered["Total Deuda Consumo"] = Agua_filtered["Total Deuda Consumo"].apply(lambda x: round(float(x), 2) if pd.notnull(x) else 0)

    # Drop unnecessary columns for display purposes
    Extracto_display = Extracto_filtered.drop(columns=["Transacción", "Saldo"], errors="ignore")

    # Calculate totals and balance
    Total_depositos = Extracto_filtered["Monto"].sum() if "Monto" in Extracto_filtered else 0
    Total_agua = Agua_filtered.get("Total Deuda Consumo", Agua_filtered.get("Monto", pd.Series(dtype='float64'))).sum()
    Total_expensas = Expensas_filtered["Monto"].sum() if "Monto" in Expensas_filtered else 0
    Balance = Total_depositos - Total_agua - Total_expensas

    # Add data to the consolidated document
    doc.add_heading(f"Unidad Habitacional {department_code}", level=2)

    # Function to add a DataFrame as a table in the Word document
    def add_dataframe_to_doc(df, title):
        doc.add_heading(title, level=3)
        if not df.empty:
            table = doc.add_table(rows=1, cols=len(df.columns))
            table.style = 'Table Grid'
            for i, col_name in enumerate(df.columns):
                table.rows[0].cells[i].text = str(col_name)

            for _, row in df.iterrows():
                cells = table.add_row().cells
                for i, value in enumerate(row):
                    cells[i].text = str(value) if pd.notnull(value) else ""
        else:
            doc.add_paragraph("No hay datos disponibles para el departamento.")

    # Function to add text to the document
    def add_text_to_doc(message, value=None, add_break=False):
        if value is not None:
            try:
                paragraph = doc.add_paragraph(f"{message} {float(value):.2f} Bs.")
            except ValueError:
                paragraph = doc.add_paragraph(f"{message} {value} (dato no numérico)")
        else:
            paragraph = doc.add_paragraph(message)
        if add_break:
            run = paragraph.add_run()
            run.add_break(WD_BREAK.PAGE)

    add_dataframe_to_doc(Extracto_display, "Extractos Bancarios")
    add_text_to_doc("El total de los depósitos en favor del edificio suman:", Total_depositos)
    add_dataframe_to_doc(Agua_filtered, "El detalle del Agua es")
    add_text_to_doc("El total, en bolivianos del consumo de agua suma:", Total_agua)
    add_dataframe_to_doc(Expensas_filtered, "Expensas")
    add_text_to_doc("Las Expensas suman:", Total_expensas)

    add_text_to_doc(f"El balance se calcula sumando todos los aportes ({Total_depositos:.2f} Bs.), restando el consumo de agua ({Total_agua:.2f} Bs.) y las expensas mensuales ({Total_expensas:.2f} Bs.).")
    add_text_to_doc(f"El balance de aportes y gastos de la unidad habitacional {department_code} es de:", Balance)
    add_text_to_doc("Si el balance resulta POSITIVO significa que el propietario tiene ese monto a su favor, pero si el balance es NEGATIVO, significa que el propietario ADEUDA ese monto al edificio.", add_break=True)

# Generate reports for all departments
for code in department_codes:
    create_report(code)

# Set narrow margins and font size
set_narrow_margins(doc)
set_font_size(doc, 12)

# Save the consolidated document
output_path = r"C:\Users\HP\Desktop\EDIFICIO JUAN BOSCO\EXPENSAS\Reporte_Consolidado.docx"
doc.save(output_path)
print(f"Documento consolidado generado y guardado en: {output_path}")


if __name__ == "__main__":
    pass
