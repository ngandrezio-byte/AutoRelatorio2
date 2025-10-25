#!/usr/bin/env python3
"""
AutoRelatorio_v1.py
Simple GUI tool for Windows to:
- Select a PDF (sales report)
- Enter start and end date (YYYY-MM-DD)
- Extract items (reconstructs split dates like "2025-10-" + "07")
- Separate Bebidas / Comidas automatically by keywords
- Export Excel files and a PDF summary in the same folder as the chosen PDF

Dependencies:
    pip install pdfplumber pandas openpyxl reportlab

How to convert to .exe (optional):
    pip install pyinstaller
    pyinstaller --onefile --noconsole AutoRelatorio_v1.py
"""

import tkinter as tk
from tkinter import filedialog, messagebox
import pdfplumber
import pandas as pd
import re
import os
from datetime import datetime
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet

# Beverage keywords (uppercase comparisons)
BEVERAGE_KEYWORDS = [
    "COCA", "COLA", "CERVEJA", "CUCA", "FINO", "SUMOL", "SPRITE", "FANTA",
    "AGUA", "ÁGUA", "SUMO", "CIDER", "VINHO", "WHISKY", "GARRAFA", "LATA", "REFRIGERANTE", "EKA"
]

date_prefix_pattern = re.compile(r"(20\d{2}-\d{2}-)")
day_pattern = re.compile(r"^\s*(\d{2})\s*$")
line_pattern = re.compile(r"^\s*(\d+)\s+(.+?)\s+(\d+(?:\.\d+)?)\s*$")  # code desc qty (qty could be integer or float)

def extract_records_from_pdf(path):
    records = []
    current_date = None
    prefix = None
    waiting_day = False
    with pdfplumber.open(path) as pdf:
        for page in pdf.pages:
            text = page.extract_text()
            if not text:
                continue
            lines = text.splitlines()
            for line in lines:
                # detect prefix like "2025-10-"
                p = date_prefix_pattern.search(line)
                if p:
                    prefix = p.group(1)
                    waiting_day = True
                    continue
                if waiting_day:
                    d = day_pattern.search(line)
                    if d and prefix:
                        day = d.group(1)
                        try:
                            # construct date string like 2025-10-07
                            current_date = prefix + day
                        except Exception:
                            current_date = None
                    waiting_day = False
                    continue
                # match item lines
                m = line_pattern.match(line)
                if m and current_date:
                    code, desc, qty = m.groups()
                    # Normalize description spacing
                    desc = " ".join(desc.split())
                    try:
                        qty_val = float(qty)
                    except:
                        try:
                            qty_val = float(qty.replace(",", "."))
                        except:
                            qty_val = 1.0
                    records.append([current_date, code.strip(), desc.strip(), qty_val])
    df = pd.DataFrame(records, columns=["Data", "Código", "Descrição", "Quantidade"])
    return df

def is_beverage(desc):
    d = desc.upper()
    return any(k in d for k in BEVERAGE_KEYWORDS)

def generate_reports(df_range, out_folder, base_name):
    # group and sum
    df_range['Tipo'] = df_range['Descrição'].apply(lambda x: "Bebida" if is_beverage(x) else "Comida")
    bebidas = df_range[df_range['Tipo']=="Bebida"].groupby("Descrição")["Quantidade"].sum().reset_index().sort_values("Quantidade", ascending=False)
    comidas = df_range[df_range['Tipo']=="Comida"].groupby("Descrição")["Quantidade"].sum().reset_index().sort_values("Quantidade", ascending=False)
    # Save Excel
    path_bebidas = os.path.join(out_folder, f"{base_name}_Bebidas.xlsx")
    path_comidas = os.path.join(out_folder, f"{base_name}_Comidas.xlsx")
    bebidas.to_excel(path_bebidas, index=False)
    comidas.to_excel(path_comidas, index=False)
    # Create PDF summary
    output_pdf = os.path.join(out_folder, f"{base_name}_Resumo.pdf")
    doc = SimpleDocTemplate(output_pdf, pagesize=A4)
    styles = getSampleStyleSheet()
    elements = []
    elements.append(Paragraph(f"Relatório: {base_name}", styles['Title']))
    elements.append(Spacer(1,12))
    elements.append(Paragraph("Bebidas", styles['Heading2']))
    if not bebidas.empty:
        tb = [bebidas.columns.tolist()] + bebidas.values.tolist()
        table = Table(tb, repeatRows=1)
        table.setStyle(TableStyle([('BACKGROUND',(0,0),(-1,0),colors.lightblue),('GRID',(0,0),(-1,-1),0.5,colors.black)]))
        elements.append(table)
    else:
        elements.append(Paragraph("Nenhuma bebida encontrada neste intervalo.", styles['Normal']))
    elements.append(Spacer(1,12))
    elements.append(Paragraph("Comidas", styles['Heading2']))
    if not comidas.empty:
        tc = [comidas.columns.tolist()] + comidas.values.tolist()
        tablec = Table(tc, repeatRows=1)
        tablec.setStyle(TableStyle([('BACKGROUND',(0,0),(-1,0),colors.lightgreen),('GRID',(0,0),(-1,-1),0.5,colors.black)]))
        elements.append(tablec)
    else:
        elements.append(Paragraph("Nenhuma comida encontrada neste intervalo.", styles['Normal']))
    doc.build(elements)
    return path_bebidas, path_comidas, output_pdf

# GUI
class App:
    def __init__(self, master):
        self.master = master
        master.title("AutoRelatório - Simples (07-14 etc)")
        master.geometry("520x220")
        # Widgets
        tk.Label(master, text="PDF:").grid(row=0, column=0, sticky="w", padx=8, pady=8)
        self.pdf_entry = tk.Entry(master, width=50)
        self.pdf_entry.grid(row=0, column=1, padx=2)
        tk.Button(master, text="Escolher PDF", command=self.choose_pdf).grid(row=0, column=2, padx=6)
        tk.Label(master, text="Data Inicial (YYYY-MM-DD):").grid(row=1, column=0, sticky="w", padx=8, pady=8)
        self.start_entry = tk.Entry(master, width=20)
        self.start_entry.grid(row=1, column=1, sticky="w")
        tk.Label(master, text="Data Final (YYYY-MM-DD):").grid(row=2, column=0, sticky="w", padx=8, pady=8)
        self.end_entry = tk.Entry(master, width=20)
        self.end_entry.grid(row=2, column=1, sticky="w")
        self.run_btn = tk.Button(master, text="Gerar Relatório", command=self.run)
        self.run_btn.grid(row=4, column=1, pady=16)
        tk.Button(master, text="Sair", command=master.quit).grid(row=4, column=2, pady=16)

    def choose_pdf(self):
        path = filedialog.askopenfilename(filetypes=[("PDF files","*.pdf")])
        if path:
            self.pdf_entry.delete(0, tk.END)
            self.pdf_entry.insert(0, path)
            # set defaults for dates if possible
            # no auto-fill

    def run(self):
        pdf_path = self.pdf_entry.get().strip()
        start = self.start_entry.get().strip()
        end = self.end_entry.get().strip()
        if not pdf_path or not os.path.exists(pdf_path):
            messagebox.showerror("Erro", "Escolha um ficheiro PDF válido.")
            return
        try:
            # validate dates
            sd = datetime.strptime(start, "%Y-%m-%d").date()
            ed = datetime.strptime(end, "%Y-%m-%d").date()
            if sd > ed:
                messagebox.showerror("Erro", "Data inicial maior que data final.")
                return
        except Exception as e:
            messagebox.showerror("Erro", "Formate as datas como YYYY-MM-DD. Ex: 2025-10-07")
            return
        # process
        try:
            df = extract_records_from_pdf(pdf_path)
            if df.empty:
                messagebox.showinfo("Resultado", "Nenhum registo extraído do PDF.")
                return
            mask = (df["Data"] >= start) & (df["Data"] <= end)
            df_range = df[mask].copy()
            if df_range.empty:
                messagebox.showinfo("Resultado", f"Nenhum registo entre {start} e {end}.")
                return
            out_folder = os.path.dirname(pdf_path)
            base_name = f"Relatorio_{start}_a_{end}"
            path_bebidas, path_comidas, output_pdf = generate_reports(df_range, out_folder, base_name)
            messagebox.showinfo("Sucesso", f"Relatórios gerados:\n{os.path.basename(path_bebidas)}\n{os.path.basename(path_comidas)}\n{os.path.basename(output_pdf)}\n\nNa pasta: {out_folder}")
        except Exception as e:
            messagebox.showerror("Erro", f"Ocorreu um erro:\n{e}")

def main():
    root = tk.Tk()
    app = App(root)
    root.mainloop()

if __name__ == "__main__":
    main()
