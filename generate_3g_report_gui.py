import tkinter as tk
from tkinter import filedialog, messagebox
from tkinter.scrolledtext import ScrolledText
import threading
import pandas as pd
import numpy as np
from openpyxl import Workbook
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.formatting.rule import CellIsRule, DataBarRule, ColorScaleRule
from openpyxl.utils import get_column_letter
import warnings

# ==========================================
# CONFIGURATION DES MAPPINGS ET LOGIQUE 3G
# ==========================================

KPI_MAPPING_MAIN = {
    'Grp_Cell_Availability': 'Availability',
    'Grp_CSSR_CS_CellPCHandUraPCH': 'CSSR CS',
    'Grp_valid_cssr_ps_with_cellpch': 'CSSR PS',
    'grp_3G_Drop_Call_CS': 'DCR CS',
    'grp_3G_Drop Call - HSDPA Data services': 'DCR HSDPA Data',
    'Grp_HSDPA_Avg_Throughput_per_user_(Kbit/s)': 'DL Throughput (Kbit/s)',
    'Grp_HSUPA_Avg_Throughput_per_user_(Kbit/s)': 'HSUPA_Throughput_per_user_(Kbit/s)',
    'grp_traffic_speech_erlangs': 'TRAFFIC CS (Erl)',
    'Grp_Total_Data_Traffic_Vol_DlUL': 'TRAFFIC PS (GB)',
    'Average CPICH ECNO': 'Average of Average CPICH ECNO',
    'Avg UL R99 Load': 'Sum of Avg UL R99 Load',
    'IFHO SR': 'Average of IFHO SR'
}

KPI_MAPPING_HSDPA = {
    'grp_3g_Call_Setup_HSDPA': 'CSSR HSDPA',
    'grp_3G_Call_Setup_HSUPA': 'CSSR HSUPA',
    'SHO SR': 'SHO SR',
    'ORA_3G_TO_2G_HOSR_SPEECH': '3G_TO_2G_HOSR'
}

KPI_ORDER = [
    'Availability', 'CSSR CS', 'CSSR PS', 'DCR CS', 'DCR HSDPA Data',
    'SHO SR', '3G_TO_2G_HOSR', 'DL Throughput (Kbit/s)', 'HSUPA_Throughput_per_user_(Kbit/s)',
    'TRAFFIC CS (Erl)', 'TRAFFIC PS (GB)', 'CSSR HSDPA', 'CSSR HSUPA',
    'Average of Average CPICH ECNO', 'Sum of Avg UL R99 Load', 'Average of IFHO SR'
]

AGG_MAPPING = {}
for kpi in KPI_ORDER:
    if 'TRAFFIC' in kpi or 'Sum' in kpi:
        AGG_MAPPING[kpi] = 'sum'
    else:
        AGG_MAPPING[kpi] = 'mean'

def parse_wbts_name(wbts_name):
    if pd.isna(wbts_name):
        return "Unknown", "Unknown"
    wbts_str = str(wbts_name)
    parts = wbts_str.split('_')
    site_code = f"{parts[0]}_{parts[1]}" if len(parts) >= 2 else wbts_str
    return wbts_str, site_code

def generate_report(input_file, template_file, output_file, log_callback):
    try:
        log_callback(f"Lecture du fichier de donnees brutes (Feuille Principale) :\n{input_file}...\n")
        try:
            df_main = pd.read_excel(input_file, sheet_name='Weekly QoS 3G Dashboard')
        except Exception as e:
            log_callback(f"Tentative de lecture par defaut (onglet 0) car 'Weekly QoS 3G Dashboard' est introuvable...\n")
            df_main = pd.read_excel(input_file, sheet_name=0)

        log_callback(f"Lecture des KPIs specifiques HSDPA (Feuille 'grp_3g_Call_Setup_HSDPA')...\n")
        try:
            df_hsdpa = pd.read_excel(input_file, sheet_name='grp_3g_Call_Setup_HSDPA')
        except Exception as e:
            log_callback(f"Attention: Onglet HSDPA introuvable. Les donnees correspondantes seront vides.\n")
            df_hsdpa = pd.DataFrame()

        log_callback(f"Lecture du fichier Modele pour extraire les Bandes (U21, U9, etc.) :\n{template_file}...\n")
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            df_target = pd.read_excel(template_file, sheet_name='3G', header=None)
            target_bands = dict(zip(df_target.iloc[2:, 3].values, df_target.iloc[2:, 2].values))

        log_callback("Analyse et nettoyage des donnees...\n")
        cols_to_keep_main = ['Period start time', 'WBTS name'] + list(KPI_MAPPING_MAIN.keys())
        cols_to_keep_main = [c for c in cols_to_keep_main if c in df_main.columns]
        df_main = df_main[cols_to_keep_main].copy()
        
        rename_dict_main = {k: v for k, v in KPI_MAPPING_MAIN.items() if k in df_main.columns}
        df_main.rename(columns=rename_dict_main, inplace=True)

        if not df_hsdpa.empty:
            cols_to_keep_hsdpa = ['Period start time', 'WBTS name'] + list(KPI_MAPPING_HSDPA.keys())
            cols_to_keep_hsdpa = [c for c in cols_to_keep_hsdpa if c in df_hsdpa.columns]
            df_hsdpa = df_hsdpa[cols_to_keep_hsdpa].copy()
            rename_dict_hsdpa = {k: v for k, v in KPI_MAPPING_HSDPA.items() if k in df_hsdpa.columns}
            df_hsdpa.rename(columns=rename_dict_hsdpa, inplace=True)
            
            df = pd.merge(df_main, df_hsdpa, on=['Period start time', 'WBTS name'], how='left')
        else:
            df = df_main

        for col in list(rename_dict_main.values()) + list(KPI_MAPPING_HSDPA.values()):
            if col in df.columns:
                df[col] = pd.to_numeric(df[col], errors='coerce')

        df[['Row Labels', 'SITE CODE']] = df['WBTS name'].apply(
            lambda x: pd.Series(parse_wbts_name(x))
        )

        df['Band'] = df['Row Labels'].apply(lambda x: target_bands.get(x, "U21"))
        df['STATUS'] = ""
        df['CATEGORIE'] = df['Band']

        df['Period start time'] = pd.to_datetime(df['Period start time'])
        
        valid_dates = df['Period start time'].dropna().dt.date
        if not valid_dates.empty:
            unique_dates = sorted(valid_dates.unique())
            last_7_dates = unique_dates[-7:] if len(unique_dates) > 7 else unique_dates
            df = df[df['Period start time'].dt.date.isin(last_7_dates)]
        
        df['Date'] = df['Period start time'].dt.strftime('%d-%b')

        for kpi in KPI_ORDER:
            if kpi not in df.columns:
                df[kpi] = np.nan

        group_cols = ['Band', 'STATUS', 'SITE CODE', 'CATEGORIE', 'Row Labels', 'Date']
        agg_dict = {kpi: AGG_MAPPING[kpi] for kpi in KPI_ORDER}
        
        log_callback("Agregation des donnees par date et site...\n")
        agg_df = df.groupby(group_cols, as_index=False).agg(agg_dict)

        log_callback("Generation de la structure visuelle Excel et des tableaux croises...\n")
        wb = Workbook()
        ws = wb.active
        ws.title = "3G"
        
        header_font = Font(bold=True)
        alignment_center = Alignment(horizontal="center", vertical="center")
        
        fill_green = PatternFill(start_color='C6EFCE', end_color='C6EFCE', fill_type='solid')
        font_green = Font(color='006100')
        fill_red = PatternFill(start_color='FFC7CE', end_color='FFC7CE', fill_type='solid')
        font_red = Font(color='9C0006')
        
        color_scale_rule = ColorScaleRule(start_type='min', start_color='F8696B',
                                          mid_type='percentile', mid_value=16.0, mid_color='FFEB84',
                                          end_type='max', end_color='63BE7B')

        databar_green = DataBarRule(start_type='min', end_type='max', color='63C384')
        databar_orange = DataBarRule(start_type='min', end_type='max', color='FFB628')
        databar_blue = DataBarRule(start_type='min', end_type='max', color='638EC6')

        idx_cols = ['STATUS', 'SITE CODE', 'CATEGORIE', 'Row Labels']
        pivot_df = agg_df.pivot(index=idx_cols, columns='Date', values=KPI_ORDER)
        
        unique_dates_sorted = sorted(agg_df['Date'].unique())
        date_col_order = unique_dates_sorted
        
        ordered_cols = []
        for kpi in KPI_ORDER:
            for d in date_col_order:
                if d in pivot_df.columns.levels[1]:
                    ordered_cols.append((kpi, d))
        
        pivot_df = pivot_df.reindex(columns=pd.MultiIndex.from_tuples(ordered_cols, names=['KPI', 'Date']))
        flattened_df = pivot_df.reset_index()
        
        current_row = 1
        kpi_start_col = 5
        
        for kpi in KPI_ORDER:
            if kpi in pivot_df.columns.levels[0]:
                ws.cell(row=current_row, column=kpi_start_col, value=kpi).font = header_font
                ws.cell(row=current_row, column=kpi_start_col).alignment = alignment_center
                kpi_start_col += len(date_col_order)
                
        current_row += 1
        
        col_idx = 1
        for col_name in idx_cols:
            ws.cell(row=current_row, column=col_idx, value=col_name).font = header_font
            col_idx += 1
            
        for kpi in KPI_ORDER:
            if kpi in pivot_df.columns.levels[0]:
                for d in date_col_order:
                    if d in pivot_df.columns.levels[1]:
                        ws.cell(row=current_row, column=col_idx, value=d).font = header_font
                        col_idx += 1
                        
        ws.cell(row=current_row, column=col_idx, value='COMMENTS').font = header_font
        current_row += 1
        
        data_start_row = current_row
        for r_idx, row in enumerate(dataframe_to_rows(flattened_df, index=False, header=False)):
            for c_idx, value in enumerate(row):
                ws.cell(row=current_row, column=c_idx + 1, value=value)
            ws.cell(row=current_row, column=col_idx, value="")
            current_row += 1
            
        data_end_row = current_row - 1
        
        log_callback("Application stricte du Code Couleur 3G...\n")
        kpi_start_col = 5
        for kpi in KPI_ORDER:
            if kpi in pivot_df.columns.levels[0]:
                kpi_end_col = kpi_start_col + len(date_col_order) - 1
                start_letter = get_column_letter(kpi_start_col)
                end_letter = get_column_letter(kpi_end_col)
                cell_range = f"{start_letter}{data_start_row}:{end_letter}{data_end_row}"
                
                if kpi == 'Availability':
                    ws.conditional_formatting.add(cell_range, CellIsRule(operator='greaterThan', formula=['95'], stopIfTrue=True, fill=fill_green, font=font_green))
                    ws.conditional_formatting.add(cell_range, CellIsRule(operator='lessThan', formula=['95'], stopIfTrue=True, fill=fill_red, font=font_red))
                elif kpi == 'CSSR CS':
                    ws.conditional_formatting.add(cell_range, CellIsRule(operator='greaterThan', formula=['97'], stopIfTrue=True, fill=fill_green, font=font_green))
                    ws.conditional_formatting.add(cell_range, CellIsRule(operator='lessThan', formula=['97'], stopIfTrue=True, fill=fill_red, font=font_red))
                elif kpi == 'CSSR PS':
                    ws.conditional_formatting.add(cell_range, CellIsRule(operator='greaterThan', formula=['98.5'], stopIfTrue=True, fill=fill_green, font=font_green))
                    ws.conditional_formatting.add(cell_range, CellIsRule(operator='lessThan', formula=['98.5'], stopIfTrue=True, fill=fill_red, font=font_red))
                elif kpi == 'DCR CS':
                    ws.conditional_formatting.add(cell_range, CellIsRule(operator='lessThan', formula=['1'], stopIfTrue=True, fill=fill_green, font=font_green))
                    ws.conditional_formatting.add(cell_range, CellIsRule(operator='greaterThan', formula=['1'], stopIfTrue=True, fill=fill_red, font=font_red))
                elif kpi == 'DCR HSDPA Data':
                    ws.conditional_formatting.add(cell_range, CellIsRule(operator='lessThan', formula=['2'], stopIfTrue=True, fill=fill_green, font=font_green))
                    ws.conditional_formatting.add(cell_range, CellIsRule(operator='greaterThan', formula=['2'], stopIfTrue=True, fill=fill_red, font=font_red))
                elif kpi == 'SHO SR':
                    ws.conditional_formatting.add(cell_range, CellIsRule(operator='greaterThan', formula=['99'], stopIfTrue=True, fill=fill_green, font=font_green))
                    ws.conditional_formatting.add(cell_range, CellIsRule(operator='lessThan', formula=['99'], stopIfTrue=True, fill=fill_red, font=font_red))
                elif kpi == '3G_TO_2G_HOSR':
                    ws.conditional_formatting.add(cell_range, CellIsRule(operator='greaterThan', formula=['90'], stopIfTrue=True, fill=fill_green, font=font_green))
                    ws.conditional_formatting.add(cell_range, CellIsRule(operator='lessThan', formula=['90'], stopIfTrue=True, fill=fill_red, font=font_red))
                elif kpi == 'CSSR HSDPA':
                    ws.conditional_formatting.add(cell_range, CellIsRule(operator='greaterThan', formula=['90'], stopIfTrue=True, fill=fill_green, font=font_green))
                    ws.conditional_formatting.add(cell_range, CellIsRule(operator='lessThan', formula=['90'], stopIfTrue=True, fill=fill_red, font=font_red))
                elif kpi == 'CSSR HSUPA':
                    ws.conditional_formatting.add(cell_range, CellIsRule(operator='greaterThan', formula=['90'], stopIfTrue=True, fill=fill_green, font=font_green))
                    ws.conditional_formatting.add(cell_range, CellIsRule(operator='lessThan', formula=['90'], stopIfTrue=True, fill=fill_red, font=font_red))
                elif kpi == 'DL Throughput (Kbit/s)':
                    ws.conditional_formatting.add(cell_range, databar_green)
                elif kpi == 'HSUPA_Throughput_per_user_(Kbit/s)':
                    ws.conditional_formatting.add(cell_range, databar_orange)
                elif kpi == 'TRAFFIC CS (Erl)':
                    ws.conditional_formatting.add(cell_range, databar_blue)
                elif kpi == 'TRAFFIC PS (GB)':
                    ws.conditional_formatting.add(cell_range, databar_green)
                elif kpi == 'Average of Average CPICH ECNO':
                    ws.conditional_formatting.add(cell_range, color_scale_rule)
                elif kpi == 'Sum of Avg UL R99 Load':
                    ws.conditional_formatting.add(cell_range, CellIsRule(operator='lessThan', formula=['-95'], stopIfTrue=True, fill=fill_green, font=font_green))
                    ws.conditional_formatting.add(cell_range, CellIsRule(operator='greaterThan', formula=['-95'], stopIfTrue=True, fill=fill_red, font=font_red))
                elif kpi == 'Average of IFHO SR':
                    ws.conditional_formatting.add(cell_range, CellIsRule(operator='greaterThanOrEqual', formula=['50'], stopIfTrue=True, fill=fill_green, font=font_green))
                    ws.conditional_formatting.add(cell_range, CellIsRule(operator='lessThan', formula=['50'], stopIfTrue=True, fill=fill_red, font=font_red))

                kpi_start_col += len(date_col_order)
            
        wb.save(output_file)
        log_callback(f"\n--- SUCCES ---\nRapport sauvegarde avec succes dans :\n{output_file}\n")
        messagebox.showinfo("Termine", "Le rapport a ete genere avec succes !")
        
    except Exception as e:
        log_callback(f"\n[ERREUR CRITIQUE] L'execution a echoue :\n{str(e)}\n")
        messagebox.showerror("Erreur", f"Une erreur est survenue :\n{str(e)}")

# ==========================================
# INTERFACE GRAPHIQUE (TKINTER)
# ==========================================

class ReportApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Generateur de Rapport Automatise 3G - NOKIA (Offline)")
        self.root.geometry("700x550")
        self.root.configure(padx=20, pady=20)
        
        self.input_file = tk.StringVar()
        self.template_file = tk.StringVar()
        self.output_file = tk.StringVar()
        
        title = tk.Label(root, text="Automate de Reporting 3G Nokia", font=("Helvetica", 16, "bold"))
        title.pack(pady=(0, 20))
        
        frame_files = tk.LabelFrame(root, text="Selection des fichiers (Excel uniquement)", padx=10, pady=10)
        frame_files.pack(fill="x", pady=5)
        
        tk.Label(frame_files, text="1. Donnees Brutes 3G :").grid(row=0, column=0, sticky="w", pady=5)
        tk.Entry(frame_files, textvariable=self.input_file, width=45, state="readonly").grid(row=0, column=1, padx=10)
        tk.Button(frame_files, text="Parcourir", command=self.select_input).grid(row=0, column=2)
        
        tk.Label(frame_files, text="2. Modele (Template) :").grid(row=1, column=0, sticky="w", pady=5)
        tk.Entry(frame_files, textvariable=self.template_file, width=45, state="readonly").grid(row=1, column=1, padx=10)
        tk.Button(frame_files, text="Parcourir", command=self.select_template).grid(row=1, column=2)
        
        tk.Label(frame_files, text="3. Sauvegarder sous :").grid(row=2, column=0, sticky="w", pady=5)
        tk.Entry(frame_files, textvariable=self.output_file, width=45, state="readonly").grid(row=2, column=1, padx=10)
        tk.Button(frame_files, text="Parcourir", command=self.select_output).grid(row=2, column=2)
        
        self.btn_generate = tk.Button(root, text="⚙️ GENERER LE RAPPORT", bg="#4CAF50", fg="white", font=("Helvetica", 12, "bold"), pady=10, command=self.start_generation)
        self.btn_generate.pack(fill="x", pady=20)
        
        tk.Label(root, text="Console d'avancement :").pack(anchor="w")
        self.console = ScrolledText(root, height=10, bg="#f4f4f4", state="disabled")
        self.console.pack(fill="both", expand=True)

    def log(self, message):
        self.console.config(state="normal")
        self.console.insert(tk.END, message)
        self.console.see(tk.END)
        self.console.config(state="disabled")
        self.root.update()

    def select_input(self):
        filename = filedialog.askopenfilename(title="Selectionner les donnees brutes", filetypes=[("Excel files", "*.xlsx *.xls")])
        if filename: self.input_file.set(filename)

    def select_template(self):
        filename = filedialog.askopenfilename(title="Selectionner le fichier Modele", filetypes=[("Excel files", "*.xlsx *.xls")])
        if filename: self.template_file.set(filename)
        
    def select_output(self):
        filename = filedialog.asksaveasfilename(title="Sauvegarder le rapport final", defaultextension=".xlsx", filetypes=[("Excel files", "*.xlsx")])
        if filename: self.output_file.set(filename)

    def start_generation(self):
        if not self.input_file.get() or not self.template_file.get() or not self.output_file.get():
            messagebox.showwarning("Fichiers manquants", "Veuillez selectionner tous les fichiers avant de continuer.")
            return
            
        self.btn_generate.config(state="disabled", text="Generation en cours...")
        self.console.config(state="normal")
        self.console.delete(1.0, tk.END)
        self.console.config(state="disabled")
        
        threading.Thread(target=self.run_process, daemon=True).start()

    def run_process(self):
        generate_report(self.input_file.get(), self.template_file.get(), self.output_file.get(), self.log)
        self.root.after(0, lambda: self.btn_generate.config(state="normal", text="⚙️ GENERER LE RAPPORT"))

if __name__ == "__main__":
    root = tk.Tk()
    app = ReportApp(root)
    root.mainloop()