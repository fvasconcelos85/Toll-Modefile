import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import tksheet
import pandas as pd
import openpyxl
import re
import shutil
import os
import datetime
import sys
import json

caminho_modelfile_atual = None
# ───────────────────────────────
# Listas suspensas
# ───────────────────────────────
BOOLEAN_COLS = ["UTAG_DUALSIM", "UTAG_ESIM", "UTAG_FPS", "UTAG_RADIO",
                "UTAG_NFC", "UTAG_CAMERA_IMAGER", "UTAG_DTV"]

MEMORY_COLS = ["MEMORY_SIZE", "RAM_SIZE"]

BOOLEAN_OPTIONS = ["true", "false"]
MEMORY_OPTIONS = ["128G", "256G", "512G", "4G", "6G", "8G", "12G", "16G"]

# ───────────────────────────────
# Variável global para manter as linhas modificadas
linhas_modificadas = []

# ───────────────────────────────
# Funções de validação
# ───────────────────────────────
def validar_campo(coluna, valor):
    if pd.isna(valor) or valor.strip() == "":
        return True  # Permitir campos vazios

    valor = str(valor).strip()

    if (valor.startswith('"') and valor.endswith('"')) or (valor.startswith("'") and valor.endswith("'")):
        return True

    if coluna in ["MODEL_FILE_VERSION", "BOARD_KIT_VERSION"]:
        return bool(re.match(r"^\d{8}$", valor))

    elif coluna in BOOLEAN_COLS:
        return valor.lower() in BOOLEAN_OPTIONS

    elif coluna in ["KIT_NUM", "ENDO_NUM", "RUNINTIME"]:
        return valor.isdigit()

    elif coluna in MEMORY_COLS:
        return valor in MEMORY_OPTIONS

    elif coluna == "UTAG_DTV":
        return valor.lower() in ["true", "false", "notsupported"]

    elif coluna == "UTAG_CAMERA_IMAGER":
        return re.match(r'^\d+MP$', valor) is not None or valor == ""

    elif coluna in ["DIR", "AOI_FAMILY", "AUDIO_FAMILY", "VISION_FAMILY"]:
        return len(valor) > 0

    else:
        return True

# ───────────────────────────────
# Utilitários EOF/EOL
# ───────────────────────────────
def ensure_eof_column():
    headers = sheet.headers()
    data = sheet.get_sheet_data()
    if not headers:
        headers = ["COL_1", "EOF"]
        if len(data) == 0:
            data = [["", ""]]
        else:
            for r in range(len(data)):
                row = data[r]
                if len(row) == 0:
                    data[r] = ["", ""]
                elif len(row) == 1:
                    row.append("")
        sheet.set_sheet_data(data)
        sheet.headers(headers)
        return

    if "EOF" in headers and headers[-1] != "EOF":
        eof_idx = headers.index("EOF")
        headers.pop(eof_idx)
        headers.append("EOF")
        for r in range(len(data)):
            row = data[r]
            if len(row) < len(headers) - 1:
                row.extend([""] * (len(headers)-1 - len(row)))
            if eof_idx < len(row):
                eof_val = row.pop(eof_idx)
            else:
                eof_val = ""
            row.append(eof_val)
            data[r] = row
        sheet.set_sheet_data(data)
        sheet.headers(headers)
        return

    if "EOF" not in headers:
        headers.append("EOF")
        for r in range(len(data)):
            row = data[r]
            if len(row) < len(headers) - 1:
                row.extend([""] * (len(headers) - 1 - len(row)))
            row.append("")
            data[r] = row
        if len(data) == 0:
            data = [["" for _ in headers]]
        sheet.set_sheet_data(data)
        sheet.headers(headers)

def ensure_last_row_exists():
    if sheet.get_total_rows() == 0:
        headers = sheet.headers()
        sheet.set_sheet_data([[ "" for _ in headers ]])

# ───────────────────────────────
# Dropdown via Combobox
# ───────────────────────────────
def mostrar_dropdown(event):
    row, col = sheet.get_currently_selected()
    if row is None or col is None:
        return

    col_name = sheet.headers()[col]
    if col_name in BOOLEAN_COLS:
        options = BOOLEAN_OPTIONS
    elif col_name in MEMORY_COLS:
        options = MEMORY_OPTIONS
    else:
        return

    x, y, width, height = sheet.get_cell_area(row, col)
    combo = ttk.Combobox(root, values=options)
    combo.place(x=x, y=y, width=width, height=height)
    combo.focus()
    current_val = sheet.get_cell_data(row, col)
    combo.set(current_val if current_val is not None else "")

    def salvar_valor(event=None):
        sheet.set_cell_data(row, col, combo.get())
        linhas_modificadas.append(row)
        combo.destroy()

    combo.bind("<Return>", salvar_valor)
    combo.bind("<FocusOut>", lambda e: combo.destroy())

# ───────────────────────────────
# Carregar modelfile
# ───────────────────────────────
def carregar_modelfile():
    caminho = filedialog.askopenfilename(filetypes=[("Text files", "*.txt")])
    if caminho:
        try:
            df = pd.read_csv(caminho, sep="\t", dtype=str, na_filter=False, quoting=3).fillna("")
            sheet.set_sheet_data(df.values.tolist())
            sheet.headers(df.columns.tolist())
            ensure_eof_column()
            ensure_last_row_exists()

            # Ajusta largura das colunas automaticamente
            for col in range(sheet.total_columns()):
                sheet.column_width(column=col, width=200)  # Ajuste o valor conforme necessário

            # Permite que o usuário redimensione manualmente
            sheet.enable_bindings((
                "column_width_resize",  # Ativa redimensionamento manual
            ))

            root.title(f"Modelfile editor - {os.path.basename(caminho)}")
            caminho_modelfile_atual = caminho
            messagebox.showinfo("Success", f"File uploaded: {caminho}")
        except Exception as e:
            messagebox.showerror("Error", f"Failed to load: {e}")

# ───────────────────────────────
# Salvar modelfile
def get_resource_path(relative_path):
    """Retorna o caminho absoluto para recursos, compatível com PyInstaller."""
    try:
        base_path = sys._MEIPASS
    except Exception:
        base_path = os.path.abspath(".")
    return os.path.join(base_path, relative_path)

# Carrega configuração externa
config_path = get_resource_path("validacao_config.json")
with open(config_path, "r", encoding="utf-8") as f:
    regras_validacao = json.load(f)

def validar_campo(coluna, valor):
    regra = regras_validacao.get(coluna)
    if not regra:
        return True  # Se não há regra, considera válido

    # Se obrigatório e vazio
    if regra.get("obrigatorio") and (valor == "" or pd.isna(valor)):
        return False

    # Se regex definida, valida formato
    regex = regra.get("regex")
    if regex and valor not in ["", "NA", "N/A"] and not re.match(regex, str(valor)):
        return False

    # Ignora unicidade porque permitir duplicado é sempre true para modelos
    return True

def salvar_modelfile():
    try:
        ensure_eof_column()
        ensure_last_row_exists()
        dados = sheet.get_sheet_data()
        headers = sheet.headers()

        df = pd.DataFrame(dados, columns=headers)

        # --- Valida linhas vazias antes da última ---
        if len(df) > 0:
            linhas_vazias = []
            for idx, row in df.iloc[:-1].iterrows():  # ignora última linha (EOL)
                if all(val in ["", " ", "NA", "N/A"] or pd.isna(val) for val in row):
                    linhas_vazias.append(idx + 1)

            if linhas_vazias:
                messagebox.showerror(
                    "Validation Error",
                    f"There are completely empty lines before the end of the file:\n{', '.join(map(str, linhas_vazias))}"
                )
                return

        # --- Detecta espaços extras ---
        espacos_extras = []
        for idx, row in df.iterrows():
            for col in df.columns:
                val = str(row[col]) if not pd.isna(row[col]) else ""
                if val != val.strip():  # tem espaço no início ou fim
                    espacos_extras.append(f"Linha {idx+1}, Coluna {col}: '{val}'")

        if espacos_extras:
            resposta = messagebox.askyesno(
                "Warning: Extra Spaces Detected",
                "Spaces were found at the beginning or end of values:\n" +
                "\n".join(espacos_extras[:10]) +
                ("\n...more occurrences" if len(espacos_extras) > 10 else "") +
                "\n\nDo you still want to continue?"
            )
            if not resposta:
                return  # usuário optou por corrigir antes de salvar

        # --- Validação dos campos modificados ---
        erros = []
        for i in linhas_modificadas:
            for col in df.columns:
                val = df.at[i, col]
                if not validar_campo(col, val):
                    erros.append(f"Line {i+1}, Column {col}: invalid value -> {val}")

        if erros:
            messagebox.showerror(
                "Validation Error",
                "\n".join(erros[:10]) + ("\n...more errors" if len(erros) > 10 else "")
            )
            return

        # --- Seleção do caminho ---
        caminho_base = filedialog.asksaveasfilename(
            defaultextension=".txt",
            initialfile="modelfile_production_brazil",
            filetypes=[("Text files", "*.txt")]
        )

        if not caminho_base:
            return

        caminho_txt = caminho_base if caminho_base.endswith(".txt") else caminho_base + ".txt"
        caminho_xlsx = caminho_base.replace(".txt", ".xlsx")

        # --- Salva como .txt ---
        with open(caminho_txt, "w", encoding="utf-8") as f:
            f.write("\t".join(df.columns) + "\n")
            for _, row in df.iterrows():
                linha = "\t".join(str(val) if not pd.isna(val) else "" for val in row)
                f.write(linha + "\n")

# --- Sanitiza nomes de colunas para Excel ---
        df.columns = [re.sub(r'[\\/*?:\[\]]', '_', col) for col in df.columns]

        # --- Salva como Excel ---
        aba_segura = "Dados"
        df.to_excel(caminho_xlsx, index=False, sheet_name=aba_segura)

        # --- Colorir linhas conforme regras ---
        from openpyxl import load_workbook
        from openpyxl.styles import PatternFill, Alignment

        wb = load_workbook(caminho_xlsx)
        ws = wb[aba_segura]

        # Identificar índices das colunas relevantes
        headers = [
            str(cell.value).split("\n")[0].strip()
            for cell in ws[1]
        ]
        dir_idx = headers.index("DIR") + 1
        mem_idx = headers.index("MEMORY_SIZE") + 1
        ram_idx = headers.index("RAM_SIZE") + 1

        # Paleta de cores
        cores = ["FFFF99", "CCFFCC", "FFCCCC", "CCE5FF", "E6CCFF"]

        cor_atual = 0
        ultima_dir = None
        ultima_mem = None
        ultima_ram = None

        for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
            dir_val = row[dir_idx - 1].value
            mem_val = row[mem_idx - 1].value
            ram_val = row[ram_idx - 1].value

            # Verifica mudança
            if dir_val != ultima_dir or mem_val != ultima_mem or ram_val != ultima_ram:
                cor_atual = (cor_atual + 1) % len(cores)

            # Aplica cor na linha
            fill = PatternFill(start_color=cores[cor_atual], end_color=cores[cor_atual], fill_type="solid")
            for cell in row:
                cell.fill = fill
                cell.alignment = Alignment(horizontal="center", vertical="center")  # Centraliza texto

            # Atualiza valores de referência
            ultima_dir = dir_val
            ultima_mem = mem_val
            ultima_ram = ram_val

        wb.save(caminho_xlsx)

        messagebox.showinfo("Success", f"Saved files:\n{caminho_txt}\n{caminho_xlsx}")

    except Exception as e:
        messagebox.showerror("Error", f"Failed to save: {e}")

# ───────────────────────────────
# Nova linha
# ───────────────────────────────
def nova_linha():
    ensure_eof_column()
    ensure_last_row_exists()
    cols = sheet.headers()
    nova = ["" for _ in cols]
    total_linhas = sheet.get_total_rows()

    # Verifica se há linha selecionada
    selecionadas = sheet.get_selected_rows()  # Retorna um set

    if selecionadas:
        # Converte para lista e pega a primeira linha selecionada
        inserir_idx = list(selecionadas)[0] + 1
    else:
        # Comportamento padrão: insere antes da EOL (penúltima linha)
        inserir_idx = total_linhas - 1 if total_linhas > 0 else 0

    # Popup OK/Cancel antes de inserir
    resposta = messagebox.askokcancel("New Line", "New line created. Do you want to continue?")
    if not resposta:
        return  # Cancela se usuário clicar em Cancel

    sheet.insert_row(nova, inserir_idx)
    linhas_modificadas.append(inserir_idx)

    # Seleciona a nova linha e dá scroll até ela
    try:
        sheet.set_selected_rows([inserir_idx])  # Seleciona a nova linha
        sheet.see_row(inserir_idx)  # Faz scroll até a linha
    except Exception as e:
        print(f"Warning: it was not possible to select or scroll the line {inserir_idx}: {e}")

    print(f"New line inserted in position {inserir_idx} (below the selection or before the EOL).")

# ───────────────────────────────
# Excluir linha
# ───────────────────────────────
def excluir_linha():
    ensure_eof_column()
    ensure_last_row_exists()
    selecionadas = sorted(set(sheet.get_selected_rows()), reverse=True)
    total_linhas = sheet.get_total_rows()
    eol_idx = total_linhas - 1

    if not selecionadas:
        messagebox.showwarning("Warning", "Select a line to delete.")
        return

    # Popup OK/Cancel para confirmar exclusão
    resposta = messagebox.askokcancel("Delete Line", "Are you sure you want to delete the selected line(s)?")
    if not resposta:
        return  # Cancela se usuário clicar em Cancel

    for idx in selecionadas:
        if idx != eol_idx:  # Não remove a linha EOF
            sheet.delete_row(idx)
            if idx in linhas_modificadas:
                linhas_modificadas.remove(idx)

    print(f"Deleted lines: {selecionadas}")


# ───────────────────────────────
# Adicionar coluna
# ───────────────────────────────
def adicionar_coluna():
    ensure_eof_column()
    ensure_last_row_exists()
    headers = sheet.headers()
    data = sheet.get_sheet_data()

    # Verifica colunas selecionadas
    selecionadas = list(sheet.get_selected_columns())
    if selecionadas:
        insert_idx = selecionadas[0] + 1  # Depois da selecionada
    else:
        insert_idx = len(headers) - 1  # Antes da EOF

    # Gera nome único para nova coluna
    base = "COL"
    n = 1
    novo = f"{base}_{n}"
    existente = set(headers)
    while novo in existente:
        n += 1
        novo = f"{base}_{n}"

    # Confirmação
    resposta = messagebox.askokcancel("Add Column", f"Column '{novo}' will be created at position {insert_idx}. Continue?")
    if not resposta:
        return

    # Insere no cabeçalho
    headers.insert(insert_idx, novo)

    # Atualiza linhas
    for r in range(len(data)):
        row = data[r]
        # Ajusta tamanho da linha se necessário
        if len(row) < len(headers) - 1:
            row.extend([""] * ((len(headers) - 1) - len(row)))
        row.insert(insert_idx, "")
        data[r] = row

    # Atualiza planilha
    sheet.set_sheet_data(data)
    sheet.headers(headers)

    messagebox.showinfo("Success", f"Column '{novo}' created successfully at position {insert_idx}!")
    print(f"New column '{novo}' inserted at position {insert_idx}.")

# ───────────────────────────────
# Remover coluna
# ───────────────────────────────
def remover_coluna():
    ensure_eof_column()
    ensure_last_row_exists()

    selecionadas = sorted(set(sheet.get_selected_columns()), reverse=True)
    if not selecionadas:
        messagebox.showwarning("Warning", "No column selected to remove.")
        return

    headers = sheet.headers()
    data = sheet.get_sheet_data()

    # Popup de confirmação
    resposta = messagebox.askokcancel("Remove Column", f"Selected columns {selecionadas} will be removed. Continue?")
    if not resposta:
        return

    # Remove colunas selecionadas (exceto EOF)
    for col_idx in selecionadas:
        if col_idx < len(headers) - 1:
            headers.pop(col_idx)
            for row in data:
                if col_idx < len(row):
                    row.pop(col_idx)

    sheet.set_sheet_data(data)
    sheet.headers(headers)

    # Popup de sucesso
    messagebox.showinfo("Success", f"Columns {selecionadas} removed successfully!")
    print(f"Removed columns: {selecionadas}")

# ───────────────────────────────
def importar_produto():
    caminho = filedialog.askopenfilename(filetypes=[("Text files", "*.txt")])
    if not caminho:
        return
    try:
        df_import = pd.read_csv(caminho, sep="\t", dtype=str).fillna("")
        colunas_essenciais = ["DIR", "LABEL_MATCH", "MEMORY_SIZE", "RAM_SIZE","UTAG_RADIO"]
        colunas_disp = [c for c in colunas_essenciais if c in df_import.columns]

        if "DIR" not in df_import.columns:
            messagebox.showerror("Error", "The import file does not contain a DIR column.")
            return

        ensure_eof_column()
        ensure_last_row_exists()
        colunas_atual = sheet.headers()
        cols_sem_eof = colunas_atual[:-1] if colunas_atual[-1] == "EOF" else colunas_atual[:]

        # Validação: SITE_CODE precisa existir
        if "SITE_CODE" not in cols_sem_eof:
            messagebox.showerror("Error", "The SITE_CODE column does not exist in the spreadsheet. Check the layout.")
            return

        produtos_dir = df_import["DIR"].tolist()
        popup = tk.Toplevel(root)
        popup.title("Select product")
        popup.geometry("600x500")

        # Campo de busca
        tk.Label(popup, text="Type to search (in any essential column):").pack(pady=5)
        search_var = tk.StringVar()
        search_entry = tk.Entry(popup, textvariable=search_var)
        search_entry.pack(pady=5, fill="x", padx=10)

        # Combobox para seleção
        tk.Label(popup, text="Select the product (column DIR):").pack(pady=5)
        produto_var = tk.StringVar(value=produtos_dir[0] if produtos_dir else "")
        combo = ttk.Combobox(popup, values=produtos_dir, textvariable=produto_var, state="readonly")
        combo.pack(pady=5, fill="x", padx=10)

        # Opção para escolher Site Code
        tk.Label(popup, text="Choose the Site Code:").pack(pady=5)
        site_codes = ["BMEC", "BZ"]
        site_var = tk.StringVar(value=site_codes[0])
        site_combo = ttk.Combobox(popup, values=site_codes, textvariable=site_var, state="readonly")
        site_combo.pack(pady=5, fill="x", padx=10)

        # Treeview para visualizar colunas essenciais
        tk.Label(popup, text="Product visualization (essential columns):").pack(pady=5)
        tree = ttk.Treeview(popup, columns=colunas_disp, show="headings")
        for col in colunas_disp:
            tree.heading(col, text=col)
            tree.column(col, width=120)
        tree.pack(pady=5, fill="both", expand=True, padx=10)

        def atualizar_tree(event=None):
            for i in tree.get_children():
                tree.delete(i)
            sel_dir = produto_var.get()
            if sel_dir:
                row_produto = df_import[df_import["DIR"] == sel_dir].iloc[0]
                valores = [row_produto.get(c, "") for c in colunas_disp]
                tree.insert("", "end", values=valores)

        combo.bind("<<ComboboxSelected>>", atualizar_tree)
        atualizar_tree()

        def filtrar_lista(event=None):
            termo = search_var.get().lower()
            filtrados = []
            if termo:
                for _, row in df_import.iterrows():
                    for col in colunas_disp:
                        if termo in str(row.get(col, "")).lower():
                            filtrados.append(row["DIR"])
                            break
            else:
                filtrados = produtos_dir

            combo["values"] = filtrados
            if filtrados:
                combo.current(0)
                produto_var.set(filtrados[0])
                atualizar_tree()
            else:
                produto_var.set("")
                for i in tree.get_children():
                    tree.delete(i)

        search_entry.bind("<KeyRelease>", filtrar_lista)

        def confirmar():
            sel_dir = produto_var.get()
            if not sel_dir:
                messagebox.showwarning("Warning", "No products selected.")
                return

            novas_colunas = [col for col in df_import.columns if col not in cols_sem_eof]
            if novas_colunas:
                mostrar_popup_novas_colunas(novas_colunas)
            else:
                processar_importacao(cols_sem_eof)

        def mostrar_popup_novas_colunas(novas_colunas):
            log_popup = tk.Toplevel(popup)
            log_popup.title("New columns detected")
            log_popup.geometry("550x400")

            frame = tk.Frame(log_popup)
            frame.pack(fill="both", expand=True)

            canvas = tk.Canvas(frame)
            scrollbar = tk.Scrollbar(frame, orient="vertical", command=canvas.yview)
            scroll_frame = tk.Frame(canvas)

            scroll_frame.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
            canvas.create_window((0, 0), window=scroll_frame, anchor="nw")
            canvas.configure(yscrollcommand=scrollbar.set)

            scrollbar.pack(side="right", fill="y")
            canvas.pack(side="left", fill="both", expand=True)

            tk.Label(scroll_frame, text="New columns detected:", font=("Arial", 10, "bold")).pack(pady=5)
            tk.Label(scroll_frame, text=", ".join(novas_colunas), fg="blue", wraplength=500).pack(pady=5)

            tk.Label(scroll_frame, text="Current order:", font=("Arial", 10, "bold")).pack(pady=5)
            tk.Label(scroll_frame, text=", ".join(cols_sem_eof), wraplength=500).pack(pady=5)

            tk.Label(scroll_frame, text="New order (after adding):", font=("Arial", 10, "bold")).pack(pady=5)
            nova_ordem = [col for col in df_import.columns if col in cols_sem_eof or col in novas_colunas]

            ordem_texto = []
            for col in nova_ordem:
                if col in novas_colunas:
                    ordem_texto.append(f"[{col}]")  # Destaque novas colunas
                else:
                    ordem_texto.append(col)

            tk.Label(scroll_frame, text=", ".join(ordem_texto), fg="green", wraplength=500).pack(pady=5)

            def aceitar():
                nonlocal cols_sem_eof
                cols_sem_eof = nova_ordem
                log_popup.destroy()
                processar_importacao(cols_sem_eof)

            def recusar():
                log_popup.destroy()
                processar_importacao(cols_sem_eof)

            btn_frame = tk.Frame(scroll_frame)
            btn_frame.pack(fill="x", pady=20)
            ttk.Button(btn_frame, text="Add columns", command=aceitar).pack(side="left", expand=True, fill="x", padx=10)
            ttk.Button(btn_frame, text="Cancel", command=recusar).pack(side="right", expand=True, fill="x", padx=10)

        def processar_importacao(cols_sem_eof):
            headers_finais = [col for col in cols_sem_eof if col != "EOF"] + ["EOF"]

            # ✅ Ajusta todas as linhas existentes para nova estrutura
            data = sheet.get_sheet_data()
            data_atualizada = []
            for linha in data:
                nova_linha = []
                for col in headers_finais[:-1]:
                    idx = sheet.headers().index(col) if col in sheet.headers() else None
                    valor = linha[idx] if idx is not None and idx < len(linha) else ""
                    nova_linha.append(valor)
                nova_linha.append("")  # EOF
                data_atualizada.append(nova_linha)

            # ✅ Adiciona a nova linha importada
            row_produto = df_import[df_import["DIR"] == produto_var.get()].iloc[0]
            nova_linha_importada = []
            for col in headers_finais[:-1]:
                if col == "SITE_CODE":
                    nova_linha_importada.append(site_var.get())
                elif site_var.get() == "BZ" and col in ["FLEX_FILE", "FLEX_FILE2"]:
                    valor_original = row_produto.get(col, "")
                    if valor_original:
                        ultima_parte = valor_original.split("\\")[-1]
                        pasta_produto = row_produto.get("ENHANCED_SPECS", "")  # Garante que pega a pasta correta
                        valor_ajustado = f"Z:\\Deployment\\defaults\\{pasta_produto}\\{ultima_parte}"
                        nova_linha_importada.append(valor_ajustado)
                    else:
                        nova_linha_importada.append("")
                else:
                    nova_linha_importada.append(row_produto.get(col, ""))
            nova_linha_importada.append("")  # EOF
            data_atualizada.insert(-1, nova_linha_importada)

            # ✅ Atualiza cabeçalho e dados
            sheet.headers(headers_finais)
            sheet.set_sheet_data(data_atualizada)
            popup.destroy()

        ttk.Button(popup, text="Confirm Product", command=confirmar).pack(pady=10)

    except Exception as e:
        messagebox.showerror("Error", f"Import failed: {e}")

# ───────────────────────────────
# Backup manual com user + data
# ───────────────────────────────
def backup_manual():
    global caminho_modelfile_atual
    if not caminho_modelfile_atual:
        caminho_modelfile_atual = filedialog.askopenfilename(filetypes=[("Text files", "*.txt")])
        if not caminho_modelfile_atual:
            messagebox.showerror("Error", "No modelfile.txt found for backup.")
            return
    if not os.path.exists(caminho_modelfile_atual):
        messagebox.showerror("Error", f"File not found: {caminho_modelfile_atual}")
        return    

    popup = tk.Toplevel(root)
    popup.title("Create Backup")
    popup.geometry("300x150")

    tk.Label(popup, text="Enter your username to name the backup:").pack(pady=10)
    user_var = tk.StringVar()
    entry = tk.Entry(popup, textvariable=user_var)
    entry.pack(pady=5)
    entry.focus()

    def confirmar():
        user = user_var.get().strip()
        if not user:
            messagebox.showwarning("Warning," "Report a user.")
            return

        timestamp = datetime.datetime.now().strftime("%Y%m%d")
        base_name = os.path.splitext(os.path.basename(caminho_modelfile_atual))[0]
        backup_txt = f"{base_name}_{timestamp}_{user}.txt"
        backup_xlsx = f"{base_name}_{timestamp}_{user}.xlsx"

        try:
            # Backup .txt
            shutil.copy(caminho_modelfile_atual, backup_txt)

            # Backup .xlsx
            df = pd.read_csv(caminho_modelfile_atual, sep="\t", dtype=str).fillna("")
            df.to_excel(backup_xlsx, index=False, engine="openpyxl")

            # --- Colorir linhas conforme regras ---
            from openpyxl import load_workbook
            from openpyxl.styles import PatternFill, Alignment

            wb = load_workbook(backup_xlsx)
            ws = wb.active  # Apenas uma aba criada pelo backup

            # Identificar índices das colunas relevantes
            headers = [cell.value for cell in ws[1]]
            dir_idx = headers.index("DIR") + 1
            mem_idx = headers.index("MEMORY_SIZE") + 1
            ram_idx = headers.index("RAM_SIZE") + 1

            # Paleta de cores
            cores = ["FFFF99", "CCFFCC", "FFCCCC", "CCE5FF", "E6CCFF"]

            cor_atual = 0
            ultima_dir = None
            ultima_mem = None
            ultima_ram = None

            for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
                dir_val = row[dir_idx - 1].value
                mem_val = row[mem_idx - 1].value
                ram_val = row[ram_idx - 1].value

                # Verifica mudança
                if dir_val != ultima_dir or mem_val != ultima_mem or ram_val != ultima_ram:
                    cor_atual = (cor_atual + 1) % len(cores)

                # Aplica cor na linha
                fill = PatternFill(start_color=cores[cor_atual], end_color=cores[cor_atual], fill_type="solid")
                for cell in row:
                    cell.fill = fill
                    cell.alignment = Alignment(horizontal="center", vertical="center")  # Centraliza texto

                # Atualiza valores de referência
                ultima_dir = dir_val
                ultima_mem = mem_val
                ultima_ram = ram_val

            wb.save(backup_xlsx)

            messagebox.showinfo("Success", f"Backups created:\n{backup_txt}\n{backup_xlsx}")
            popup.destroy()

        except Exception as e:
            messagebox.showerror("Error", f"Failed to create backup: {e}")

    ttk.Button(popup, text="Confirm", command=confirmar).pack(pady=10)
# ───────────────────────────────
# GUI principal
# ───────────────────────────────
root = tk.Tk()
root.title("Modelfile editor")
root.geometry("1200x600")

sheet = tksheet.Sheet(root, data=[[]], headers=["Load the modelfile.txt"])
sheet.enable_bindings((
    "single_select", "row_select", "column_select",
    "drag_select", "edit_cell", "arrowkeys",
    "right_click_popup_menu", "rc_insert_row",
    "rc_delete_row", "copy", "cut", "paste"))
sheet.pack(expand=True, fill="both")
sheet.bind("<Double-1>", mostrar_dropdown)

# Frame para botões
frame = tk.Frame(root)
frame.pack(pady=10)

# Funções para habilitar/desabilitar botões
def habilitar_botoes_pos_carregamento():
    btn_salvar.config(state="normal")
    btn_nova.config(state="normal")
    btn_excluir_linha.config(state="normal")
    btn_add_coluna.config(state="normal")
    btn_remover_coluna.config(state="normal")
    btn_importar.config(state="normal")
    btn_backup.config(state="normal")
    # Se quiser impedir novo load, descomente:
    # btn_carregar.config(state="disabled")

def resetar_estado_antes_do_load():
    btn_salvar.config(state="disabled")
    btn_nova.config(state="disabled")
    btn_excluir_linha.config(state="disabled")
    btn_add_coluna.config(state="disabled")
    btn_remover_coluna.config(state="disabled")
    btn_importar.config(state="disabled")
    btn_backup.config(state="disabled")

# Variável global para caminho do arquivo
caminho_modelfile_atual = None

# Função carregar arquivo (sua lógica original + habilitação)
def carregar_modelfile():
    global caminho_modelfile_atual
    resetar_estado_antes_do_load()  # Reseta botões antes de tentar carregar
    caminho = filedialog.askopenfilename(filetypes=[("Text files", "*.txt")])
    if caminho:
        try:
            df = pd.read_csv(caminho, sep="\t", dtype=str, na_filter=False, quoting=3).fillna("")
            sheet.set_sheet_data(df.values.tolist())
            sheet.headers(df.columns.tolist())
            ensure_eof_column()
            ensure_last_row_exists()

            # Ajusta largura das colunas automaticamente
            for col in range(sheet.total_columns()):
                sheet.column_width(column=col, width=200)

            # Permite redimensionamento manual
            sheet.enable_bindings(("column_width_resize",))

            root.title(f"Modelfile editor - {os.path.basename(caminho)}")
            caminho_modelfile_atual = caminho
            messagebox.showinfo("Success", f"File uploaded: {caminho}")

            # Habilita botões após sucesso
            habilitar_botoes_pos_carregamento()

        except Exception as e:
            messagebox.showerror("Error", f"Failed to load: {e}")

# Botões
btn_carregar = tk.Button(frame, text="Load modelfile.txt", command=carregar_modelfile)
btn_carregar.grid(row=0, column=0, padx=10)

btn_salvar = tk.Button(frame, text="Save modelfile.txt", command=salvar_modelfile, state="disabled")
btn_salvar.grid(row=0, column=1, padx=10)

btn_nova = tk.Button(frame, text="New Line", command=nova_linha, state="disabled")
btn_nova.grid(row=0, column=2, padx=10)

btn_excluir_linha = tk.Button(frame, text="Delete Line", command=excluir_linha, state="disabled")
btn_excluir_linha.grid(row=0, column=3, padx=10)

btn_add_coluna = tk.Button(frame, text="Add Column", command=adicionar_coluna, state="disabled")
btn_add_coluna.grid(row=0, column=4, padx=10)

btn_remover_coluna = tk.Button(frame, text="Remove Column", command=remover_coluna, state="disabled")
btn_remover_coluna.grid(row=0, column=5, padx=10)

btn_importar = tk.Button(frame, text="Import Product", command=importar_produto, state="disabled")
btn_importar.grid(row=0, column=6, padx=10)

btn_backup = tk.Button(frame, text="Backup", command=backup_manual, state="disabled")
btn_backup.grid(row=0, column=7, padx=10)

# Estado inicial coerente
ensure_eof_column()
ensure_last_row_exists()

root.mainloop()

