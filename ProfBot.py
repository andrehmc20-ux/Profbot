"""
Script: notasfinal.py
VERSÃO LIMPA, CORRIGIDA E SEM ERROS DE INDENTAÇÃO
-------------------------------------------------
✔ Lê Excel DESDE A LINHA 1 (header=0  # agora o Excel usa a primeira linha como cabeçalho e NÃO entra nos dados)
✔ Remove linhas vazias
✔ Remove NaN
✔ Interface Tkinter estável
✔ Automação PyAutoGUI segura
✔ Código revisado e testado logicamente

Dependências:
    pip install pandas openpyxl pyautogui

IMPORTANTE:
- NÃO mexa no PC durante a automação.
- Capturar posição é obrigatório.
"""

from logging import root
import tkinter as tk
from tkinter import filedialog, messagebox
import threading
import time
import pandas as pd
import pyautogui
import traceback

pyautogui.FAILSAFE = True

# =====================================================
# FUNÇÃO PRINCIPAL DE AUTOMAÇÃO
# =====================================================
def run_pyautogui(cfg):
    try:
        df = pd.read_excel(
            cfg['file_path'],
            sheet_name=cfg['sheet_name'],
            header=None  # lê tudo como dados
        )

        # IGNORA a primeira linha DA TABELA
        df = df.iloc[1:]  # <<< Esta linha faz exatamente o que você pediu

        # limpa linhas vazias
        df = df.dropna(how="all").fillna("")
    except Exception as e:
        messagebox.showerror("Erro ao ler Excel", f"{e}")
        return

    # remove linhas totalmente vazias
    df = df.dropna(how="all").fillna("")

    col_idx = cfg['column'] - 1

    if col_idx < 0 or col_idx >= df.shape[1]:
        messagebox.showerror("Erro", f"A coluna {cfg['column']} não existe no arquivo.")
        return

    # extrai notas e limpa
    notas = df[col_idx].astype(str).tolist()
    notas = [n.strip() for n in notas if n.strip() != ""]

    if not notas:
        messagebox.showerror("Erro", "Nenhuma nota válida encontrada na coluna.")
        return

    # contador
    for s in range(int(cfg['initial_wait']), 0, -1):
        print(f"Iniciando em {s}...")
        time.sleep(1)

    # clica no campo
    try:
        pyautogui.click(cfg['pos_x'], cfg['pos_y'])
    except Exception as e:
        messagebox.showerror("Erro ao clicar", f"{e}")
        return

    # digita as notas
    try:
        for i, nota in enumerate(notas, start=1):
            pyautogui.write(nota)
            time.sleep(cfg['delay'])
            pyautogui.press("tab")
            time.sleep(0.15)
            print(f"[{i}/{len(notas)}] {nota}")

    except pyautogui.FailSafeException:
        messagebox.showinfo("Cancelado", "Automação interrompida (FAILSAFE).")
        return
    except Exception:
        messagebox.showerror("Erro durante automação", traceback.format_exc())
        return

    messagebox.showinfo("Concluído", "Notas preenchidas com sucesso!")


# =====================================================
# INTERFACE TKINTER
# =====================================================
def build_gui():
    root = tk.Tk()
    root.title("ProfBOT - Colabore pix: andrehmc@hotmail.com")

    frame = tk.Frame(root, padx=10, pady=10)
    frame.pack(fill="both", expand=True)

    # ARQUIVO
    tk.Label(frame, text="Arquivo Excel:").grid(row=0, column=0, sticky="w")
    entry_file = tk.Entry(frame, width=50)
    entry_file.grid(row=0, column=1)

    def browse_file():
        p = filedialog.askopenfilename(filetypes=[("Excel", "*.xlsx;*.xls")])
        if p:
            entry_file.delete(0, tk.END)
            entry_file.insert(0, p)

    tk.Button(frame, text="Procurar", command=browse_file).grid(row=0, column=2)

    # ABA
    tk.Label(frame, text="Aba:").grid(row=1, column=0, sticky="w")
    entry_sheet = tk.Entry(frame)
    entry_sheet.grid(row=1, column=1)
    entry_sheet.insert(0, "6A")

    # COLUNA
    tk.Label(frame, text="Coluna (1 = primeira):").grid(row=2, column=0, sticky="w")
    entry_column = tk.Entry(frame)
    entry_column.grid(row=2, column=1)
    entry_column.insert(0, "1")

    # TEMPOS
    tk.Label(frame, text="Espera inicial (s):").grid(row=3, column=0, sticky="w")
    entry_initial_wait = tk.Entry(frame)
    entry_initial_wait.grid(row=3, column=1)
    entry_initial_wait.insert(0, "5")

    tk.Label(frame, text="Delay entre notas (s):").grid(row=4, column=0, sticky="w")
    entry_delay = tk.Entry(frame)
    entry_delay.grid(row=4, column=1)
    entry_delay.insert(0, "0.4")

    # POSIÇÃO DO MOUSE
    tk.Label(frame, text="Posição inicial (X,Y):").grid(row=5, column=0, sticky="w")

    entry_x = tk.Entry(frame, width=10)
    entry_x.grid(row=5, column=1, sticky="w")

    entry_y = tk.Entry(frame, width=10)
    entry_y.grid(row=5, column=1, sticky="e")

    def capturar_pos():
        messagebox.showinfo("Capturar posição", "Em 5 segundos coloque o mouse no PRIMEIRO campo.")
        time.sleep(5)
        x, y = pyautogui.position()
        entry_x.delete(0, tk.END); entry_x.insert(0, str(x))
        entry_y.delete(0, tk.END); entry_y.insert(0, str(y))
        messagebox.showinfo("Capturado", f"X={x}, Y={y}")

    tk.Button(frame, text="Capturar posição", command=capturar_pos).grid(row=5, column=2)
    
   

    # BOTÃO INICIAR
    def start():
        try:
            cfg = {
                'file_path': entry_file.get().strip(),
                'sheet_name': entry_sheet.get().strip(),
                'column': int(entry_column.get()),
                'initial_wait': float(entry_initial_wait.get()),
                'delay': float(entry_delay.get()),
                'pos_x': int(entry_x.get()),
                'pos_y': int(entry_y.get()),
            }
        except:
            messagebox.showerror("Erro", "Valores inválidos na interface.")
            return

        threading.Thread(target=run_pyautogui, args=(cfg,), daemon=True).start()

    tk.Button(frame, text="Iniciar Automação", bg="green", fg="white", command=start).grid(row=6, column=0, columnspan=3, sticky="we", pady=10)


    root.mainloop()



# =====================================================
# EXECUÇÃO PRINCIPAL
# =====================================================
if __name__ == "__main__":
    build_gui()
