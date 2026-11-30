import tkinter as tk
from tkinter import filedialog, messagebox
import re
import threading
import time
import pyautogui as pg
from openpyxl import load_workbook

root = tk.Tk()
root.title('Consulta CDA - teste')
root.geometry('520x340')
processos = []
status = tk.StringVar(value='Importe uma planilha Excel.')
pg.FAILSAFE = True

def importar():
    path = filedialog.askopenfilename(filetypes=[('Excel', '*.xlsx')])
    if not path: return
    try:
        wb = load_workbook(path, read_only=True, data_only=True)
        processos.clear()
        for row in wb.active.iter_rows(values_only=True):
            for cell in row:
                s = str(cell or '').strip()
                if re.fullmatch(r'\d{7}-\d{2}\.\d{4}\.\d\.\d{2}\.\d{4}|\d{20}', s):
                    processos.append(re.sub(r'\D', '', s)); break
        wb.close()
        status.set(f'{len(processos)} processos importados. Teste: primeiro processo apenas.')
    except Exception as e: messagebox.showerror('Erro', str(e))

def iniciar():
    if not processos:
        messagebox.showwarning('Atenção', 'Nenhum processo válido.'); return
    if not messagebox.askokcancel('Teste', 'Em cinco segundos, posicione o mouse sobre o campo Número da Execução Fiscal, no navegador.'): return
    botao.config(state='disabled')
    def tarefa():
        try:
            time.sleep(5)
            pg.click(); pg.hotkey('ctrl','a'); pg.write(processos[0], interval=.08)
            root.after(0, lambda: status.set('Número inserido. Resolva o CAPTCHA no navegador e clique em Pesquisar.'))
        except Exception as e:
            msg=str(e); root.after(0, lambda: messagebox.showerror('Erro', msg))
        finally: root.after(0, lambda: botao.config(state='normal'))
    threading.Thread(target=tarefa, daemon=True).start()

tk.Label(root,text='Consulta CDA | Protótipo',font=('Segoe UI',18,'bold')).pack(pady=20)
tk.Button(root,text='Importar Excel',command=importar,width=30).pack(pady=8)
botao=tk.Button(root,text='Iniciar teste',command=iniciar,width=30); botao.pack(pady=8)
tk.Label(root,textvariable=status,wraplength=460).pack(pady=16)
tk.Label(root,text='Segurança: mova o mouse ao canto superior esquerdo para interromper.',wraplength=460).pack()
root.mainloop()
