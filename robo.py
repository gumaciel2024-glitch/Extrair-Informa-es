import tkinter as tk
from tkinter import filedialog, messagebox
import re
import threading
import time
import pyautogui as pg
import cv2
import numpy as np
from openpyxl import load_workbook

root = tk.Tk()
root.title('Consulta CDA - teste v2')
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

def localizar_campo():
    # Reconhece a borda azul do campo SAJ na metade esquerda da tela.
    # Exige também o painel cinza do CAPTCHA imediatamente abaixo.
    img = cv2.cvtColor(np.array(pg.screenshot()), cv2.COLOR_RGB2BGR)
    h, w = img.shape[:2]
    hsv = cv2.cvtColor(img, cv2.COLOR_BGR2HSV)
    mask = cv2.inRange(hsv, np.array([95, 25, 110]), np.array([130, 255, 255]))
    mask = cv2.morphologyEx(mask, cv2.MORPH_CLOSE, np.ones((3, 9), np.uint8))
    contours, _ = cv2.findContours(mask, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
    candidatos = []
    for c in contours:
        x,y,a,b = cv2.boundingRect(c)
        if not (w*.10 < a < w*.48 and 18 < b < 85 and a/b > 5 and x+a < w*.58 and y > h*.25):
            continue
        interior = img[y+5:y+b-5,x+5:x+a-5]
        if interior.size == 0 or np.mean(np.all(interior > 235, axis=2)) < .55:
            continue
        abaixo = img[y+b+5:min(h,y+b+110),x:x+a]
        if abaixo.size == 0:
            continue
        cinza = (abaixo.max(axis=2)-abaixo.min(axis=2)<12) & (abaixo.mean(axis=2)>175) & (abaixo.mean(axis=2)<225)
        if cinza.mean() < .20:
            continue
        candidatos.append((x+a//2,y+b//2))
    if len(candidatos) != 1:
        raise RuntimeError(f'Campo SAJ nao identificado com seguranca ({len(candidatos)} candidatos). Deixe a pagina de execucao fiscal visivel, com a borda azul do campo e o CAPTCHA abaixo.')
    if pg.size() != (w,h):
        raise RuntimeError('Escala da captura diferente da tela. Ajuste a escala do Windows.')
    return candidatos[0]

def iniciar():
    if not processos:
        messagebox.showwarning('Atenção', 'Nenhum processo válido.'); return
    if not messagebox.askokcancel('Teste', 'Em cinco segundos, deixe a pagina de consulta da Execucao Fiscal visivel. Nao e necessario posicionar o mouse.'): return
    botao.config(state='disabled')
    def tarefa():
        try:
            time.sleep(5)
            x, y = localizar_campo()
            pg.moveTo(x, y, duration=.35)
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
