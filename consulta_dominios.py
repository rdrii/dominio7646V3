import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import threading
import time
import requests
from bs4 import BeautifulSoup
import os
from datetime import datetime
from openpyxl import load_workbook
import sys

# ================================
# Funções auxiliares
# ================================
def formatar_data_br(data_iso):
    if not data_iso:
        return ""
    try:
        dt = datetime.fromisoformat(data_iso.replace("Z", "+00:00"))
        return dt.strftime("%d/%m/%Y")
    except:
        return data_iso

# ================================
# Consultas
# ================================
def consultar_br(domain):
    info = {
        "Dominio": domain,
        "Origem": "Registro.br",
        "Expiração": "",
        "Servidor DNS": "",
        "Disponibilidade": "",
        "Dono/Entidade": ""
    }
    try:
        url = f"https://rdap.registro.br/domain/{domain}"
        resp = requests.get(url, timeout=10)
        if resp.status_code == 404:
            info["Disponibilidade"] = "Domínio disponível"
            return info
        resp.raise_for_status()
        data = resp.json()
        info["Disponibilidade"] = "Registrado"

        for ev in data.get("events", []):
            if ev.get("eventAction", "").lower() == "expiration":
                info["Expiração"] = formatar_data_br(ev.get("eventDate"))
                break

        ns_list = [ns.get("ldhName") for ns in data.get("nameservers", []) if ns.get("ldhName")]
        info["Servidor DNS"] = ", ".join(ns_list)

        entities = data.get("entities", [])
        donos = [ent.get("handle", "Desconhecido") for ent in entities if ent.get("roles")]
        info["Dono/Entidade"] = ", ".join(donos) if donos else "Desconhecido"

        # Extra via site
        try:
            url_whois = f"https://registro.br/tecnologia/ferramentas/whois/?search={domain}"
            resp_site = requests.get(url_whois, timeout=10)
            resp_site.raise_for_status()
            soup = BeautifulSoup(resp_site.text, "html.parser")
            td_owner = soup.find("td", {"class": "cell-ownerhandle"})
            if td_owner:
                span = td_owner.find("span", {"class": "link"})
                if span and span.has_attr("title"):
                    info["Dono/Entidade"] = span["title"].strip()
        except:
            pass

    except Exception as e:
        info["Disponibilidade"] = "Erro"
        info["Origem"] = str(e)
    return info

def consultar_rdap(domain):
    info = {
        "Dominio": domain,
        "Origem": "RDAP.org",
        "Expiração": "",
        "Servidor DNS": "",
        "Disponibilidade": "",
        "Dono/Entidade": ""
    }
    try:
        url = f"https://rdap.org/domain/{domain}"
        resp = requests.get(url, timeout=10)
        if resp.status_code == 404:
            info["Disponibilidade"] = "Domínio disponível"
            return info
        resp.raise_for_status()
        data = resp.json()
        info["Disponibilidade"] = "Registrado"

        for ev in data.get("events", []):
            if ev.get("eventAction", "").lower() in ["expiration", "expires", "expiry"]:
                info["Expiração"] = formatar_data_br(ev.get("eventDate"))
                break

        ns_list = [ns.get("ldhName") for ns in data.get("nameservers", []) if ns.get("ldhName")]
        info["Servidor DNS"] = ", ".join(ns_list)

        entities = data.get("entities", [])
        donos = [ent.get("handle", "Desconhecido") for ent in entities if ent.get("roles")]
        info["Dono/Entidade"] = ", ".join(donos) if donos else "Desconhecido"

    except Exception as e:
        info["Disponibilidade"] = "Erro"
        info["Origem"] = str(e)
    return info

# ================================
# Função principal em thread
# ================================
def processar_dominios():
    global paused, running, results

    total = len(domains)
    results = []

    for i, domain in enumerate(domains):
        if not running:
            break

        while paused:
            time.sleep(0.2)

        listbox.insert(tk.END, f"Consultando: {domain}")
        listbox.yview_moveto(1)
        root.update_idletasks()

        if domain.endswith(".br"):
            info = consultar_br(domain)
            time.sleep(1)  # delay maior para Registro.br
        else:
            info = consultar_rdap(domain)
            time.sleep(0.3)  # delay menor para domínios internacionais

        results.append(info)
        progress["value"] = (i + 1) / total * 100
        root.update_idletasks()

    listbox.insert(tk.END, "\nConsulta finalizada!")
    progress["value"] = 100
    root.update_idletasks()

# ================================
# Funções de interface
# ================================
def carregar_lista():
    global domains
    filepath = filedialog.askopenfilename(title="Selecione lista de domínios",
                                          filetypes=[("Text files", "*.txt")])
    if filepath:
        with open(filepath, "r") as f:
            domains = [line.strip() for line in f if line.strip()]
        listbox.insert(tk.END, f"Lista carregada: {len(domains)} domínios")

def iniciar_consulta():
    global running, paused
    if not domains:
        messagebox.showwarning("Aviso", "Nenhuma lista de domínios carregada!")
        return
    running = True
    paused = False
    threading.Thread(target=processar_dominios, daemon=True).start()

def pausar_consulta():
    global paused
    paused = not paused
    btn_pause.config(text="Retomar" if paused else "Pausar")

def salvar_excel():
    if not results:
        messagebox.showwarning("Aviso", "Nenhum resultado para salvar!")
        return

    filepath = filedialog.asksaveasfilename(defaultextension=".xlsm",
                                            filetypes=[("Excel Macro-Enabled Workbook", "*.xlsm")])
    if not filepath:
        return

    # Localiza o arquivo modelo.xlsm mesmo no executável
    if getattr(sys, 'frozen', False):
        base_path = sys._MEIPASS
    else:
        base_path = os.path.abspath(".")

    modelo_path = os.path.join(base_path, "modelo.xlsm")

    wb = load_workbook(modelo_path, keep_vba=True)
    ws = wb.active
    ws.title = "Resultados"

    headers = ["Dominio", "Disponibilidade", "Origem", "Expiração", "Servidor DNS", "Dono/Entidade"]
    ws.append(headers)

    for res in results:
        ws.append([res.get(h, "") for h in headers])

    wb.save(filepath)
    messagebox.showinfo("Sucesso", f"Resultados salvos em {filepath}")

# ================================
# Variáveis globais
# ================================
domains = []
results = []
running = False
paused = False

# ================================
# Interface Tkinter
# ================================
root = tk.Tk()
root.title("Consulta de Domínios")
root.geometry("700x500")

frame_btn = tk.Frame(root)
frame_btn.pack(pady=5)

btn_load = tk.Button(frame_btn, text="Carregar Lista", command=carregar_lista)
btn_load.pack(side=tk.LEFT, padx=5)

btn_start = tk.Button(frame_btn, text="Iniciar", command=iniciar_consulta)
btn_start.pack(side=tk.LEFT, padx=5)

btn_pause = tk.Button(frame_btn, text="Pausar", command=pausar_consulta)
btn_pause.pack(side=tk.LEFT, padx=5)

btn_save = tk.Button(frame_btn, text="Salvar em Excel", command=salvar_excel)
btn_save.pack(side=tk.LEFT, padx=5)

listbox = tk.Listbox(root, width=100, height=20)
listbox.pack(padx=10, pady=10)

progress = ttk.Progressbar(root, length=650)
progress.pack(padx=10, pady=10)

root.mainloop()
