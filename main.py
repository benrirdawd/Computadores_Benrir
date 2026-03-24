import os
import sqlite3
from datetime import datetime
import shutil
from tkinter import *
from tkinter import ttk, messagebox, filedialog
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter
import subprocess
import os
from tkinter import messagebox

# =============================
# TEMA
# =============================
tema = {
    "bg_main": "#f2f2f2",
    "bg_sidebar": "#1e1e1e",
    "txt_sidebar": "white",
    "bg_entry": "#3a3a3a",
    "txt_entry": "white",
    "bg_bt": "#3a7afe",
    "txt_bt": "white",
    "wh": "white",
    "txt_select_icon": "black"
}

# =============================
# BANCO DE DADOS
# =============================
db_path = os.path.expanduser("~/Documents/RirPlayer_Programa/backup/banco_local.db")
os.makedirs(os.path.dirname(db_path), exist_ok=True)

modo_edicao_dispositivo = False
id_em_edicao_dispositivo = None

criar_tabela = not os.path.exists(db_path)
conn = sqlite3.connect(db_path)
cursor = conn.cursor()

if criar_tabela:
    cursor.execute("""
        CREATE TABLE dispositivos (
            id INTEGER PRIMARY KEY,
            dispositivo TEXT,
            modelo TEXT,
            processador TEXT,
            ram TEXT,
            ssd TEXT,
            windows TEXT,
            observacao TEXT
        )
    """)
    conn.commit()

# =============================
# FUNÇÕES DB
# =============================
modo_edicao = False
id_em_edicao = None

def deletar_dispositivo():
    global modo_edicao_dispositivo, id_em_edicao_dispositivo

    if not modo_edicao_dispositivo or not id_em_edicao_dispositivo:
        print("Nenhum dispositivo em edição para deletar.")
        return

    confirmar = messagebox.askyesno(
        "Confirmar exclusão",
        f"Tem certeza que deseja deletar o dispositivo ID {id_em_edicao_dispositivo}?"
    )

    if not confirmar:
        return

    try:
        cursor.execute(
            "DELETE FROM dispositivos WHERE id = ?",
            (id_em_edicao_dispositivo,)
        )
        conn.commit()

        print(f"Dispositivo ID {id_em_edicao_dispositivo} deletado!")

        resetar_dispositivo_para_criacao()

    except Exception as e:
        print(f"Erro ao deletar dispositivo: {e}")

def resetar_dispositivo_para_criacao():
    global modo_edicao_dispositivo, id_em_edicao_dispositivo

    modo_edicao_dispositivo = False
    id_em_edicao_dispositivo = None

    atualizar_proximo_id()

    # Dispositivo
    combo_dispositivo.current(0)

    # Campos do dicionário entries
    for campo in ["MODELO", "PROCESSADOR", "RAM", "SSD", "WINDOWS", "OBSERVAÇÃO"]:
        entries[campo].delete(0, END)

    entry_id.grid()
    label_id_fake_dispositivo.grid_remove()

    btn_lupa_dispositivo.config(
        text="🔍",
        font=("Arial", 14),
        bg=tema["txt_entry"],
        fg=tema["txt_select_icon"],
        command=abrir_lista_dispositivos
    )

    btn_salvar.config(
        text="CRIAR DISPOSITIVO",
        command=salvar_dispositivo
    )

def carregar_dispositivo_por_id(event=None):
    global modo_edicao_dispositivo, id_em_edicao_dispositivo

    valor = entry_id.get().strip()
    if not valor.isdigit():
        atualizar_proximo_id()
        return

    try:
        cursor.execute(
            "SELECT * FROM dispositivos WHERE id = ?",
            (int(valor),)
        )
        dispositivo = cursor.fetchone()

        if dispositivo:
            modo_edicao_dispositivo = True
            id_em_edicao_dispositivo = dispositivo[0]

            entry_id.grid_remove()
            label_id_fake_dispositivo.config(text=str(dispositivo[0]))
            label_id_fake_dispositivo.grid()

            combo_dispositivo.set(dispositivo[1] or "")
            combo_dispositivo.delete(0, END)
            combo_dispositivo.insert(0, dispositivo[2] or "")

            campos = ["MODELO", "PROCESSADOR", "RAM", "SSD", "WINDOWS", "OBSERVAÇÃO"]
            for i, campo in enumerate(campos, start=2):
                entries[campo].delete(0, END)
                entries[campo].insert(0, dispositivo[i] or "")

            btn_lupa_dispositivo.config(
                text="✖",
                font=("Arial", 16, "bold"),
                bg="#c0392b",
                fg="white",
                activebackground="#e74c3c",
                activeforeground="white",
                command=deletar_dispositivo
            )

            btn_salvar.config(
                text="SALVAR EDIÇÃO",
                command=salvar_dispositivo_edc
            )

        else:
            resetar_dispositivo_para_criacao()

    except Exception as e:
        print(f"Erro ao carregar dispositivo: {e}")
        resetar_dispositivo_para_criacao()

def abrir_lista_dispositivos():
    try:
        cursor.execute(
            "SELECT id, dispositivo, modelo FROM dispositivos ORDER BY id ASC"
        )
        dispositivos = cursor.fetchall()

        if not dispositivos:
            print("Nenhum dispositivo cadastrado.")
            return

        janela_lista = Toplevel(janela)
        janela_lista.title("Lista de Dispositivos")
        janela_lista.geometry("450x500")
        janela_lista.configure(bg=tema["bg_main"])

        Label(
            janela_lista,
            text="Dispositivos Cadastrados",
            font=("Arial", 16, "bold"),
            bg=tema["bg_main"]
        ).pack(pady=(10, 0))

        entrada_busca = Entry(
            janela_lista,
            font=("Arial", 13),
            bg=tema["wh"],
            fg="black",
            insertbackground="black"
        )
        entrada_busca.pack(fill="x", padx=10, pady=(10, 5))

        lista = Listbox(
            janela_lista,
            font=("Arial", 14),
            bg=tema["wh"],
            fg=tema["txt_select_icon"]
        )
        lista.pack(fill="both", expand=True, padx=10, pady=10)

        def atualizar_lista(filtro=""):
            lista.delete(0, END)
            for d in dispositivos:
                texto = f"{d[0]} - {d[1]} ({d[2]})"
                if filtro.lower() in texto.lower():
                    lista.insert(END, texto)

        atualizar_lista()

        def ao_digitar(event):
            atualizar_lista(entrada_busca.get())

        def ao_selecionar(event):
            selecao = lista.curselection()
            if selecao:
                valor = lista.get(selecao[0])
                id_disp = valor.split(" - ")[0].strip()

                entry_id.delete(0, END)
                entry_id.insert(0, id_disp)
                carregar_dispositivo_por_id()

                janela_lista.destroy()

        entrada_busca.bind("<KeyRelease>", ao_digitar)
        lista.bind("<Double-Button-1>", ao_selecionar)

    except Exception as e:
        print(f"Erro ao abrir lista de dispositivos: {e}")

def atualizar_proximo_id():
    cursor.execute("SELECT MAX(id) FROM dispositivos")
    ultimo = cursor.fetchone()[0]
    entry_id.delete(0, END)
    entry_id.insert(0, str((ultimo or 0) + 1))

def limpar_formulario():
    global modo_edicao, id_em_edicao
    modo_edicao = False
    id_em_edicao = None

    for e in entries.values():
        e.delete(0, END)

    combo_dispositivo.current(0)
    btn_salvar.config(text="CRIAR")
    atualizar_proximo_id()

def salvar_dispositivo():
    global modo_edicao, id_em_edicao

    dados = (
        entry_id.get(),
        combo_dispositivo.get(),
        entries["MODELO"].get(),
        entries["PROCESSADOR"].get(),
        entries["RAM"].get(),
        entries["SSD"].get(),
        entries["WINDOWS"].get(),
        entries["OBSERVAÇÃO"].get()
    )

    if not dados[1]:
        messagebox.showwarning("Erro", "Selecione o dispositivo")
        return

    try:
        cursor.execute("""
            INSERT INTO dispositivos
            VALUES (?, ?, ?, ?, ?, ?, ?, ?)
        """, dados)
        conn.commit()
        limpar_formulario()

    except Exception as e:
        messagebox.showerror("Erro", str(e))

def salvar_dispositivo_edc():
    global modo_edicao_dispositivo, id_em_edicao_dispositivo

    if not id_em_edicao_dispositivo:
        messagebox.showwarning("Erro", "Nenhum dispositivo em edição selecionado.")
        return

    dados = (
        combo_dispositivo.get(),
        entries["MODELO"].get(),
        entries["PROCESSADOR"].get(),
        entries["RAM"].get(),
        entries["SSD"].get(),
        entries["WINDOWS"].get(),
        entries["OBSERVAÇÃO"].get(),
        id_em_edicao_dispositivo  # <- ID no final para WHERE
    )

    if not dados[0]:
        messagebox.showwarning("Erro", "Selecione o dispositivo")
        return

    try:
        cursor.execute("""
            UPDATE dispositivos SET
            dispositivo=?, modelo=?, processador=?, ram=?, ssd=?, windows=?, observacao=?
            WHERE id=?
        """, dados)
        conn.commit()
        messagebox.showinfo("Sucesso", "Dispositivo atualizado com sucesso!")
        resetar_dispositivo_para_criacao()

    except Exception as e:
        messagebox.showerror("Erro", str(e))

def carregar_por_id(event=None):
    global modo_edicao, id_em_edicao

    valor = entry_id.get().strip()
    if not valor.isdigit():
        atualizar_proximo_id()
        return

    cursor.execute("SELECT * FROM dispositivos WHERE id=?", (valor,))
    item = cursor.fetchone()

    if item:
        modo_edicao = True
        id_em_edicao = item[0]

        combo_dispositivo.set(item[1])
        entries["MODELO"].insert(0, item[2] or "")
        entries["PROCESSADOR"].insert(0, item[3] or "")
        entries["RAM"].insert(0, item[4] or "")
        entries["SSD"].insert(0, item[5] or "")
        entries["WINDOWS"].insert(0, item[6] or "")
        entries["OBSERVAÇÃO"].insert(0, item[7] or "")

        btn_salvar.config(text="SALVAR EDIÇÃO")
    else:
        atualizar_proximo_id()

# =============================
# BACKUP
# =============================
def criar_pasta_backup():
    pasta = os.path.expanduser("~/Documents/RirPlayer_Programa/backup")
    os.makedirs(pasta, exist_ok=True)
    return pasta

def gerar_backup():
    try:
        destino = os.path.join(
            criar_pasta_backup(),
            f"backup_{datetime.now().strftime('%d-%m-%Y_%H-%M-%S')}.db"
        )
        shutil.copy(db_path, destino)
        label_backup.config(text=f"Backup {datetime.now().strftime('%d/%m/%Y %H:%M')}")
        messagebox.showinfo("Backup", "Backup criado com sucesso!")
    except Exception as e:
        messagebox.showerror("Erro", str(e))

def gerar_relatorio():
    try:
        # Buscar todos os dispositivos
        cursor.execute("""
            SELECT dispositivo, modelo, processador, ram, ssd, windows, observacao
            FROM dispositivos
        """)
        dispositivos = cursor.fetchall()

        # Criar o workbook
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "DISPOSITIVOS"

        # HEADERS (lista fixa, como no exemplo)
        headers = [
            "DISPOSITIVO",
            "MODELO",
            "PROCESSADOR",
            "RAM",
            "SSD",
            "WINDOWS",
            "OBSERVAÇÃO"
        ]

        ws.append(headers)

        # Estilos
        fonte_padrao = Font(name="Aptos Display", size=12)
        alinhamento_centralizado = Alignment(horizontal="center", vertical="center")
        borda_preta = Border(
            left=Side(style="thin", color="FF000000"),
            right=Side(style="thin", color="FF000000"),
            top=Side(style="thin", color="FF000000"),
            bottom=Side(style="thin", color="FF000000"),
        )

        # Estilo do cabeçalho (FUNDO PRETO CORRETO)
        for col_num, header in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col_num)
            cell.font = Font(
                name="Aptos Display",
                bold=True,
                color="FFFFFFFF",
                size=12
            )
            cell.fill = PatternFill(
                start_color="FF000000",
                end_color="FF000000",
                fill_type="solid"
            )
            cell.alignment = alinhamento_centralizado
            cell.border = borda_preta

        # Dados
        for dispositivo in dispositivos:
            ws.append(list(dispositivo))

        # Aplicar estilos nas células
        for row in ws.iter_rows(
            min_row=2,
            max_row=ws.max_row,
            min_col=1,
            max_col=len(headers)
        ):
            for cell in row:
                cell.font = fonte_padrao
                cell.alignment = alinhamento_centralizado
                cell.border = borda_preta

            # DISPOSITIVO (coluna A) – destaque azul
            dispositivo_cell = row[0]
            dispositivo_cell.fill = PatternFill(
                start_color="FF0070C0",
                end_color="FF0070C0",
                fill_type="solid"
            )
            dispositivo_cell.font = Font(
                name="Aptos Display",
                size=12,
                color="FFFFFFFF"
            )

        # Ajustar largura das colunas
        for col in ws.columns:
            col_letter = get_column_letter(col[0].column)
            ws.column_dimensions[col_letter].width = 22

        # Salvar automaticamente em Documents/dispositivos
        documentos = os.path.join(os.path.expanduser("~"), "Documents")
        pasta_destino = os.path.join(documentos, "dispositivos")
        os.makedirs(pasta_destino, exist_ok=True)

        caminho_arquivo = os.path.join(
            pasta_destino,
            "relatorio_dispositivos.xlsx"
        )

        try:
            wb.save(caminho_arquivo)
        except PermissionError:
            messagebox.showerror(
                "Erro",
                "Feche o arquivo Excel antes de gerar o relatório."
            )
            return

        # Abrir o arquivo
        subprocess.Popen(['start', '', caminho_arquivo], shell=True)

    except Exception as e:
        messagebox.showerror("Erro", f"Erro ao gerar relatório:\n{e}")

def selecionar_backup(event=None):
    global conn, cursor

    arquivo = filedialog.askopenfilename(
        initialdir=criar_pasta_backup(),
        filetypes=[("Banco SQLite", "*.db")]
    )

    if arquivo:
        shutil.copy2(arquivo, db_path)
        try:
            conn.close()
        except:
            pass

        conn = sqlite3.connect(db_path)
        cursor = conn.cursor()
        atualizar_proximo_id()
        label_backup.config(text=f"Backup restaurado: {os.path.basename(arquivo)}")
        messagebox.showinfo("Backup", "Backup restaurado com sucesso!")

# =============================
# INTERFACE
# =============================
janela = Tk()
janela.title("Controle de Dispositivos")
janela.geometry("1000x600")
janela.configure(bg=tema["bg_main"])

# Combobox style
style = ttk.Style()
style.theme_use("default")
style.configure("Dark.TCombobox",
    fieldbackground=tema["bg_entry"],
    background=tema["bg_entry"],
    foreground="white"
)

# Sidebar
sidebar = Frame(janela, bg=tema["bg_sidebar"], width=200)
sidebar.pack(side="left", fill="y")
sidebar.pack_propagate(False)

# Main
main = Frame(janela, bg=tema["bg_main"])
main.pack(side="left", fill="both", expand=True)

telas = []

def trocar_tela(i):
    for t in telas:
        t.pack_forget()
    telas[i].pack(fill="both", expand=True)
    resetar_dispositivo_para_criacao()

Button(sidebar, text="ITENS", font=("Arial", 16, "bold"),
       bg=tema["bg_sidebar"], fg="white",
       relief="flat", command=lambda: trocar_tela(0)).pack(fill="x", pady=20)

Button(sidebar, text="OPÇÕES", font=("Arial", 16, "bold"),
       bg=tema["bg_sidebar"], fg="white",
       relief="flat", command=lambda: trocar_tela(1)).pack(fill="x")

# =============================
# TELA ITENS
# =============================
tela_itens = Frame(main, bg=tema["bg_main"])
tela_itens.pack(fill="both", expand=True)

form = Frame(tela_itens, bg=tema["bg_main"])
form.pack(padx=30, pady=30, fill="both", expand=True)
form.columnconfigure(1, weight=1)

def label(txt, row):
    Label(form, text=txt, font=("Arial", 12, "bold"),
          bg=tema["bg_main"]).grid(row=row, column=0, sticky="w", pady=8)

# ID
label("ID", 0)
frame_id = Frame(form, bg=tema["bg_main"])
frame_id.grid(row=0, column=1, sticky="ew")
frame_id.columnconfigure(0, weight=1)

entry_id = Entry(frame_id, bg=tema["bg_entry"], fg="white",
                 insertbackground="white", relief="flat", font=("Arial", 14),)
entry_id.grid(row=0, column=0, sticky="ew")
entry_id.bind("<Return>", abrir_lista_dispositivos)

label_id_fake_dispositivo = Label(
    frame_id,
    text="",
    font=("Arial", 14),
    bg=tema["txt_entry"],
    fg=tema["bg_entry"],
    anchor="w",
    relief="sunken",
    cursor="hand2"
)

label_id_fake_dispositivo.grid(row=0, column=0, sticky="ew")
label_id_fake_dispositivo.grid_remove()

label_id_fake_dispositivo.bind("<Button-1>", lambda e: resetar_dispositivo_para_criacao())

btn_lupa_dispositivo = Button(
    frame_id,
    text="🔍",
    font=("Arial", 14),
    relief="flat",
    bg=tema["txt_entry"],
    command=abrir_lista_dispositivos,
    cursor="hand2"
)
btn_lupa_dispositivo.grid(row=0, column=1, padx=5)

# DISPOSITIVO
label("DISPOSITIVO", 1)
combo_dispositivo = ttk.Combobox(
    form, values=["", "NOTEBOOK", "PC"],
    state="readonly", style="Dark.TCombobox"
)
combo_dispositivo.grid(row=1, column=1, sticky="ew")
combo_dispositivo.current(0)

# CAMPOS
entries = {}
campos = ["MODELO", "PROCESSADOR", "RAM", "SSD", "WINDOWS", "OBSERVAÇÃO"]

for i, campo in enumerate(campos, start=2):
    label(campo, i)
    e = Entry(form, bg=tema["bg_entry"], fg="white",
              insertbackground="white", relief="flat")
    e.grid(row=i, column=1, sticky="ew")
    entries[campo] = e

btn_salvar = Button(
    form, text="CRIAR", height=2,
    bg=tema["bg_bt"], fg="white",
    font=("Arial", 14, "bold"),
    relief="flat", command=salvar_dispositivo
)
btn_salvar.grid(row=len(campos)+2, column=0, columnspan=2, sticky="ew", pady=20)

telas.append(tela_itens)

# =============================
# TELA OPÇÕES
# =============================
tela_opcoes = Frame(main, bg=tema["bg_main"])
container = Frame(tela_opcoes, bg=tema["bg_main"])
container.pack(padx=30, pady=30, fill="both", expand=True)

Label(container, text="BACKUP ATUAL", font=("Arial", 14, "bold"),
      bg=tema["bg_main"]).pack(anchor="w")

frame_backup = Frame(container, bg=tema["bg_entry"], height=40)
frame_backup.pack(fill="x", pady=10)

label_backup = Label(frame_backup, text="Nenhum backup",
                     bg=tema["bg_entry"], fg="white", anchor="w", padx=10)
label_backup.pack(fill="both", expand=True)

frame_backup.bind("<Button-1>", selecionar_backup)
label_backup.bind("<Button-1>", selecionar_backup)

Button(container, text="GERAR BACKUP",
       font=("Arial", 14, "bold"),
       bg=tema["bg_bt"], fg="white",
       relief="flat", command=gerar_backup).pack(pady=10)

Button(container, text="GERAR RELATORIO",
       font=("Arial", 14, "bold"),
       bg=tema["bg_bt"], fg="white",
       relief="flat", command=gerar_relatorio).pack(pady=10)

telas.append(tela_opcoes)

# =============================
# START
# =============================
atualizar_proximo_id()
janela.mainloop()
