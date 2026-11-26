import tkinter as tk
from tkinter import ttk
from tkinter import messagebox
import subprocess
import os
from openpyxl import load_workbook


def aggiorna():
    try:

        subprocess.run(
            ["py", "aggiorna_dati.py"]
        )

        messagebox.showinfo(
            "Aggiornamento",
            "Dati aggiornati"
        )

    except Exception as e:

        messagebox.showerror(
            "Errore",
            str(e)
        )


def genera():
    try:

        subprocess.run(
            ["py", "pronostici_v3.py"]
        )

        carica_tabella()

        messagebox.showinfo(
            "Pronostici",
            "Pronostici generati"
        )

    except Exception as e:

        messagebox.showerror(
            "Errore",
            str(e)
        )


def apri_excel():

    if os.path.exists("Pronostici_V4.xlsx"):

        os.startfile(
            "Pronostici_V4.xlsx"
        )


def carica_tabella():

    for item in tree.get_children():
        tree.delete(item)

    if not os.path.exists("Pronostici_V4.xlsx"):
        return

    wb = load_workbook(
        "Pronostici_V4.xlsx"
    )

    ws = wb.active

    for row in ws.iter_rows(
        min_row=2,
        values_only=True
    ):

        tree.insert(
            "",
            "end",
            values=(

                row[1],   # Campionato
                row[2],   # Casa
                row[3],   # Trasferta

                row[8],   # Pronostico

                row[9],   # %1
                row[10],  # %X
                row[11],  # %2

                row[12],  # Doppia Chance
                row[13],  # Over/Under
                row[14],  # Gol/NoGol

                row[15],  # Affidabilita
                row[16],  # Valore
                row[17]   # Risultato
            )
        )

    wb.close()


root = tk.Tk()

root.title(
    "Pronostici Calcio Pro"
)

root.geometry(
    "1500x700"
)

titolo = tk.Label(
    root,
    text="⚽ PRONOSTICI CALCIO PRO ⚽",
    font=("Arial", 18, "bold")
)

titolo.pack(
    pady=10
)

frame = tk.Frame(root)
frame.pack()

tk.Button(
    frame,
    text="Aggiorna Dati",
    width=20,
    command=aggiorna
).grid(row=0, column=0, padx=5)

tk.Button(
    frame,
    text="Genera Pronostici",
    width=20,
    command=genera
).grid(row=0, column=1, padx=5)

tk.Button(
    frame,
    text="Apri Excel",
    width=20,
    command=apri_excel
).grid(row=0, column=2, padx=5)

colonne = (

    "Campionato",

    "Casa",
    "Trasferta",

    "Pronostico",

    "%1",
    "%X",
    "%2",

    "Doppia",

    "Over/Under",

    "Gol/NoGol",

    "Affidabilita",

    "Valore",

    "Ris. Stimato"
)

tree = ttk.Treeview(
    root,
    columns=colonne,
    show="headings"
)

for colonna in colonne:

    tree.heading(
        colonna,
        text=colonna
    )

    tree.column(
        colonna,
        width=110,
        anchor="center"
    )

tree.pack(
    fill="both",
    expand=True,
    padx=10,
    pady=10
)

scroll_y = ttk.Scrollbar(
    tree,
    orient="vertical",
    command=tree.yview
)

tree.configure(
    yscrollcommand=scroll_y.set
)

carica_tabella()

root.mainloop()