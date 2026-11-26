import json
import requests
from openpyxl import Workbook
from collections import defaultdict

# CONFIGURAZIONE

with open("config.json", "r", encoding="utf-8") as f:
    config = json.load(f)

headers = {
    "X-Auth-Token": config["api_key"]
}

competizioni = {
    "SerieA": "SA",
    "PremierLeague": "PL",
    "Bundesliga": "BL1",
    "LaLiga": "PD"
}

# CREAZIONE FILE EXCEL

wb = Workbook()
wb.remove(wb.active)

# STATISTICHE SQUADRE

statistiche = defaultdict(lambda: {
    "partite": 0,
    "gol_fatti": 0,
    "gol_subiti": 0,
    "vittorie": 0,
    "pareggi": 0,
    "sconfitte": 0
})

partite_future = []

# DOWNLOAD DATI

for nome, codice in competizioni.items():

    print("Scaricamento:", nome)

    ws = wb.create_sheet(nome)

    ws.append([
        "Data",
        "Casa",
        "Trasferta",
        "Gol Casa",
        "Gol Trasferta",
        "Stato"
    ])

    url = f"https://api.football-data.org/v4/competitions/{codice}/matches"

    risposta = requests.get(url, headers=headers)

    if risposta.status_code != 200:
        print(nome, "errore", risposta.status_code)
        continue

    dati = risposta.json()

    for partita in dati["matches"]:

        casa = partita["homeTeam"]["name"]
        trasferta = partita["awayTeam"]["name"]

        stato = partita["status"]

        gol_casa = partita["score"]["fullTime"]["home"]
        gol_trasferta = partita["score"]["fullTime"]["away"]

        ws.append([
            partita["utcDate"],
            casa,
            trasferta,
            gol_casa,
            gol_trasferta,
            stato
        ])

        if stato == "FINISHED":

            statistiche[casa]["partite"] += 1
            statistiche[casa]["gol_fatti"] += 