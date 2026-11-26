import json
import requests
from openpyxl import Workbook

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

wb = Workbook()

foglio_pron = wb.active
foglio_pron.title = "Pronostici"

foglio_pron.append([
    "Data",
    "Campionato",
    "Casa",
    "Trasferta",
    "Pronostico",
    "%1",
    "%X",
    "%2",
    "Affidabilita",
    "Risultato Stimato"
])

pronostici = []

for nome, codice in competizioni.items():

    print("Analizzo", nome)

    url = f"https://api.football-data.org/v4/competitions/{codice}/matches"

    risposta = requests.get(
        url,
        headers=headers
    )

    if risposta.status_code != 200:
        print("Errore", nome)
        continue

    dati = risposta.json()

    statistiche = {}

    # Calcolo statistiche squadre
    for partita in dati["matches"]:

        stato = partita["status"]

        casa = partita["homeTeam"]["name"]
        trasferta = partita["awayTeam"]["name"]

        if casa not in statistiche:
            statistiche[casa] = {
                "gf": 0,
                "partite": 0
            }

        if trasferta not in statistiche:
            statistiche[trasferta] = {
                "gf": 0,
                "partite": 0
            }

        if stato == "FINISHED":

            gol_casa = partita["score"]["fullTime"]["home"]
            gol_trasferta = partita["score"]["fullTime"]["away"]

            statistiche[casa]["gf"] += gol_casa
            statistiche[casa]["partite"] += 1

            statistiche[trasferta]["gf"] += gol_trasferta
            statistiche[trasferta]["partite"] += 1

    # Pronostici partite future
    for partita in dati["matches"]:

        stato = partita["status"]

        if stato not in ["TIMED", "SCHEDULED"]:
            continue

        casa = partita["homeTeam"]["name"]
        trasferta = partita["awayTeam"]["name"]

        data_partita = partita["utcDate"]

        media_casa = 0
        media_trasferta = 0

        if statistiche[casa]["partite"] > 0:
            media_casa = (
                statistiche[casa]["gf"]
                / statistiche[casa]["partite"]
            )

        if statistiche[trasferta]["partite"] > 0:
            media_trasferta = (
                statistiche[trasferta]["gf"]
                / statistiche[trasferta]["partite"]
            )

        differenza = media_casa - media_trasferta

        prob1 = 33
        probx = 34
        prob2 = 33

        if differenza > 0:

            prob1 = min(
                85,
                round(50 + differenza * 15)
            )

            prob2 = max(
                5,
                100 - prob1 - 15
            )

            probx = 100 - prob1 - prob2

        elif differenza < 0:

            differenza = abs(differenza)

            prob2 = min(
                85,
                round(50 + differenza * 15)
            )

            prob1 = max(
                5,
                100 - prob2 - 15
            )

            probx = 100 - prob1 - prob2

        if prob1 > prob2 and prob1 > probx:
            pronostico = "1"
        elif prob2 > prob1 and prob2 > probx:
            pronostico = "2"
        else:
            pronostico = "X"

        scarto = abs(media_casa - media_trasferta)

        if scarto > 1:
            affidabilita = "Alta"
        elif scarto > 0.5:
            affidabilita = "Media"
        else:
            affidabilita = "Bassa"

        risultato = (
            f"{round(media_casa)}-{round(media_trasferta)}"
        )

        pronostici.append([
            data_partita,
            nome,
            casa,
            trasferta,
            pronostico,
            f"{prob1}%",
            f"{probx}%",
            f"{prob2}%",
            affidabilita,
            risultato
        ])

# Ordina per data
pronostici.sort(key=lambda x: x[0])

for riga in pronostici:
    foglio_pron.append(riga)

wb.save("Pronostici_V3.xlsx")

print()
print("Creato Pronostici_V3.xlsx")