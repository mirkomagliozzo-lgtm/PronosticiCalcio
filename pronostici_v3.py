import json
import requests
from openpyxl import Workbook

# CONFIG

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

# EXCEL

wb = Workbook()
ws = wb.active
ws.title = "Pronostici"

ws.append([
    "Data",
    "Campionato",
    "Casa",
    "Trasferta",
    "Gol Fatti Casa",
    "Gol Subiti Casa",
    "Gol Fatti Trasferta",
    "Gol Subiti Trasferta",
    "Pronostico",
    "%1",
    "%X",
    "%2",
    "Doppia Chance",
    "Over/Under",
    "Gol/NoGol",
    "Affidabilita",
    "Valore",
    "Risultato Stimato"
])

pronostici = []

for nome, codice in competizioni.items():

    print("Analizzo", nome)

    url = f"https://api.football-data.org/v4/competitions/{codice}/matches"

    r = requests.get(
        url,
        headers=headers
    )

    if r.status_code != 200:
        print("Errore", nome, r.status_code)
        continue

    dati = r.json()

    statistiche = {}

    # Statistiche partite concluse

    for partita in dati["matches"]:

        casa = partita["homeTeam"]["name"]
        trasferta = partita["awayTeam"]["name"]

        if casa not in statistiche:
            statistiche[casa] = {
                "gf": 0,
                "gs": 0,
                "partite": 0
            }

        if trasferta not in statistiche:
            statistiche[trasferta] = {
                "gf": 0,
                "gs": 0,
                "partite": 0
            }

        if partita["status"] == "FINISHED":

            gol_casa = partita["score"]["fullTime"]["home"]
            gol_trasferta = partita["score"]["fullTime"]["away"]

            statistiche[casa]["gf"] += gol_casa
            statistiche[casa]["gs"] += gol_trasferta
            statistiche[casa]["partite"] += 1

            statistiche[trasferta]["gf"] += gol_trasferta
            statistiche[trasferta]["gs"] += gol_casa
            statistiche[trasferta]["partite"] += 1

    # Pronostici future

    for partita in dati["matches"]:

        if partita["status"] not in ["TIMED", "SCHEDULED"]:
            continue

        casa = partita["homeTeam"]["name"]
        trasferta = partita["awayTeam"]["name"]
        data = partita["utcDate"]

        if (
            statistiche[casa]["partite"] == 0 or
            statistiche[trasferta]["partite"] == 0
        ):
            continue

        att_casa = (
            statistiche[casa]["gf"] /
            statistiche[casa]["partite"]
        )

        dif_casa = (
            statistiche[casa]["gs"] /
            statistiche[casa]["partite"]
        )

        att_trasf = (
            statistiche[trasferta]["gf"] /
            statistiche[trasferta]["partite"]
        )

        dif_trasf = (
            statistiche[trasferta]["gs"] /
            statistiche[trasferta]["partite"]
        )

        gol_attesi_casa = (
            att_casa + dif_trasf
        ) / 2

        gol_attesi_trasf = (
            att_trasf + dif_casa
        ) / 2

        diff = gol_attesi_casa - gol_attesi_trasf

        prob1 = 33
        probx = 34
        prob2 = 33

        if diff > 0:

            prob1 = min(
                85,
                round(50 + diff * 15)
            )

            prob2 = max(
                5,
                100 - prob1 - 15
            )

            probx = 100 - prob1 - prob2

        elif diff < 0:

            diff = abs(diff)

            prob2 = min(
                85,
                round(50 + diff * 15)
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

        if pronostico == "1":
            doppia = "1X"
        elif pronostico == "2":
            doppia = "X2"
        else:
            doppia = "12"

        totale_gol = (
            gol_attesi_casa +
            gol_attesi_trasf
        )

        if totale_gol >= 2.5:
            over_under = "Over 2.5"
        else:
            over_under = "Under 2.5"

        if (
            gol_attesi_casa >= 1 and
            gol_attesi_trasf >= 1
        ):
            gol_nogol = "Gol"
        else:
            gol_nogol = "NoGol"

        scarto = abs(
            gol_attesi_casa -
            gol_attesi_trasf
        )

        if scarto > 1:
            affidabilita = "Alta"
        elif scarto > 0.5:
            affidabilita = "Media"
        else:
            affidabilita = "Bassa"

        prob_max = max(
            prob1,
            probx,
            prob2
        )

        if affidabilita == "Alta" and prob_max >= 65:
            valore = "TOP"
        elif prob_max >= 55:
            valore = "BUONO"
        else:
            valore = "RISCHIOSO"

        risultato = (
            f"{round(gol_attesi_casa)}-"
            f"{round(gol_attesi_trasf)}"
        )

        pronostici.append([
            data,
            nome,
            casa,
            trasferta,
            round(att_casa, 2),
            round(dif_casa, 2),
            round(att_trasf, 2),
            round(dif_trasf, 2),
            pronostico,
            f"{prob1}%",
            f"{probx}%",
            f"{prob2}%",
            doppia,
            over_under,
            gol_nogol,
            affidabilita,
            valore,
            risultato
        ])

# ORDINA I PRONOSTICI PER DATA

pronostici.sort(key=lambda x: x[0])

for riga in pronostici:
    ws.append(riga)

# CREA FILE TESTO PER L'APP

with open("pronostici.txt", "w", encoding="utf-8") as f:

    f.write("PRONOSTICI CALCIO\n")
    f.write("=" * 80 + "\n\n")

    for riga in pronostici:

        campionato = riga[1]
        casa = riga[2]
        trasferta = riga[3]
        pronostico = riga[8]
        p1 = riga[9]
        px = riga[10]
        p2 = riga[11]
        affidabilita = riga[15]
        valore = riga[16]
        risultato = riga[17]

        testo = (
            f"{campionato} | "
            f"{casa} vs {trasferta} | "
            f"Pronostico: {pronostico} | "
            f"1={p1} X={px} 2={p2} | "
            f"Affidabilità: {affidabilita} | "
            f"Valore: {valore} | "
            f"Ris. Stimato: {risultato}"
        )

        f.write(testo + "\n")

# SALVA EXCEL

wb.save("Pronostici_V4.xlsx")

print()
print("Creato Pronostici_V4.xlsx")
print("Creato pronostici.txt")
print(f"Pronostici generati: {len(pronostici)}")