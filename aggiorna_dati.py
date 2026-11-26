import json
import requests

with open("config.json", "r", encoding="utf-8") as f:
    config = json.load(f)

API_KEY = config["api_key"]

headers = {
    "X-Auth-Token": API_KEY
}

competizioni = {
    "Serie A": "SA",
    "Serie B": "SB",
    "Premier League": "PL",
    "Bundesliga": "BL1",
    "La Liga": "PD"
}

for nome, codice in competizioni.items():
    print(f"\n--- {nome} ---")

    url = f"https://api.football-data.org/v4/competitions/{codice}/matches"

    risposta = requests.get(url, headers=headers)

    print("Codice risposta:", risposta.status_code)

    if risposta.status_code == 200:
        dati = risposta.json()
        print("Partite trovate:", len(dati.get("matches", [])))
    else:
        print(risposta.text)