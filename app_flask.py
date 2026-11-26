from flask import Flask, render_template, request
import os
import pandas as pd

app = Flask(__name__)

@app.route("/", methods=["GET", "POST"])
def home():

    colonne = []
    righe = []
    messaggio = ""

    if request.method == "POST":

        os.system("py pronostici_v3.py")

        try:

            df = pd.read_excel("Pronostici_V4.xlsx")

            colonne = list(df.columns)

            righe = df.fillna("").values.tolist()

            messaggio = f"✅ Pronostici caricati: {len(righe)}"

        except Exception as e:

            messaggio = f"Errore: {e}"

    return render_template(
        "index.html",
        colonne=colonne,
        righe=righe,
        messaggio=messaggio
    )

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000, debug=True)