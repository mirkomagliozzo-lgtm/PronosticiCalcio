# pulisci_script.py

file_input = "pronostici_v3.py"

with open(file_input, "r", encoding="utf-8") as f:
    contenuto = f.read()

contenuto = contenuto.replace("&gt;", ">")
contenuto = contenuto.replace("&lt;", "<")

contenuto = contenuto.replace("<br>", "")
contenuto = contenuto.replace("<br/>", "")
contenuto = contenuto.replace("<br />", "")

with open(file_input, "w", encoding="utf-8") as f:
    f.write(contenuto)

print("Pulizia completata!")