# Aquecimento: o menor backend possível. Rode com  python ola_flask.py  e abra os endereços abaixo.
from datetime import datetime

from flask import Flask

app = Flask(__name__)


@app.get("/")                                    # http://127.0.0.1:5000/
def inicio():
    return "Olá! O backend da Faísca está no ar."


@app.get("/api/hora")                            # http://127.0.0.1:5000/api/hora
def hora():
    return {"maquina": "TORNO-01", "agora": datetime.now().strftime("%H:%M:%S")}   # dicionário vira JSON


@app.get("/api/dobro/<int:numero>")              # http://127.0.0.1:5000/api/dobro/21
def dobro(numero):
    return {"numero": numero, "dobro": numero * 2}


if __name__ == "__main__":
    app.run(debug=True)                          # debug: recarrega sozinho quando você salva o arquivo
