from flask import Flask
import socket
from datetime import datetime

app = Flask(__name__)
app.json.sort_keys = False

@app.get("/")
def inicio():
    return "Ola, o Backend da Faisca esta no ar!"


@app.get("/api/hora")
def hora():
    return {
        "Nome": socket.gethostname(),
        "Hora atual": datetime.now().strftime("%H:%M:%S")
        }

#Crie uma rota para receber um parametro do tipo numerico
#depois, mostr eo dobro do numero

@app.get("/api/dobro/<float:numero>")
def dobro(numero):
    resultado = numero * 2
    return {
        "Numero": numero,
        "Dobro": resultado
    }


if __name__ == "__main__":
    app.run(debug=True, port=3500)
        