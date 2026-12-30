import sys
from http.server import BaseHTTPRequestHandler
from io import BytesIO
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from _conversor import generar, leer_kardex


class handler(BaseHTTPRequestHandler):
    def responder(self, estado, tipo, cuerpo):
        self.send_response(estado)
        self.send_header("Content-Type", tipo)
        self.send_header("Content-Length", str(len(cuerpo)))
        self.end_headers()
        self.wfile.write(cuerpo)

    def do_POST(self):
        try:
            largo = int(self.headers.get("Content-Length", 0))
            datos = leer_kardex(BytesIO(self.rfile.read(largo)))
            salida = BytesIO()
            generar(salida, *datos)
            self.responder(200, "application/vnd.ms-excel", salida.getvalue())
        except ValueError as error:
            self.responder(400, "text/plain; charset=utf-8", str(error).encode())
        except Exception as error:
            print(repr(error))
            self.responder(500, "text/plain; charset=utf-8",
                           "No se pudo convertir. Revisa que sea el reporte de kardex.".encode())
