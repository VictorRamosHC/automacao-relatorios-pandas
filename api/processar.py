"""Vercel Serverless Function para processar CSV e retornar relatório Excel."""

import base64
import io
import json
import sys
from http.server import BaseHTTPRequestHandler
from pathlib import Path

import pandas as pd

# Garante que a raiz do projeto esteja no sys.path
ROOT_DIR = Path(__file__).resolve().parent.parent
if str(ROOT_DIR) not in sys.path:
    sys.path.insert(0, str(ROOT_DIR))

from gerar_relatorio import processar_dataframe_para_excel


class handler(BaseHTTPRequestHandler):
    def _send_cors_headers(self) -> None:
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Access-Control-Allow-Methods", "POST, OPTIONS")
        self.send_header("Access-Control-Allow-Headers", "Content-Type")

    def _send_json(self, status: int, payload: dict) -> None:
        body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self._send_cors_headers()
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def do_OPTIONS(self) -> None:
        self.send_response(204)
        self._send_cors_headers()
        self.end_headers()

    def do_GET(self) -> None:
        index_path = ROOT_DIR / "index.html"
        if not index_path.exists():
            self._send_json(404, {"erro": "index.html não encontrado."})
            return
        body = index_path.read_bytes()
        self.send_response(200)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def do_POST(self) -> None:
        try:
            content_length = int(self.headers.get("Content-Length", 0))
            if content_length <= 0:
                self._send_json(400, {"error": "Corpo da requisição vazio."})
                return

            raw_body = self.rfile.read(content_length)
            data = json.loads(raw_body.decode("utf-8"))
            csv_text = data.get("csv", "")
            if not csv_text or not csv_text.strip():
                self._send_json(400, {"error": "Conteúdo CSV não enviado."})
                return

            df_bruto = pd.read_csv(io.StringIO(csv_text))
            excel_bytes, resumo = processar_dataframe_para_excel(df_bruto)
            xlsx_b64 = base64.b64encode(excel_bytes).decode("ascii")

            self._send_json(
                200,
                {
                    "resumo": resumo,
                    "xlsx_base64": xlsx_b64,
                },
            )
        except ValueError as exc:
            self._send_json(400, {"error": str(exc)})
        except Exception as exc:
            self._send_json(500, {"error": f"Erro ao processar arquivo: {exc}"})
