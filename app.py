"""Check-list digital com QR code: formulário web -> SQLite -> planilha Excel."""
import hmac
import io
import math
import os
import re
import tempfile
import threading
import time
import unicodedata
from collections import defaultdict, deque
from datetime import date, datetime
from pathlib import Path

import qrcode
from flask import (Flask, Response, abort, jsonify, render_template, request,
                   send_file, url_for)
from werkzeug.middleware.proxy_fix import ProxyFix

import db
from catalog import load_catalog
from excel_filler import build_workbook

BASE_DIR = Path(__file__).resolve().parent
VALID_ANSWERS = {"C", "NC", "NA"}
TURNOS = ["1º", "2º", "3º"]
# letras (com acento), espaço, ponto, apóstrofo e hífen; começa com letra; 3 a 80 caracteres
NAME_RE = re.compile(r"^[^\W\d_](?:[^\W\d_]|[ .'’\-]){2,79}$")
MAX_HORIMETRO = 999_999

# Política de segurança de conteúdo: só carrega script/estilo/imagem do próprio site.
CSP = ("default-src 'self'; script-src 'self'; style-src 'self'; img-src 'self' data:; "
       "connect-src 'self'; object-src 'none'; base-uri 'none'; form-action 'self'; "
       "frame-ancestors 'none'")


class RateLimiter:
    """Janela deslizante em memória (por processo). Suficiente para um app pequeno."""

    def __init__(self, limit, window=60):
        self.limit, self.window = limit, window
        self._hits = defaultdict(deque)
        self._lock = threading.Lock()

    def _trim(self, q, now):
        while q and now - q[0] > self.window:
            q.popleft()

    def blocked(self, key):
        with self._lock:
            now = time.monotonic()
            q = self._hits[key]
            self._trim(q, now)
            return len(q) >= self.limit

    def hit(self, key):
        with self._lock:
            now = time.monotonic()
            q = self._hits[key]
            self._trim(q, now)
            q.append(now)
            if len(self._hits) > 5000:  # evita crescer sem limite com muitos IPs
                for k in [k for k, v in self._hits.items() if not v or now - v[-1] > self.window]:
                    del self._hits[k]

    def allow(self, key):
        if self.blocked(key):
            return False
        self.hit(key)
        return True


def _number(value):
    """Converte para float finito entre 0 e MAX_HORIMETRO; None se inválido."""
    if isinstance(value, bool) or value is None:
        return None
    try:
        x = float(value)
    except (TypeError, ValueError):
        return None
    return x if math.isfinite(x) and 0 <= x <= MAX_HORIMETRO else None


def _clean_text(value, max_len):
    """Texto livre: junta espaços/quebras e remove caracteres de controle e de formatação invisíveis
    (inclusive os que invertem o sentido do texto e podem enganar quem lê)."""
    value = " ".join(str(value).split())
    value = "".join(ch for ch in value if unicodedata.category(ch)[0] != "C")
    return value[:max_len]


def create_app(config=None):
    app = Flask(__name__)
    app.config.update(
        DB_PATH=os.environ.get("DB_PATH", str(BASE_DIR / "data" / "checklist.db")),
        TEMPLATE_PATH=os.environ.get("TEMPLATE_PATH", str(BASE_DIR / "data" / "checklist_template.xlsx")),
        OUTPUT_DIR=os.environ.get("OUTPUT_DIR", str(BASE_DIR / "output")),
        BASE_URL=os.environ.get("BASE_URL", ""),              # ex.: https://meu-app.onrender.com
        ADMIN_USER=os.environ.get("ADMIN_USER", "admin"),
        ADMIN_PASSWORD=os.environ.get("ADMIN_PASSWORD", ""),  # vazio = download da planilha desativado
        TRUST_PROXY=os.environ.get("TRUST_PROXY", "") == "1",  # só atrás de proxy confiável (Render, Nginx...)
        RATE_LIMIT_SUBMIT=int(os.environ.get("RATE_LIMIT_SUBMIT", "30")),  # envios por minuto, por IP
        RATE_LIMIT_AUTH=int(os.environ.get("RATE_LIMIT_AUTH", "10")),      # senhas erradas por minuto, por IP
        MAX_CONTENT_LENGTH=64 * 1024,                          # nenhum envio legítimo passa de poucos KB
    )
    if config:
        app.config.update(config)

    pwd = app.config["ADMIN_PASSWORD"]
    if pwd and len(pwd) < 12:
        raise RuntimeError("ADMIN_PASSWORD precisa ter pelo menos 12 caracteres.")
    if app.config["TRUST_PROXY"]:
        app.wsgi_app = ProxyFix(app.wsgi_app, x_for=1, x_proto=1, x_host=1)

    Path(app.config["OUTPUT_DIR"]).mkdir(parents=True, exist_ok=True)
    db.init_db(app.config["DB_PATH"])
    catalog = load_catalog(app.config["TEMPLATE_PATH"])
    submit_limiter = RateLimiter(app.config["RATE_LIMIT_SUBMIT"])
    auth_limiter = RateLimiter(app.config["RATE_LIMIT_AUTH"])
    sheet_lock = threading.Lock()

    # ---------------------------------------------------------------- helpers
    def get_eq_or_404(slug):
        eq = catalog.get(slug)
        if not eq:
            abort(404)
        return eq

    def form_url(slug):
        base = app.config["BASE_URL"].rstrip("/") or request.host_url.rstrip("/")
        return f"{base}{url_for('form', slug=slug)}"

    def admin_enabled():
        return bool(app.config["ADMIN_PASSWORD"])

    def require_admin():
        """HTTP Basic com comparação em tempo constante e limite de tentativas. Sem senha = desativado."""
        if not admin_enabled():
            abort(Response("Download desativado: defina ADMIN_PASSWORD no servidor.", 503))
        ip = request.remote_addr or "?"
        if auth_limiter.blocked(ip):
            abort(Response("Muitas tentativas. Aguarde um minuto.", 429, {"Retry-After": "60"}))
        auth = request.authorization
        if auth and auth.type == "basic":
            ok_user = hmac.compare_digest((auth.username or "").encode(), app.config["ADMIN_USER"].encode())
            ok_pass = hmac.compare_digest((auth.password or "").encode(), app.config["ADMIN_PASSWORD"].encode())
            if ok_user & ok_pass:
                return
            auth_limiter.hit(ip)
        abort(Response("Autenticação necessária.", 401,
                       {"WWW-Authenticate": 'Basic realm="Check-list", charset="UTF-8"'}))

    def validate(eq, data):
        """Retorna (registro_limpo, erros). Nunca confia no formato do que chegou."""
        errors = {}
        raw_op = data.get("operador")
        operador = " ".join(raw_op.split()) if isinstance(raw_op, str) else ""
        if not NAME_RE.match(operador):
            errors["operador"] = "Informe o nome (3 a 80 letras; use só letras, espaço, ponto, hífen e apóstrofo)."
        turno = data.get("turno")
        if not isinstance(turno, str) or turno not in TURNOS:
            errors["turno"] = "Selecione o turno."
        data_iso = ""
        try:
            raw = data.get("data")
            if not isinstance(raw, str):
                raise ValueError
            d = date.fromisoformat(raw)
            data_iso = d.isoformat()  # normaliza (ex.: 20261209 -> 2026-12-09)
            if d > date.today():
                errors["data"] = "A data não pode ser futura."
        except ValueError:
            errors["data"] = "Data inválida."
        h_ini, h_fim = _number(data.get("horimetro_inicio")), _number(data.get("horimetro_fim"))
        if h_ini is None or h_fim is None:
            errors["horimetro_inicio"] = f"Informe os horímetros (números de 0 a {MAX_HORIMETRO})."
            h_ini = h_fim = 0
        elif h_fim < h_ini:
            errors["horimetro_fim"] = "O horímetro final não pode ser menor que o inicial."
        respostas = data.get("respostas")
        if (not isinstance(respostas, list) or len(respostas) != eq.n_items
                or any(not isinstance(a, str) or a not in VALID_ANSWERS for a in respostas)):
            errors["respostas"] = f"Responda os {eq.n_items} itens (C, NC ou NA)."
            respostas = []
        raw_obs = data.get("observacao")
        obs = _clean_text(raw_obs, 300) if isinstance(raw_obs, str) else ""
        if "NC" in respostas and not obs:
            errors["observacao"] = "Descreva a não conformidade na observação."
        clean = dict(equipamento=eq.slug, operador=operador, turno=turno, data=data_iso,
                     horimetro_inicio=h_ini, horimetro_fim=h_fim, respostas=respostas, observacao=obs)
        return clean, errors

    def sync_excel(month):
        """Regenera a planilha do mês a partir do banco (idempotente)."""
        rows = {s: db.list_submissions(app.config["DB_PATH"], s, month) for s in catalog}
        return build_workbook(app.config["TEMPLATE_PATH"], catalog, rows)

    def write_current_sheet(month):
        """Grava output/checklist_<mês>.xlsx de forma atômica (arquivo temporário + rename)."""
        wb, _ = sync_excel(month)
        out_dir = Path(app.config["OUTPUT_DIR"])
        with sheet_lock:
            fd, tmp = tempfile.mkstemp(dir=out_dir, suffix=".tmp")
            os.close(fd)
            try:
                wb.save(tmp)
                os.replace(tmp, out_dir / f"checklist_{month}.xlsx")
            finally:
                if os.path.exists(tmp):
                    os.remove(tmp)

    # --------------------------------------------------- cabeçalhos de segurança
    @app.after_request
    def security_headers(resp):
        h = resp.headers
        h["Content-Security-Policy"] = CSP
        h["X-Content-Type-Options"] = "nosniff"
        h["X-Frame-Options"] = "DENY"
        h["Referrer-Policy"] = "no-referrer"
        h["Permissions-Policy"] = "camera=(), microphone=(), geolocation=(), payment=()"
        h["Cross-Origin-Opener-Policy"] = "same-origin"
        if request.is_secure:
            h["Strict-Transport-Security"] = "max-age=31536000; includeSubDomains"
        if request.path.startswith(("/api/", "/export")):
            h["Cache-Control"] = "no-store"
        return resp

    @app.errorhandler(413)
    def too_large(_):
        return jsonify(ok=False, errors={"_": "Requisição grande demais."}), 413

    # ----------------------------------------------------------------- rotas
    @app.get("/")
    def index():
        return render_template("index.html", equipments=catalog.values(), admin_enabled=admin_enabled())

    @app.get("/f/<slug>")
    def form(slug):
        eq = get_eq_or_404(slug)
        return render_template(
            "form.html", eq=eq, hoje=date.today().isoformat(), turnos=TURNOS,
            ultimo_horimetro=db.last_horimetro(app.config["DB_PATH"], slug))

    @app.post("/api/submit/<slug>")
    def submit(slug):
        eq = get_eq_or_404(slug)
        if not submit_limiter.allow(request.remote_addr or "?"):
            resp = jsonify(ok=False, errors={"_": "Muitos envios. Aguarde um minuto."})
            resp.status_code = 429
            resp.headers["Retry-After"] = "60"
            return resp
        if not request.is_json:  # também barra formulários forjados por outros sites (CSRF)
            return jsonify(ok=False, errors={"_": "Envie JSON."}), 415
        data = request.get_json(silent=True)
        if not isinstance(data, dict):
            return jsonify(ok=False, errors={"_": "Corpo inválido."}), 400
        clean, errors = validate(eq, data)
        if errors:
            return jsonify(ok=False, errors=errors), 422
        try:
            sub_id = db.insert_submission(app.config["DB_PATH"], clean)
        except db.DuplicateError:
            return jsonify(ok=False, errors={"turno": "Já existe um check-list deste equipamento para esta data e turno."}), 422
        try:  # a planilha é uma visão: falha aqui não perde o registro
            write_current_sheet(clean["data"][:7])
        except Exception:  # noqa: BLE001
            app.logger.exception("Falha ao sincronizar a planilha")
        return jsonify(ok=True, id=sub_id, nao_conformidades=clean["respostas"].count("NC")), 201

    @app.get("/qr/<slug>.png")
    def qr(slug):
        get_eq_or_404(slug)
        img = qrcode.make(form_url(slug), box_size=10, border=2)
        buf = io.BytesIO()
        img.save(buf, format="PNG")
        buf.seek(0)
        return send_file(buf, mimetype="image/png")

    @app.get("/export.xlsx")
    def export():
        require_admin()
        try:
            month = datetime.strptime(request.args.get("mes") or date.today().strftime("%Y-%m"),
                                      "%Y-%m").strftime("%Y-%m")
        except ValueError:
            abort(400)
        wb, _ = sync_excel(month)
        buf = io.BytesIO()
        wb.save(buf)
        buf.seek(0)
        return send_file(buf, as_attachment=True,
                         download_name=f"Checklist Plataformas Elevatorias {month}.xlsx",
                         mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

    return app


if __name__ == "__main__":
    # Por padrão só este computador acessa (127.0.0.1). Para testar com o celular na mesma rede,
    # defina HOST=0.0.0.0, e faça isso apenas em uma rede confiável (o servidor do Flask é de desenvolvimento).
    # debug só com FLASK_DEBUG=1: o depurador exposto na rede permite executar código remoto.
    create_app().run(debug=os.environ.get("FLASK_DEBUG") == "1",
                     host=os.environ.get("HOST", "127.0.0.1"),
                     port=int(os.environ.get("PORT", 5000)))
