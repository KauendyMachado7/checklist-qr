import base64
import io
import re
import zipfile
from datetime import date

import openpyxl
import pytest

from app import create_app

TEMPLATE = "data/checklist_template.xlsx"
SLUG = "plataforma-articulada"       # 19 itens
SLUG_14 = "plataforma-tesoura-4"     # 16 itens (aba com menos itens)
SHEET, SHEET_14 = "Plataforma Articulada", "Plataforma Tesoura (4)"
ADMIN_PWD = "senha-de-teste-123"
AUTH = {"Authorization": "Basic " + base64.b64encode(f"admin:{ADMIN_PWD}".encode()).decode()}


def make_app(tmp_path, **over):
    cfg = {"DB_PATH": str(tmp_path / "t.db"), "OUTPUT_DIR": str(tmp_path / "out"),
           "TEMPLATE_PATH": TEMPLATE, "TESTING": True, "ADMIN_PASSWORD": ADMIN_PWD,
           "RATE_LIMIT_SUBMIT": 1000}
    cfg.update(over)
    return create_app(cfg)


@pytest.fixture()
def client(tmp_path):
    return make_app(tmp_path).test_client()


def payload(n=19, **over):
    p = dict(operador="Ana Lima", turno="1º", data=date.today().isoformat(),
             horimetro_inicio=100, horimetro_fim=105, respostas=["C"] * n, observacao="")
    p.update(over)
    return p


def sheet(client, title, month=None):
    month = month or date.today().strftime("%Y-%m")
    r = client.get(f"/export.xlsx?mes={month}", headers=AUTH)
    assert r.status_code == 200
    return openpyxl.load_workbook(io.BytesIO(r.data))[title]


# ------------------------------------------------------------ funcionamento
def test_pages_render(client):
    assert client.get("/").status_code == 200
    assert client.get(f"/f/{SLUG}").status_code == 200
    assert client.get("/f/nao-existe").status_code == 404
    assert client.get(f"/qr/{SLUG}.png").mimetype == "image/png"


def test_submit_fills_excel_row(client):
    r = client.post(f"/api/submit/{SLUG}", json=payload(respostas=["C"] * 4 + ["NC"] + ["C"] * 14,
                                                        observacao="Cabo danificado"))
    assert r.status_code == 201 and r.json["nao_conformidades"] == 1
    ws = sheet(client, SHEET)
    assert ws["C10"].value == "Ana Lima" and ws["B10"].value == "1º"
    assert ws["D10"].value == 100 and ws["E10"].value == 105
    assert [ws.cell(10, 6 + i).value for i in range(6)] == ["C", "C", "C", "C", "NC", "C"]
    assert ws["AA10"].value == "BLOQUEADO"          # um item NC bloqueia o equipamento
    assert ws["AB10"].value == "Cabo danificado"
    assert ws["C11"].value is None  # próxima linha continua livre


def test_all_conforming_is_released(client):
    assert client.post(f"/api/submit/{SLUG}", json=payload()).status_code == 201
    assert sheet(client, SHEET)["AA10"].value == "LIBERADO"


def test_item_count_per_equipment(client):
    assert client.post(f"/api/submit/{SLUG_14}", json=payload(n=16)).status_code == 201
    ws = sheet(client, SHEET_14)
    assert ws.cell(10, 6 + 15).value == "C"       # item 16
    assert ws.cell(10, 6 + 16).value == "–"       # item 17 não existe nesta máquina
    assert client.post(f"/api/submit/{SLUG_14}", json=payload(n=19, turno="2º")).status_code == 422


@pytest.mark.parametrize("over,field", [
    ({"operador": " "}, "operador"),
    ({"operador": "=cmd|' /C calc'!A0"}, "operador"),
    ({"operador": "Ana 123"}, "operador"),
    ({"operador": "A" * 81}, "operador"),
    ({"operador": ["Ana", "Lima"]}, "operador"),
    ({"turno": "9º"}, "turno"),
    ({"turno": ["1º"]}, "turno"),
    ({"data": "2999-01-01"}, "data"),
    ({"data": "ontem"}, "data"),
    ({"data": 20261209}, "data"),
    ({"horimetro_inicio": 10, "horimetro_fim": 5}, "horimetro_fim"),
    ({"horimetro_inicio": "abc"}, "horimetro_inicio"),
    ({"horimetro_inicio": float("nan")}, "horimetro_inicio"),
    ({"horimetro_fim": float("inf")}, "horimetro_inicio"),
    ({"horimetro_fim": 10_000_000}, "horimetro_inicio"),
    ({"horimetro_inicio": True}, "horimetro_inicio"),
    ({"respostas": ["C"] * 18}, "respostas"),
    ({"respostas": ["X"] * 19}, "respostas"),
    ({"respostas": [["C"]] + ["C"] * 18}, "respostas"),   # elemento não-texto (antes causava erro 500)
    ({"respostas": "C" * 19}, "respostas"),
    ({"respostas": ["NC"] + ["C"] * 18}, "observacao"),
])
def test_validation_errors(client, over, field):
    r = client.post(f"/api/submit/{SLUG}", json=payload(**over))
    assert r.status_code == 422 and field in r.json["errors"]


def test_name_with_accents_and_apostrophe_is_accepted(client):
    for i, nome in enumerate(["José D'Ávila-Souza", "Mª João", "Åsa Öberg"], start=1):
        ok = client.post(f"/api/submit/{SLUG}", json=payload(operador=nome, turno=["1º", "2º", "3º"][i - 1]))
        assert ok.status_code == 201, (nome, ok.json)


def test_duplicate_same_day_and_shift_is_rejected(client):
    assert client.post(f"/api/submit/{SLUG}", json=payload()).status_code == 201
    r = client.post(f"/api/submit/{SLUG}", json=payload())
    assert r.status_code == 422 and "turno" in r.json["errors"]
    assert client.post(f"/api/submit/{SLUG}", json=payload(turno="2º")).status_code == 201


def test_form_prefills_last_horimeter(client):
    client.post(f"/api/submit/{SLUG}", json=payload(horimetro_fim=250.0))
    assert b'value="250"' in client.get(f"/f/{SLUG}").data


def test_export_is_idempotent_and_limits_to_15_rows(client):
    for d in range(1, 18):
        client.post(f"/api/submit/{SLUG}", json=payload(data=f"2026-01-{d:02d}"))
    ws = sheet(client, SHEET, "2026-01")
    assert ws["C24"].value == "Ana Lima"
    assert ws["A10"].value.day == 3  # exibe os 15 mais recentes (dias 3..17)
    assert sheet(client, SHEET, "2026-02")["C10"].value is None


def test_date_is_normalized_before_saving(client):
    compact = date.today().strftime("%Y%m%d")
    assert client.post(f"/api/submit/{SLUG}", json=payload(data=compact)).status_code == 201
    assert sheet(client, SHEET)["C10"].value == "Ana Lima"


# ------------------------------------------------------- download da planilha
def test_export_disabled_without_password(tmp_path):
    c = make_app(tmp_path, ADMIN_PASSWORD="").test_client()
    assert c.get("/export.xlsx").status_code == 503
    assert b"ADMIN_PASSWORD" in c.get("/").data          # a página explica como habilitar
    assert b"Baixar planilha" not in c.get("/").data


def test_export_requires_credentials(client):
    r = client.get("/export.xlsx")
    assert r.status_code == 401 and "Basic" in r.headers["WWW-Authenticate"]
    wrong = {"Authorization": "Basic " + base64.b64encode(b"admin:errada").decode()}
    assert client.get("/export.xlsx", headers=wrong).status_code == 401
    assert client.get("/export.xlsx?token=" + ADMIN_PWD).status_code == 401   # senha na URL não vale
    ok = client.get("/export.xlsx", headers=AUTH)
    assert ok.status_code == 200 and ok.headers["Cache-Control"] == "no-store"


def test_export_locks_out_after_repeated_failures(client):
    wrong = {"Authorization": "Basic " + base64.b64encode(b"admin:errada").decode()}
    for _ in range(10):
        assert client.get("/export.xlsx", headers=wrong).status_code == 401
    assert client.get("/export.xlsx", headers=wrong).status_code == 429
    assert client.get("/export.xlsx", headers=AUTH).status_code == 429   # bloqueado mesmo com a senha certa


def test_export_rejects_bad_month(client):
    assert client.get("/export.xlsx?mes=abc", headers=AUTH).status_code == 400


def test_short_admin_password_is_refused_at_startup(tmp_path):
    with pytest.raises(RuntimeError):
        make_app(tmp_path, ADMIN_PASSWORD="curta")


# ------------------------------------------------------------- entradas hostis
def test_formula_in_observation_is_stored_as_text(client):
    evil = '=HYPERLINK("http://exemplo.invalido","clique")'
    assert client.post(f"/api/submit/{SLUG}", json=payload(observacao=evil)).status_code == 201
    r = client.get("/export.xlsx", headers=AUTH)
    ws = openpyxl.load_workbook(io.BytesIO(r.data))[SHEET]
    assert ws["AB10"].value == evil and ws["AB10"].data_type == "s"   # texto, nunca fórmula
    xml = zipfile.ZipFile(io.BytesIO(r.data)).read("xl/worksheets/sheet1.xml").decode()
    assert "<f>" not in xml


def test_control_and_invisible_characters_are_stripped(client):
    r = client.post(f"/api/submit/{SLUG}", json=payload(observacao="ok\x01\x07 texto‮\n\tfim"))
    assert r.status_code == 201
    assert sheet(client, SHEET)["AB10"].value == "ok texto fim"   # e a exportação continua funcionando


def test_observation_is_truncated(client):
    client.post(f"/api/submit/{SLUG}", json=payload(observacao="x" * 1000))
    assert len(sheet(client, SHEET)["AB10"].value) == 300


@pytest.mark.parametrize("body", ["[1,2,3]", '"texto"', "null", "123"])
def test_non_object_json_is_a_400_not_a_500(client, body):
    r = client.post(f"/api/submit/{SLUG}", data=body, content_type="application/json")
    assert r.status_code == 400


def test_malformed_json_is_a_400(client):
    r = client.post(f"/api/submit/{SLUG}", data="{quebrado", content_type="application/json")
    assert r.status_code == 400


def test_non_json_content_type_is_rejected(client):
    r = client.post(f"/api/submit/{SLUG}", data={"operador": "Ana"})   # como um <form> de outro site
    assert r.status_code == 415


def test_oversized_body_is_rejected(client):
    r = client.post(f"/api/submit/{SLUG}", json=payload(observacao="x" * 70_000))
    assert r.status_code == 413


def test_submit_rate_limit(tmp_path):
    c = make_app(tmp_path, RATE_LIMIT_SUBMIT=3).test_client()
    codes = [c.post(f"/api/submit/{SLUG}", json=payload(operador="")).status_code for _ in range(4)]
    assert codes == [422, 422, 422, 429]


def test_unique_index_blocks_duplicates_even_without_the_pre_check(tmp_path):
    import db
    app = make_app(tmp_path)
    rec = dict(equipamento=SLUG, operador="Ana Lima", turno="1º", data="2026-12-01",
               horimetro_inicio=1, horimetro_fim=2, respostas=["C"] * 19, observacao="")
    db.insert_submission(app.config["DB_PATH"], rec)
    with pytest.raises(db.DuplicateError):
        db.insert_submission(app.config["DB_PATH"], rec)


# -------------------------------------------------- cabeçalhos e páginas seguras
def test_security_headers(client):
    h = client.get("/").headers
    assert "script-src 'self'" in h["Content-Security-Policy"]
    assert "frame-ancestors 'none'" in h["Content-Security-Policy"]
    assert h["X-Content-Type-Options"] == "nosniff"
    assert h["X-Frame-Options"] == "DENY"
    assert h["Referrer-Policy"] == "no-referrer"
    assert "Strict-Transport-Security" not in h                     # só faz sentido em HTTPS
    assert "Strict-Transport-Security" in client.get("/", base_url="https://localhost").headers


@pytest.mark.parametrize("url", ["/", f"/f/{SLUG}"])
def test_pages_have_no_inline_script_or_style(client, url):
    html = client.get(url).data.decode()
    assert not re.search(r"<script(?![^>]*\bsrc=)", html)          # todo <script> carrega arquivo próprio
    assert not re.search(r"\sstyle=", html)
    assert not re.search(r"\son[a-z]+=", html)                     # sem onclick etc.


def test_user_text_cannot_inject_html_into_pages(client):
    client.post(f"/api/submit/{SLUG}", json=payload(observacao="<script>alert(1)</script>"))
    assert b"<script>alert(1)</script>" not in client.get(f"/f/{SLUG}").data
