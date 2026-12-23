"""Popula o banco com registros fictícios (para demo/prints do portfólio).

Uso:  python scripts/seed_demo.py
"""
import random
import sys
from datetime import date, timedelta
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import db  # noqa: E402
from app import create_app  # noqa: E402

OPERADORES = ["Carlos Silva", "Mariana Souza", "João Pereira", "Ana Lima", "Rafael Costa"]
FALHAS = {
    5: "Trinca pequena em solda do guarda-corpo, avisado manutenção",
    8: "Pneu traseiro com desgaste, avisado manutenção",
    9: "Vazamento leve em mangueira, avisado manutenção",
    12: "Alarme de descida sem som, solicitado reparo",
    14: "Luz de sinalização queimada, solicitada troca",
}


def main():
    app = create_app()
    from catalog import load_catalog
    catalog = load_catalog(app.config["TEMPLATE_PATH"])
    start = date.today().replace(day=1)
    for idx, eq in enumerate(catalog.values()):
        # random comum basta aqui: só gera dados fictícios de demonstração, nada de segurança
        rnd = random.Random(idx)  # nosec B311
        horim, day = rnd.randint(300, 900), start
        for _ in range(8 + idx):
            while day.weekday() >= 5:
                day += timedelta(days=1)
            if day > date.today():
                break
            resp, obs = ["C"] * eq.n_items, ""
            if rnd.random() < 0.28:
                item = rnd.choice([i for i in FALHAS if i <= eq.n_items])
                resp[item - 1], obs = "NC", f"Item {item}: {FALHAS[item]}"
            fim = horim + rnd.randint(2, 7)
            db.insert_submission(app.config["DB_PATH"], dict(
                equipamento=eq.slug, operador=rnd.choice(OPERADORES), turno=rnd.choice(["1º", "2º"]),
                data=day.isoformat(), horimetro_inicio=horim, horimetro_fim=fim,
                respostas=resp, observacao=obs))
            horim, day = fim, day + timedelta(days=1)
    print("Banco populado em", app.config["DB_PATH"])


if __name__ == "__main__":
    main()
