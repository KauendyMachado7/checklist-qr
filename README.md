# Check-list digital com QR code → Excel automático

Formulário web para inspeção de plataformas elevatórias. O operador escaneia o **QR code colado na máquina**,
responde o check-list no celular e o registro é gravado em um banco **SQLite** e **preenchido automaticamente
na planilha Excel** (modelo próprio do projeto, gerado por código).

```
QR code na máquina ─► formulário mobile ─► API Flask ─► SQLite ─► openpyxl ─► planilha .xlsx
   (/f/<equipamento>)    (validação)        (valida)   (fonte da verdade)   (modelo preservado)
```

> Os dados do modelo (equipamentos, setores, códigos) são **fictícios**, e todos os nomes de operadores
> usados nas demonstrações também.

## Problema que resolve

O check-list em papel/Excel é preenchido à mão, perde-se, tem letra ilegível e não permite
enxergar não conformidades rapidamente. Aqui:

- o operador não precisa abrir Excel nem instalar app;
- cada máquina tem seu próprio QR (a máquina já vem selecionada no formulário);
- os dados são validados na entrada (horímetro coerente, item N exige observação, sem duplicar data + turno);
- a planilha continua sendo o documento oficial, gerada **a partir do banco**.

## Decisões de projeto

| Decisão | Motivo |
|---|---|
| Banco é a fonte da verdade; Excel é uma *visão* gerada | Evita corrupção por edição concorrente de `.xlsx` e permite regenerar qualquer mês |
| Catálogo de equipamentos lido **do próprio modelo** | Para cadastrar uma máquina, basta duplicar uma aba no Excel: formulário e QR code surgem sozinhos |
| Nº de itens variável por equipamento | Algumas máquinas têm 14 itens, outras 15; o servidor valida o tamanho exato |
| Modelo preservado (openpyxl) | Só a tabela de registros (linhas 10–24) é escrita; mesclagens, cores e formatação condicional permanecem |
| Limite de 15 linhas por aba/mês | É o tamanho do modelo; excedentes geram aviso e a planilha mostra os 15 mais recentes |
| Validação nos dois lados | O JavaScript melhora a experiência; o servidor é quem realmente protege |

## Segurança

Resumo (detalhes e limitações em [SECURITY.md](SECURITY.md)):

- **Download da planilha protegido por login** (HTTP Basic), com comparação em tempo constante e bloqueio após 10 erros por minuto. Sem `ADMIN_PASSWORD` definida, o download fica **desativado** (falha fechada).
- **Entrada validada no servidor**: tipos, tamanhos, faixas, número de itens exato, nomes só com letras, valores `NaN`/infinito recusados, corpo limitado a 64 KB.
- **Injeção de fórmula no Excel bloqueada**: o que o usuário digita é gravado sempre como texto, nunca como fórmula.
- **Caracteres de controle e invisíveis removidos** das observações (inclusive os que invertem o sentido do texto).
- **Duplicidade garantida pelo banco** (índice único), mesmo com envios simultâneos.
- **Consultas SQL parametrizadas**; o Jinja2 escapa todo texto exibido nas páginas.
- **Cabeçalhos de segurança**: CSP restritiva (sem script ou estilo embutido), `X-Frame-Options`, `nosniff`, `Referrer-Policy`, HSTS em HTTPS.
- **Limite de envios por IP** e exigência de `Content-Type: application/json` (barra formulários forjados por outros sites).
- **Servidor local por padrão** (`127.0.0.1`), modo debug desligado, Docker sem root, dependências fixadas.
- **CI**: testes, `bandit` (análise estática) e `pip-audit` (vulnerabilidades conhecidas) a cada push; Dependabot semanal.

## Sobre o modelo de check-list

O modelo é **criado por código** (`scripts/build_template.py`), com layout e itens escritos para este projeto:
documentação, estrutura e rodagem, sistemas hidráulico e elétrico, comandos de segurança, proteção contra queda
e ambiente de operação. Cada item recebe **C** (conforme), **NC** (não conforme) ou **NA** (não se aplica);
qualquer **NC** marca o equipamento como **BLOQUEADO** na planilha e exige observação.

Sobre as normas: a NR-35 exige inspeção de rotina antes de cada jornada para o equipamento de proteção contra
quedas, registro das inspeções e guarda da documentação por no mínimo cinco anos (itens 35.6.6 e 35.3.1);
a inspeção da própria plataforma segue o manual do fabricante. **Nenhuma NR define um formulário único**, então
este modelo é um ponto de partida e deve ser **validado pelo SESMT** de quem for usá-lo. Para trocar a lista de
itens, edite `scripts/build_template.py` e rode `py scripts/build_template.py`.

## Estrutura

```
app.py               rotas Flask, validação, segurança e exportação
catalog.py           lê equipamentos e itens do modelo Excel
layout.py            posições das células do modelo (compartilhadas por catalog, filler e gerador)
db.py                SQLite (schema, inserção, consultas)
excel_filler.py      preenche o modelo a partir dos registros
templates/ static/   formulário mobile (HTML, CSS, JS) e página de QR codes
scripts/seed_demo.py dados fictícios para demonstração
scripts/build_template.py   gera o modelo Excel do zero (py scripts/build_template.py)
tests/               testes automatizados (pytest)
data/checklist_template.xlsx   modelo gerado por scripts/build_template.py (dados fictícios)
```

## Como rodar

**Windows (cmd), na pasta do projeto:**

```
py -m pip install -r requirements.txt
py scripts/seed_demo.py
set ADMIN_PASSWORD=escolha-uma-senha-longa
py app.py
```

Abra `http://localhost:5000`. Para testar com o **celular na mesma rede Wi-Fi** (só em rede confiável):

```
set HOST=0.0.0.0
set BASE_URL=http://SEU-IP:5000
py app.py
```

**Mac e Linux:**

```
pip install -r requirements.txt
python scripts/seed_demo.py
ADMIN_PASSWORD=escolha-uma-senha-longa HOST=0.0.0.0 BASE_URL=http://SEU-IP:5000 python app.py
```

- `/` lista os equipamentos e seus QR codes (há botão de imprimir)
- `/f/<slug>` abre o formulário (ex.: `/f/plataforma-articulada`)
- `/export.xlsx?mes=2026-12` baixa a planilha do mês (pede usuário `admin` e a senha)

### Variáveis de ambiente

| Variável | Uso | Padrão |
|---|---|---|
| `ADMIN_PASSWORD` | Senha do download (mínimo 12 caracteres). Vazia = download desativado | vazia |
| `ADMIN_USER` | Usuário do download | `admin` |
| `BASE_URL` | URL pública codificada nos QR codes | endereço da requisição |
| `HOST` | Interface em que o servidor escuta | `127.0.0.1` |
| `PORT` | Porta | `5000` |
| `DB_PATH` / `OUTPUT_DIR` | Onde ficam o banco e as planilhas geradas | `data/` e `output/` |
| `TRUST_PROXY` | `1` apenas atrás de proxy confiável (Render, Nginx): usa o IP real do cliente e detecta HTTPS | `0` |
| `RATE_LIMIT_SUBMIT` / `RATE_LIMIT_AUTH` | Envios por minuto e senhas erradas por minuto, por IP | `30` / `10` |

Há um modelo em `.env.example`. Nunca publique o arquivo `.env`.

### Testes, análise de segurança e deploy

```bash
pip install -r requirements-dev.txt
pytest -q                           # testes
bandit -r . -x ./tests -ll          # análise estática
pip-audit -r requirements.txt       # vulnerabilidades conhecidas
docker build -t checklist-qr .
docker run -p 8000:8000 -v checklist-data:/data --env-file .env checklist-qr
```

Em produção use HTTPS (as plataformas de hospedagem fornecem), defina `TRUST_PROXY=1`, `BASE_URL` e
`ADMIN_PASSWORD`, e monte um volume em `/data` para o banco não se perder entre deploys.

## Uso no dia a dia e deploy

- **Windows, dois cliques:** `iniciar_checklist.bat` instala o que falta, pede a senha de exportação, descobre o IP e abre o servidor.
- **Servidor de verdade (QR code funcionando sempre):** veja `DEPLOY.md` (Render com `render.yaml`, ou Docker em servidor próprio).

## Próximos passos

- Foto da não conformidade, anexada ao registro
- Painel de conformidade por equipamento e período
- Aviso por e-mail/Teams quando um item for marcado como N
- Código de acesso por equipamento (impede envios por quem só tem o link)
