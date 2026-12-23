# Segurança

Este é um projeto de demonstração, mas foi construído com as mesmas preocupações de um sistema real.
Esta página diz o que está protegido, o que **não** está e o que fazer antes de usar de verdade.

## Modelo de ameaças

O formulário é aberto por QR code, então **qualquer pessoa que tenha o link consegue enviar um check-list**.
Isso é inerente a esse tipo de sistema. As defesas, portanto, estão em limitar o estrago e proteger o que é sensível:
os registros e a planilha.

| Ameaça | Defesa |
|---|---|
| Alguém baixa a planilha (contém nomes de operadores) | Login HTTP Basic, senha mínima de 12 caracteres, comparação em tempo constante, bloqueio após 10 erros por minuto. Sem senha configurada, o download fica desativado |
| Enchimento de dados falsos ou abuso | Limite de envios por minuto por IP; validação estrita; um check-list por equipamento, data e turno (garantido por índice único no banco) |
| Entrada malformada derrubando o servidor | Tipos e tamanhos conferidos antes de usar; corpo limitado a 64 KB; JSON que não é objeto, listas dentro de listas, `NaN` e infinitos são recusados com erro 4xx |
| Injeção de fórmula no Excel (`=HYPERLINK(...)`) | Todo texto do usuário é gravado como texto, nunca como fórmula |
| Caracteres invisíveis ou de controle | Removidos das observações (também evitam que a exportação do mês quebre) |
| Injeção de SQL | Todas as consultas são parametrizadas |
| XSS (script injetado em uma página) | Jinja2 escapa tudo; CSP sem `unsafe-inline`; nenhum script, estilo ou `onclick` embutido (há teste automático para isso) |
| Clickjacking | `X-Frame-Options: DENY` e `frame-ancestors 'none'` |
| Formulário forjado em outro site (CSRF) | A API exige `Content-Type: application/json`, que sites externos não conseguem enviar sem autorização do navegador; não há cookies de sessão |
| Execução remota pelo depurador do Flask | Debug desligado por padrão; só liga com `FLASK_DEBUG=1` |
| Servidor de desenvolvimento exposto na rede | Escuta só em `127.0.0.1` por padrão; abrir para a rede exige `HOST=0.0.0.0` de propósito |
| Contêiner comprometido | Roda como usuário sem privilégios; só `/data` é gravável |
| Dependência vulnerável | Versões fixadas, `pip-audit` e Dependabot |

## O que **não** está coberto (e o que fazer)

- **Quem tem o link pode enviar dados.** Para uso real, o próximo passo é um código de acesso por equipamento
  (impresso junto ao QR) ou login dos operadores.
- **Limite de envios é por processo.** Com vários processos (como no `gunicorn -w 2`), o limite efetivo é maior.
  Para um limite exato, use Redis ou o limitador do proxy/CDN.
- **Sem HTTPS próprio.** O app não termina TLS. Use a hospedagem (que fornece HTTPS) ou um proxy reverso;
  em rede local sem HTTPS, o tráfego, incluindo a senha do download, pode ser lido por quem está na mesma rede.
- **Banco sem criptografia em repouso e sem backup automático.** Faça backup do volume `/data`.
- **Auditoria.** Não há registro de quem baixou a planilha.

## Dados pessoais

O sistema guarda o **nome do operador**, que é dado pessoal (LGPD). Antes de usar de verdade: defina a finalidade
e por quanto tempo os registros serão mantidos, limite quem pode baixar a planilha e apague o que não for mais necessário.

## Boas práticas ao publicar o repositório

- Nunca faça commit de `.env`, de bancos (`*.db`) ou das planilhas geradas (`output/`). O `.gitignore` já os ignora.
- O modelo `data/checklist_template.xlsx` é gerado por `scripts/build_template.py` e contém apenas dados fictícios e metadados limpos. Se você trocar por um
  modelo seu, remova logos, códigos internos e as propriedades do arquivo (autor, empresa) **antes do primeiro commit**,
  porque o Git guarda todo o histórico.
- Ative o *secret scanning* e o *Dependabot alerts* nas configurações do repositório no GitHub.

## Reportar um problema

Use o recurso "Report a vulnerability" (Security advisories) do repositório no GitHub, descrevendo o problema e como reproduzi-lo.
