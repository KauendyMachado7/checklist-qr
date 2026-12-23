# Colocando no ar (deploy)

Rodar com `py app.py` serve só para testar no seu computador. Para o operador
usar pelo celular (QR code) e o técnico baixar a planilha, o programa precisa
rodar num **servidor ligado 24 h**. Há três caminhos.

| Caminho | Custo | Dados persistem? | Indicado para |
|---|---|---|---|
| A. Render, plano pago + disco | pago (mensal) | sim | uso real simples |
| B. Render, plano gratuito | grátis | **não** | só demonstração |
| C. Servidor/PC da empresa (rede interna) | zero | sim | uso real, só na rede da empresa |

## O que a documentação do Render diz (consultada em dezembro/2026)

- Serviço gratuito "dorme" após **15 min sem acesso**; o próximo acesso leva cerca de **1 minuto** para acordar.
- O disco do serviço gratuito é **efêmero**: um banco SQLite local é **apagado** a cada deploy, reinício ou suspensão.
- **Disco persistente só existe em serviço pago.** Só o que for gravado dentro do ponto de montagem (`/data`) é preservado.
- Serviço com disco não faz deploy sem interrupção (fica fora do ar alguns segundos a cada deploy).
- Fontes: <https://render.com/docs/free>, <https://render.com/docs/disks>, <https://render.com/docs/blueprint-spec>.

Planos e preços mudam; confira em <https://render.com/pricing> antes de assinar.

## Caminho A/B: Render

1. **Suba o projeto para um repositório privado no GitHub** (veja o README: nunca envie `.env`, bancos e `output/`).
2. Crie conta em <https://render.com> e escolha **New → Blueprint**; conecte o repositório. O Render lê o `render.yaml`.
3. Quando perguntar, informe:
   - `ADMIN_PASSWORD`: senha do técnico, **12 caracteres ou mais**. Guarde num gerenciador de senhas.
   - `BASE_URL`: ainda não sabe? Coloque qualquer valor e corrija no passo 5.
4. Aguarde o build. O endereço será algo como `https://checklist-qr.onrender.com`.
5. Em **Environment**, ajuste `BASE_URL` para esse endereço e salve. **Reimprima os QR codes**, pois eles carregam esse endereço.
6. Teste: abra `/` no celular, envie um check-list; depois abra `/export.xlsx` e entre com usuário `admin` e a senha.

Para o **plano gratuito (demonstração)**: edite o `render.yaml`, troque `plan` por `free` e apague o bloco `disk:`. Os dados somem a cada reinício, então use só para mostrar no portfólio (rode `scripts/seed_demo.py` para ter dados de exemplo).

## Caminho C: servidor da empresa (Docker)

```bash
docker build -t checklist-qr .
docker run -d --name checklist-qr --restart unless-stopped \
  -p 8000:8000 -v checklist-dados:/data \
  -e ADMIN_PASSWORD='uma-senha-com-12-ou-mais' \
  -e BASE_URL='http://IP-DO-SERVIDOR:8000' \
  checklist-qr
```

O volume `checklist-dados` guarda banco e planilhas. Sem Docker, no Windows, use o `iniciar_checklist.bat` (só enquanto o PC estiver ligado).

## Depois de publicar

- Faça **backup** do arquivo `/data/checklist.db` (é onde estão os registros).
- Usar HTTPS (o Render já entrega) mantém a senha de exportação protegida em trânsito. Em rede interna sem HTTPS, evite acessar `/export.xlsx` por Wi-Fi público.
- O limitador de tentativas é por processo; para uso intenso, mantenha uma única instância.
- Dados pessoais (nome do operador): veja `SECURITY.md` (LGPD).

> Não testei o build do Docker nem o deploy no Render aqui; siga os passos e, se algo falhar, os logs do Render dizem o motivo.
