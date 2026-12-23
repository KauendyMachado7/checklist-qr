FROM python:3.12-slim
ENV HOME=/tmp

ENV PYTHONDONTWRITEBYTECODE=1 \
    PYTHONUNBUFFERED=1 \
    PORT=8000 \
    DB_PATH=/data/checklist.db \
    OUTPUT_DIR=/data/output

WORKDIR /app
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt \
 && useradd --system --no-create-home --uid 10001 app \
 && mkdir -p /data && chown app:app /data

# o código fica somente leitura para o usuário da aplicação; só /data é gravável.
# O entrypoint corrige a permissão de /data e troca para o usuário 'app' (sem root).
COPY . .
RUN chmod 755 docker-entrypoint.sh
VOLUME /data
EXPOSE 8000

HEALTHCHECK --interval=30s --timeout=3s --retries=3 \
  CMD python -c "import os,urllib.request; urllib.request.urlopen('http://127.0.0.1:%s/' % os.environ['PORT'], timeout=2)"

# "app:create_app()" = usa a função fábrica; exec faz o gunicorn receber os sinais de parada
ENTRYPOINT ["/app/docker-entrypoint.sh"]
CMD ["sh", "-c", "exec gunicorn -b 0.0.0.0:${PORT} -w 2 --access-logfile - 'app:create_app()'"]
