FROM python:3.13-slim

ENV PYTHONUNBUFFERED=1 \
    PYTHONDONTWRITEBYTECODE=1 \
    DDMRP_HOST=0.0.0.0 \
    DDMRP_PORT=9003 \
    DDMRP_NO_BROWSER=1

# Versión que muestra /api/version (el pipeline las pasa con --build-arg)
ARG GIT_SHA=desconocido
ARG BUILD_DATE=desconocido
ENV DDMRP_COMMIT=$GIT_SHA \
    DDMRP_BUILD_DATE=$BUILD_DATE

WORKDIR /app

COPY requirements-web.txt .
RUN pip install --no-cache-dir -r requirements-web.txt

COPY consolidado_v1/ ./consolidado_v1/
# Conexiones por variables de entorno (el config.py real nunca entra a la imagen: ver .dockerignore)
COPY docker/config_entorno.py ./consolidado_v1/conection/config.py

RUN useradd --create-home --uid 10001 ddmrp
USER ddmrp

EXPOSE 9003
HEALTHCHECK --interval=30s --timeout=5s --start-period=20s \
  CMD python -c "import urllib.request; urllib.request.urlopen('http://127.0.0.1:9003/', timeout=4)"

CMD ["python", "consolidado_v1/ddmrp_v1_web.py"]
