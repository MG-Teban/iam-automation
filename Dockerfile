# ─── Imagen base ──────────────────────────────────────────────────────────────
FROM python:3.12-slim

# Metadatos
LABEL maintainer="IAM Automatizaciones"
LABEL description="Agente IAM para Azure AD + M365 — Onboarding/Offboarding"

# ─── Variables de entorno del contenedor ─────────────────────────────────────
ENV PYTHONDONTWRITEBYTECODE=1 \
    PYTHONUNBUFFERED=1 \
    APP_DIR=/app

# ─── Directorio de trabajo ────────────────────────────────────────────────────
WORKDIR ${APP_DIR}

# ─── Instalar dependencias del sistema ───────────────────────────────────────
RUN apt-get update && apt-get install -y --no-install-recommends \
    ca-certificates \
    && rm -rf /var/lib/apt/lists/*

# ─── Instalar dependencias Python ────────────────────────────────────────────
# Copiar solo requirements primero para aprovechar cache de Docker
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

# ─── Copiar código del proyecto ───────────────────────────────────────────────
COPY agentes/ ./agentes/
COPY tools/   ./tools/

# ─── Volumen para CSV y logs ──────────────────────────────────────────────────
# El usuario monta su carpeta de datos aquí
VOLUME ["/app/data"]

# ─── Punto de entrada ─────────────────────────────────────────────────────────
ENTRYPOINT ["python", "agentes/agente_azure_ad.py"]
CMD ["--help"]
