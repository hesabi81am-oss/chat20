# BARSAN R24 production image for Railway
#
# The BARSAN_R24_QUALITY_GATE is intentionally not executed during a Railway
# production build. Run these checks in CI or locally instead:
#   pytest -q
#   ruff check main.py ui_templates.py barsan_core_flat.py barsan_location.py barsan_math_templates.py test_release.py validate_frontend.py
#   bandit -lll -r main.py ui_templates.py barsan_core_flat.py barsan_location.py barsan_math_templates.py
# Keeping development-only Node/Ruff/Bandit/Pytest out of this image prevents a
# tooling failure from being reported as a main.py production build failure.

FROM python:3.12-slim-bookworm AS runtime

LABEL org.opencontainers.image.title="Barsan AI Chatbot"
LABEL org.opencontainers.image.version="24.0.1"
LABEL barsan.build.marker="BARSAN_R24_RAILWAY_SAFE_BUILD"

ENV PYTHONDONTWRITEBYTECODE=1 \
    PYTHONUNBUFFERED=1 \
    PYTHONFAULTHANDLER=1 \
    PIP_DISABLE_PIP_VERSION_CHECK=1 \
    PIP_NO_CACHE_DIR=1 \
    PORT=8080 \
    DATABASE_URL=sqlite:////data/barsan.db \
    UPLOAD_DIR=/data/uploads \
    UPLOAD_SESSION_DIR=/data/upload-sessions \
    BACKUP_DIR=/data/backups

WORKDIR /app

RUN apt-get update \
    && apt-get install -y --no-install-recommends ca-certificates gosu \
    && rm -rf /var/lib/apt/lists/*

COPY requirements.lock.txt /app/requirements.lock.txt
RUN python -m pip install --upgrade --no-cache-dir pip setuptools wheel \
    && python -m pip install --no-cache-dir --prefer-binary \
       --timeout 120 --retries 10 -r /app/requirements.lock.txt

COPY main.py ui_templates.py barsan_core_flat.py barsan_location.py barsan_math_templates.py /app/
COPY entrypoint.sh /usr/local/bin/barsan-entrypoint

RUN chmod 0755 /usr/local/bin/barsan-entrypoint \
    && python -Werror -m py_compile /app/main.py /app/ui_templates.py /app/barsan_core_flat.py /app/barsan_location.py /app/barsan_math_templates.py \
    && addgroup --system --gid 10001 barsan \
    && adduser --system --uid 10001 --ingroup barsan --home /home/barsan barsan \
    && mkdir -p /data/uploads /data/upload-sessions /data/backups \
    && chown -R barsan:barsan /app /data /home/barsan

EXPOSE 8080
STOPSIGNAL SIGTERM
ENTRYPOINT ["/usr/local/bin/barsan-entrypoint"]
CMD ["serve"]
