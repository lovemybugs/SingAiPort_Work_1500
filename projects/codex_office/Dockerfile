ARG NODE_IMAGE=node:24.21.0-bookworm-slim
FROM ${NODE_IMAGE}

USER root
ENV HOME=/root \
    CODEX_HOME=/root/.codex \
    VIRTUAL_ENV=/opt/venv \
    PATH=/opt/venv/bin:$PATH \
    LANG=C.UTF-8 \
    LC_ALL=C.UTF-8 \
    PYTHONUNBUFFERED=1 \
    PIP_DISABLE_PIP_VERSION_CHECK=1 \
    PIP_NO_CACHE_DIR=1 \
    MPLBACKEND=Agg \
    SAL_USE_VCLPLUGIN=svp

RUN apt-get update \
    && DEBIAN_FRONTEND=noninteractive apt-get install -y --no-install-recommends \
        ca-certificates curl git openssh-client \
        iproute2 iputils-ping dnsutils netcat-openbsd procps ripgrep \
        python3 python3-pip python3-venv \
        libreoffice-writer libreoffice-calc libreoffice-impress \
        pandoc poppler-utils fontconfig \
        fonts-noto-cjk fonts-dejavu-core fonts-liberation \
    && fc-cache -f \
    && apt-get clean \
    && rm -rf /var/lib/apt/lists/*

ARG CODEX_VERSION=0.163.0
RUN npm install --global --include=optional --no-audit --no-fund "@openai/codex@${CODEX_VERSION}" \
    && npm cache clean --force \
    && codex --version

COPY requirements.txt /opt/codex-office/requirements.txt
RUN python3 -m venv /opt/venv \
    && python -m pip install --only-binary=:all: -r /opt/codex-office/requirements.txt \
    && python -m pip check \
    && python -m pip freeze > /opt/codex-office/requirements.resolved.txt

COPY scripts/smoke-test.sh /usr/local/bin/codex-office-smoke-test
RUN chmod 755 /usr/local/bin/codex-office-smoke-test \
    && mkdir -p /workspace /root/.codex \
    && chmod 700 /root/.codex

WORKDIR /workspace
CMD ["sleep", "infinity"]
