# ---------------------------------------------------------------------
# GLPI Agent para Linux (versao container)
# Instala o pacote .deb oficial publicado pelo projeto GLPI.
# ---------------------------------------------------------------------
FROM debian:12-slim

ARG GLPI_AGENT_VERSION=1.19
ARG GLPI_AGENT_RELEASE=1
ENV DEBIAN_FRONTEND=noninteractive

# Pacotes auxiliares que o agente usa para coletar hardware
RUN apt-get update \
 && apt-get install -y --no-install-recommends \
      ca-certificates curl \
      dmidecode pciutils usbutils hdparm smartmontools net-tools \
      lsb-release iproute2 \
 && rm -rf /var/lib/apt/lists/*

# Pacotes oficiais do agente (base + tarefas de rede/deploy/esx/collect)
RUN set -eux; \
    base="https://github.com/glpi-project/glpi-agent/releases/download/${GLPI_AGENT_VERSION}"; \
    ver="${GLPI_AGENT_VERSION}-${GLPI_AGENT_RELEASE}"; \
    mkdir -p /tmp/glpi; \
    for p in glpi-agent glpi-agent-task-network glpi-agent-task-deploy \
             glpi-agent-task-esx glpi-agent-task-collect; do \
      curl -fsSL -o "/tmp/glpi/${p}.deb" "${base}/${p}_${ver}_all.deb"; \
    done; \
    apt-get update; \
    apt-get install -y --no-install-recommends /tmp/glpi/*.deb; \
    rm -rf /tmp/glpi /var/lib/apt/lists/*

COPY entrypoint.sh /usr/local/bin/entrypoint.sh
RUN chmod +x /usr/local/bin/entrypoint.sh

VOLUME ["/var/lib/glpi-agent"]

ENTRYPOINT ["/usr/local/bin/entrypoint.sh"]
