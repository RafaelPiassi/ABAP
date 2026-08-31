#!/usr/bin/env bash
# ---------------------------------------------------------------------
# Baixa TUDO que a stack GLPI da Boa Safra precisa, na SUA maquina:
#   - imagens Docker do servidor GLPI e do MariaDB
#   - pacotes do GLPI Agent para Linux (.deb, .rpm e AppImage)
#
# Uso:  ./scripts/baixar-tudo.sh
# ---------------------------------------------------------------------
set -euo pipefail

cd "$(dirname "$0")/.."

# Le o .env se existir, senao usa os padroes
if [ -f .env ]; then
  set -a; . ./.env; set +a
fi

GLPI_VERSION="${GLPI_VERSION:-10.0.26}"
DB_VERSION="${DB_VERSION:-11.4}"
GLPI_AGENT_VERSION="${GLPI_AGENT_VERSION:-1.19}"
REL="https://github.com/glpi-project/glpi-agent/releases/download/${GLPI_AGENT_VERSION}"
DEST="downloads/agent-${GLPI_AGENT_VERSION}"

echo "==> Baixando imagens Docker"
docker pull "glpi/glpi:${GLPI_VERSION}"
docker pull "mariadb:${DB_VERSION}"

echo
echo "==> Baixando pacotes do GLPI Agent ${GLPI_AGENT_VERSION} em ${DEST}"
mkdir -p "${DEST}"
for f in \
  "glpi-agent_${GLPI_AGENT_VERSION}-1_all.deb" \
  "glpi-agent-task-network_${GLPI_AGENT_VERSION}-1_all.deb" \
  "glpi-agent-task-deploy_${GLPI_AGENT_VERSION}-1_all.deb" \
  "glpi-agent-task-esx_${GLPI_AGENT_VERSION}-1_all.deb" \
  "glpi-agent-task-collect_${GLPI_AGENT_VERSION}-1_all.deb" \
  "glpi-agent-${GLPI_AGENT_VERSION}-1.noarch.rpm" \
  "glpi-agent-task-network-${GLPI_AGENT_VERSION}-1.noarch.rpm" \
  "glpi-agent-${GLPI_AGENT_VERSION}-x86_64.AppImage" \
  ; do
  echo "  - ${f}"
  curl -fL --progress-bar -o "${DEST}/${f}" "${REL}/${f}"
done

echo
echo "==> Construindo a imagem do agente Linux"
docker compose build agent

echo
echo "Pronto. Imagens locais:"
docker images | grep -Ei 'glpi|mariadb' || true
echo
echo "Arquivos em ${DEST}:"
ls -lh "${DEST}"
