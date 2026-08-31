#!/bin/sh
# Gera o glpi-agent.cfg a partir das variaveis de ambiente e roda o agente
# em primeiro plano (o Docker cuida do restart).
set -eu

SERVER="${GLPI_AGENT_SERVER:-http://localhost:8080/front/inventory.php}"
TAG="${GLPI_AGENT_TAG:-boasafra}"
DELAY="${GLPI_AGENT_DELAYTIME:-3600}"

cat > /etc/glpi-agent/agent.cfg <<CFG
server = ${SERVER}
tag = ${TAG}
delaytime = ${DELAY}
logger = stderr
debug = ${GLPI_AGENT_DEBUG:-0}
no-ssl-check = ${GLPI_AGENT_NO_SSL_CHECK:-0}
CFG

echo "[glpi-agent] servidor : ${SERVER}"
echo "[glpi-agent] tag      : ${TAG}"
echo "[glpi-agent] intervalo: ${DELAY}s"

# Envia um inventario assim que sobe e depois entra no laco do daemon
exec /usr/bin/glpi-agent --daemon --no-fork --conf-file=/etc/glpi-agent/agent.cfg "$@"
