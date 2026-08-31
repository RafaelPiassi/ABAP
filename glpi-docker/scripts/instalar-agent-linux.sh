#!/usr/bin/env bash
# ---------------------------------------------------------------------
# Instala o GLPI Agent NATIVAMENTE em uma maquina Linux (Debian/Ubuntu,
# RHEL/Rocky/Alma/CentOS/Fedora ou qualquer distro via AppImage) e deixa
# o servico rodando como daemon apontando para o GLPI da Boa Safra.
#
# Uso:
#   sudo ./instalar-agent-linux.sh --server http://10.0.0.10:8080/front/inventory.php \
#                                  --tag boasafra
#
# Opcoes:
#   --server URL   endpoint de inventario do GLPI  (obrigatorio)
#   --tag NOME     etiqueta do agente              (padrao: boasafra)
#   --version X.Y  versao do agente                (padrao: 1.19)
#   --delay SEG    intervalo entre inventarios     (padrao: 3600)
#   --appimage     forca o modo AppImage (sem pacote da distro)
#   --no-ssl-check ignora validacao do certificado TLS
# ---------------------------------------------------------------------
set -euo pipefail

AGENT_VERSION="1.19"
SERVER=""
TAG="boasafra"
DELAY="3600"
FORCE_APPIMAGE=0
NO_SSL_CHECK=0

while [ $# -gt 0 ]; do
  case "$1" in
    --server)       SERVER="$2"; shift 2 ;;
    --tag)          TAG="$2"; shift 2 ;;
    --version)      AGENT_VERSION="$2"; shift 2 ;;
    --delay)        DELAY="$2"; shift 2 ;;
    --appimage)     FORCE_APPIMAGE=1; shift ;;
    --no-ssl-check) NO_SSL_CHECK=1; shift ;;
    -h|--help)      sed -n '2,20p' "$0"; exit 0 ;;
    *) echo "Opcao desconhecida: $1" >&2; exit 1 ;;
  esac
done

[ -n "${SERVER}" ] || { echo "ERRO: informe --server URL" >&2; exit 1; }
[ "$(id -u)" -eq 0 ] || { echo "ERRO: rode como root (sudo)" >&2; exit 1; }

REL="https://github.com/glpi-project/glpi-agent/releases/download/${AGENT_VERSION}"
TMP="$(mktemp -d)"
trap 'rm -rf "${TMP}"' EXIT

detectar_familia() {
  if   command -v apt-get >/dev/null 2>&1; then echo debian
  elif command -v dnf     >/dev/null 2>&1; then echo rhel
  elif command -v yum     >/dev/null 2>&1; then echo rhel
  else echo outra
  fi
}

FAMILIA="$(detectar_familia)"
[ "${FORCE_APPIMAGE}" -eq 1 ] && FAMILIA="outra"

echo "==> Familia detectada: ${FAMILIA}"
echo "==> Instalando GLPI Agent ${AGENT_VERSION}"

case "${FAMILIA}" in
  debian)
    export DEBIAN_FRONTEND=noninteractive
    apt-get update
    apt-get install -y --no-install-recommends curl ca-certificates \
      dmidecode pciutils usbutils hdparm net-tools
    for p in glpi-agent glpi-agent-task-network; do
      curl -fL --progress-bar -o "${TMP}/${p}.deb" \
        "${REL}/${p}_${AGENT_VERSION}-1_all.deb"
    done
    apt-get install -y "${TMP}/glpi-agent.deb" "${TMP}/glpi-agent-task-network.deb"
    CONF="/etc/glpi-agent/agent.cfg"
    SERVICO="glpi-agent"
    ;;
  rhel)
    PKG="$(command -v dnf || command -v yum)"
    "${PKG}" install -y curl dmidecode pciutils usbutils hdparm net-tools || true
    for u in "${REL}/glpi-agent-${AGENT_VERSION}-1.noarch.rpm" \
             "${REL}/glpi-agent-task-network-${AGENT_VERSION}-1.noarch.rpm"; do
      curl -fL --progress-bar -o "${TMP}/$(basename "$u")" "$u"
    done
    "${PKG}" install -y "${TMP}"/*.rpm
    CONF="/etc/glpi-agent/agent.cfg"
    SERVICO="glpi-agent"
    ;;
  outra)
    echo "    distro sem pacote nativo -> usando AppImage"
    curl -fL --progress-bar -o /usr/local/bin/glpi-agent \
      "${REL}/glpi-agent-${AGENT_VERSION}-x86_64.AppImage"
    chmod +x /usr/local/bin/glpi-agent
    mkdir -p /etc/glpi-agent
    CONF="/etc/glpi-agent/agent.cfg"
    SERVICO="glpi-agent"
    cat > /etc/systemd/system/glpi-agent.service <<UNIT
[Unit]
Description=GLPI Agent
After=network-online.target
Wants=network-online.target

[Service]
Type=simple
ExecStart=/usr/local/bin/glpi-agent --daemon --no-fork --conf-file=${CONF}
Restart=on-failure
RestartSec=10

[Install]
WantedBy=multi-user.target
UNIT
    ;;
esac

echo "==> Escrevendo ${CONF}"
cat > "${CONF}" <<CFG
# Configuracao gerada por instalar-agent-linux.sh (Boa Safra)
server = ${SERVER}
tag = ${TAG}
delaytime = ${DELAY}
logger = File
logfile = /var/log/glpi-agent.log
no-ssl-check = ${NO_SSL_CHECK}
CFG

echo "==> Habilitando o servico"
systemctl daemon-reload
systemctl enable --now "${SERVICO}"

echo "==> Enviando um inventario agora (forcado)"
if command -v glpi-agent >/dev/null 2>&1; then
  glpi-agent --force --conf-file="${CONF}" || \
    echo "    (o envio forcado falhou; confira a URL do servidor e a rede)"
fi

echo
echo "Instalado. Comandos uteis:"
echo "  systemctl status glpi-agent"
echo "  journalctl -u glpi-agent -f"
echo "  tail -f /var/log/glpi-agent.log"
echo "  glpi-agent --force            # inventario sob demanda"
