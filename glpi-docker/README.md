# GLPI Boa Safra — servidor em Docker + agente Linux

Stack pronta para subir o **GLPI** (servidor + banco) em Docker na sua máquina
e instalar o **GLPI Agent** em Linux, seja em container ou nativamente.

Versões usadas (validadas em 31/08/2026):

| Componente | Versão | Origem |
|---|---|---|
| GLPI | `10.0.26` (linha 10.0) / `11.0.8` (linha 11.0) | imagem oficial `glpi/glpi` |
| Banco | MariaDB `11.4` | `mariadb` |
| GLPI Agent | `1.19` | pacotes oficiais do release do GitHub |

---

## 1. Baixar tudo

```bash
git clone https://github.com/RafaelPiassi/ABAP.git
cd ABAP/glpi-docker
cp .env.example .env      # troque as senhas!
./scripts/baixar-tudo.sh
```

O script baixa as imagens Docker (`glpi/glpi`, `mariadb`), os pacotes do agente
para Linux (`.deb`, `.rpm` e `AppImage`) em `downloads/agent-1.19/` e constrói a
imagem local do agente.

Se preferir só as imagens:

```bash
docker pull glpi/glpi:10.0.26
docker pull mariadb:11.4
```

## 2. Subir o servidor

```bash
docker compose up -d
docker compose logs -f glpi
```

Acesse `http://localhost:8080`.

A instalação do banco é automática (a imagem roda o instalador quando as cinco
variáveis `GLPI_DB_*` estão definidas). Credenciais padrão do GLPI no primeiro
acesso: `glpi / glpi` — **troque na hora**, junto com `post-only`, `tech` e
`normal`.

Fuso horário (opcional, mas recomendado):

```bash
docker compose exec db mariadb -uroot -p"$DB_ROOT_PASSWORD" \
  -e "GRANT SELECT ON mysql.time_zone_name TO 'glpi'@'%'; FLUSH PRIVILEGES;"
docker compose exec glpi /var/www/glpi/bin/console database:enable_timezones
```

Depois, no GLPI: **Configurar → Geral → Inventário** e ative
*Habilitar o inventário nativo* — sem isso o endpoint
`/front/inventory.php` recusa os agentes.

## 3. Agente Linux

### 3a. Em container (inventaria o próprio host Docker e faz varredura de rede)

```bash
docker compose --profile agent up -d --build
docker compose logs -f agent
```

O serviço sobe com `network_mode: host` e `pid: host`, e monta `/proc`, `/sys` e
`/dev` em modo leitura — sem isso o agente inventariaria o container, não a
máquina. Configuração vem de `GLPI_AGENT_SERVER`, `GLPI_AGENT_TAG` e
`GLPI_AGENT_DELAYTIME` no `.env`.

> `network_mode: host` só funciona em Docker sobre Linux. No Docker Desktop
> (macOS/Windows) use a instalação nativa dentro da VM/máquina alvo.

### 3b. Nativo (é o modo recomendado para as estações e servidores do parque)

```bash
sudo ./scripts/instalar-agent-linux.sh \
  --server http://IP-DO-SERVIDOR:8080/front/inventory.php \
  --tag boasafra
```

O script detecta a distro e:

- **Debian/Ubuntu** → instala os `.deb` oficiais (`glpi-agent` + `glpi-agent-task-network`) com as dependências Perl;
- **RHEL/Rocky/Alma/CentOS/Fedora** → instala os `.rpm` equivalentes;
- **outras distros** (ou com `--appimage`) → instala o AppImage em `/usr/local/bin/glpi-agent` e cria a unit systemd.

Em todos os casos ele grava `/etc/glpi-agent/agent.cfg`, habilita o serviço
`glpi-agent` e dispara um inventário imediato.

Opções: `--version`, `--delay`, `--appimage`, `--no-ssl-check`.

Verificação:

```bash
systemctl status glpi-agent
tail -f /var/log/glpi-agent.log
glpi-agent --force        # inventário sob demanda
```

No GLPI o equipamento aparece em **Ativos → Computadores** e o agente em
**Administração → Inventário → Agentes**.

## 4. Operação

```bash
docker compose ps
docker compose down                 # para (mantém os volumes)
docker compose down -v              # APAGA banco e arquivos — cuidado
docker compose pull && docker compose up -d   # atualiza a imagem
```

### Backup

```bash
docker compose exec db mariadb-dump -uroot -p"$DB_ROOT_PASSWORD" glpi \
  | gzip > backup-glpi-$(date +%F).sql.gz
docker run --rm -v glpi-boasafra_glpi_data:/data -v "$PWD":/bkp alpine \
  tar czf /bkp/backup-files-$(date +%F).tar.gz -C /data .
```

## Estrutura

```
glpi-docker/
├── docker-compose.yml            servidor GLPI + MariaDB + agente (profile "agent")
├── .env.example                  versões, senhas, porta e config do agente
├── agent/
│   ├── Dockerfile                agente Linux a partir dos .deb oficiais
│   └── entrypoint.sh             gera o agent.cfg e roda o daemon
└── scripts/
    ├── baixar-tudo.sh            baixa imagens + pacotes do agente
    └── instalar-agent-linux.sh   instalação nativa (deb/rpm/AppImage) + systemd
```
