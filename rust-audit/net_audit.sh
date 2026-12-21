#!/usr/bin/env bash
set -euo pipefail

REPOS_DIR="${1:-/tmp/repos}"
REPORT="/audit_reports/network_ioc_report.txt"
mkdir -p /audit_reports

if [ ! -d "$REPOS_DIR" ] || [ -z "$(ls -A "$REPOS_DIR" 2>/dev/null)" ]; then
    echo "[!] Папка $REPOS_DIR пуста. Сначала запустите audit.sh или укажите путь к папке."
    exit 1
fi

echo "========================================================" | tee "$REPORT"
echo "ПОИСК СЕТЕВЫХ ИНДИКАТОРОВ (IP, URL, СОКЕТЫ) В ИСХОДНИКАХ" | tee -a "$REPORT"
echo "========================================================" | tee -a "$REPORT"

for repo in "$REPOS_DIR"/*; do
    [ -d "$repo" ] || continue
    name=$(basename "$repo")

    echo -e "\n########################################################" | tee -a "$REPORT"
    echo "РЕПОЗИТОРИЙ: $name" | tee -a "$REPORT"
    echo "########################################################" | tee -a "$REPORT"

    echo -e "\n--- [1] ВСЕ IPv4-АДРЕСА В КОДЕ И КОНФИГАХ ---" | tee -a "$REPORT"
    grep -rnEo '\b([0-9]{1,3}\.){3}[0-9]{1,3}\b' \
        --exclude-dir=".git" --exclude-dir="target" "$repo" >> "$REPORT" 2>&1 || echo "Не найдено." >> "$REPORT"

    echo -e "\n--- [2] ВСЕ URL (HTTP / HTTPS / WS / SOCKS) ---" | tee -a "$REPORT"
    grep -rnEo '(https?|wss?|socks[45]?h?)://[^\s"'\''<>)]+' \
        --exclude-dir=".git" --exclude-dir="target" "$repo" >> "$REPORT" 2>&1 || echo "Не найдено." >> "$REPORT"

    echo -e "\n--- [3] ОПЕРАЦИИ ОТПРАВКИ / ПРИЕМА ДАННЫХ И DNS ---" | tee -a "$REPORT"
    grep -rnE '\.(connect|bind|send_to|recv_from|write_all|lookup_host|to_socket_addrs)\b|SocketAddr|Ipv4Addr|Ipv6Addr|ToSocketAddrs' \
        --exclude-dir=".git" --exclude-dir="target" "$repo" >> "$REPORT" 2>&1 || echo "Не найдено." >> "$REPORT"

    echo -e "\n--- [4] ПОДОЗРИТЕЛЬНАЯ ОБФУСКАЦИЯ (длинный Base64 или байтовые массивы) ---" | tee -a "$REPORT"
    grep -rnE '[A-Za-z0-9+/]{40,}={0,2}|(\\x[0-9a-fA-F]{2}){8,}' \
        --exclude-dir=".git" --exclude-dir="target" "$repo" >> "$REPORT" 2>&1 || echo "Не найдено." >> "$REPORT"
done

echo -e "\n[OK] Сетевой отчет сохранен в $REPORT"
