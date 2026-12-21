#!/usr/bin/env bash
set -euo pipefail

if [ "$#" -eq 0 ]; then
    echo "Использование: $0 <URL_репозитория_1> [URL_репозитория_2 ...]"
    echo "Пример: $0 https://github.com https://github.com"
    exit 1
fi

REPORT_DIR="/audit_reports"
rm -rf /tmp/repos "$REPORT_DIR"/*
mkdir -p "$REPORT_DIR"

audit_repo() {
    local repo_url="$1"
    local name
    name=$(basename "$repo_url" .git)
    local workdir="/tmp/repos/$name"
    local report="$REPORT_DIR/${name}_report.txt"

    echo "========================================" | tee "$report"
    echo "АУДИТ РЕПОЗИТОРИЯ: $name ($repo_url)" | tee -a "$report"
    echo "========================================" | tee -a "$report"

    git clone --depth 1 "$repo_url" "$workdir"
    cd "$workdir"

    echo -e "\n--- [1] ПОИСК СКРИПТОВ СБОРКИ (build.rs) ---" | tee -a "$report"
    find . -name "build.rs" -exec echo "Найден: {}" \; -exec cat {} \; >> "$report" 2>&1 || true

    echo -e "\n--- [2] ПОИСК ОПАСНЫХ И СИСТЕМНЫХ ВЫЗОВОВ (grep) ---" | tee -a "$report"
    grep -rnE "unsafe|Command::new|include_bytes!|include_str!|TcpStream|UdpSocket|reqwest|hyper|env::var" \
        --include="*.rs" . >> "$report" 2>&1 || echo "Совпадений не найдено." >> "$report"

    echo -e "\n--- [3] СТАТИЧЕСКИЙ АНАЛИЗ SEMGREP (только код) ---" | tee -a "$report"
    semgrep --config=auto --exclude=".github" --exclude="*Dockerfile*" --quiet . >> "$report" 2>&1 || true

    if [ -f "Cargo.toml" ]; then
        echo -e "\n--- [4] ПРОВЕРКА УЯЗВИМОСТЕЙ (cargo-audit) ---" | tee -a "$report"
        cargo generate-lockfile >> "$report" 2>&1 || true
        cargo audit >> "$report" 2>&1 || true

        echo -e "\n--- [5] ПОДСЧЕТ UNSAFE В ЗАВИСИМОСТЯХ (cargo-geiger) ---" | tee -a "$report"
        cargo geiger --workspace --all-features --output-format GitHubMarkdown >> "$report" 2>&1 || \
        cargo geiger --all-features --output-format GitHubMarkdown >> "$report" 2>&1 || true
    fi

    echo -e "\n[OK] Отчет для $name сохранен в $report"
}

for url in "$@"; do
    audit_repo "$url"
done

echo -e "\n========================================"
echo "АУДИТ ЗАВЕРШЕН! Отчеты в папке: $REPORT_DIR"
echo "========================================"
