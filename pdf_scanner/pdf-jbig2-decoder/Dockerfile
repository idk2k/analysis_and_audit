FROM debian:bookworm-slim

ENV DEBIAN_FRONTEND=noninteractive

# Устанавливаем mupdf-tools (для извлечения потоков) и jbig2dec (для проверки заголовков JBIG2)
RUN apt-get update && apt-get install -y --no-install-recommends \
    mupdf-tools \
    jbig2dec \
    && rm -rf /var/lib/apt/lists/*

ARG PDF_FILE
WORKDIR /scan
COPY ${PDF_FILE} /scan/target.pdf

CMD ["sh", "-c", "\
    mkdir -p /scan/extracted && cd /scan/extracted && \
    mutool extract /scan/target.pdf >/dev/null && \
    JB_FILES=$(ls *.jb2 *.jbig2 2>/dev/null || true) && \
    if [ -z \"$JB_FILES\" ]; then \
        mudraw -o /dev/null /scan/target.pdf 2>&1 | grep -iE 'error|warn|jbig2' || echo '[OK] Ошибок декодирования JBIG2 не найдено!'; \
    else \
        ERRORS=0 && \
        for f in $JB_FILES; do \
            OUT=$(jbig2dec -o /dev/null \"$f\" 2>&1) || ERRORS=$((ERRORS+1)); \
            echo \"$OUT\" | grep -qiE 'warning|error|corrupt|invalid' && ERRORS=$((ERRORS+1)); \
        done && \
        echo \"[ГОТОВО] Найдено проблем в потоках JBIG2: $ERRORS\"; \
    fi \
"]
