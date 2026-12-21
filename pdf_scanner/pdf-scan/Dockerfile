FROM debian:bookworm-slim

ENV DEBIAN_FRONTEND=noninteractive

# Установка Python, curl, unzip и библиотек для peepdf
RUN apt-get update && apt-get install -y --no-install-recommends \
    python3 \
    python3-pip \
    curl \
    unzip \
    ca-certificates \
    && rm -rf /var/lib/apt/lists/*

WORKDIR /tools

# 1. Скачиваем PDFiD и pdf-parser от Дидье Стивенса
RUN curl -sL https://didierstevens.com/files/software/pdfid_v0_2_7.zip -o pdfid.zip \
    && unzip pdfid.zip -d /tools/pdfid \
    && curl -sL https://didierstevens.com/files/software/pdf-parser_V0_7_4.zip -o pdf-parser.zip \
    && unzip pdf-parser.zip -d /tools/pdf-parser \
    && rm *.zip

# 2. Устанавливаем peepdf-3 (актуальный форк для Python 3) и jsbeautifier для читаемости кода
RUN pip3 install --no-cache-dir --break-system-packages peepdf-3 jsbeautifier

# Создаем удобные алиасы для запуска из любой папки
RUN ln -s /tools/pdfid/pdfid.py /usr/local/bin/pdfid \
    && ln -s /tools/pdf-parser/pdf-parser.py /usr/local/bin/pdf-parser \
    && chmod +x /tools/pdfid/pdfid.py /tools/pdf-parser/pdf-parser.py

ARG PDF_FILE
WORKDIR /scan
COPY ${PDF_FILE} /scan/target.pdf

CMD ["sh", "-c", "echo '=== 1. ПРОВЕРКА ТЕГОВ (PDFiD) ===' && python3 /tools/pdfid/pdfid.py target.pdf && echo '\n=== 2. ГЛУБОКИЙ АНАЛИЗ (peepdf) ===' && peepdf -f target.pdf"]
