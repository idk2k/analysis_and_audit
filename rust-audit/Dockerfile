FROM rust:1-slim-bookworm

RUN apt-get update && apt-get install -y --no-install-recommends \
    git \
    ca-certificates \
    pkg-config \
    libssl-dev \
    python3 \
    python3-pip \
    less \
    && rm -rf /var/lib/apt/lists/*

RUN pip3 install --no-cache-dir --break-system-packages semgrep
RUN cargo install cargo-audit cargo-geiger

COPY audit.sh /usr/local/bin/audit.sh
COPY net_audit.sh /usr/local/bin/net_audit.sh

# Убираем Windows-переносы строк (CRLF) на случай сохранения файлов в Блокноте/VS Code
RUN sed -i 's/\r$//' /usr/local/bin/audit.sh /usr/local/bin/net_audit.sh && \
    chmod +x /usr/local/bin/audit.sh /usr/local/bin/net_audit.sh

WORKDIR /audit_reports

CMD ["/bin/bash"]
