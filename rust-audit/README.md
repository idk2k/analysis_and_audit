
docker build -t rust-repo-auditor .

docker run --rm -it rust-repo-auditor

audit.sh https://github.com/rcd27/blockcheckw https://github.com/rcd27/reflex
net_audit.sh

docker cp <ID_КОНТЕЙНЕРА>:/audit_reports/. ./reports/

exit (inside container)

