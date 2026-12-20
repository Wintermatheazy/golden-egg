#!/bin/bash
set -e
export DEBIAN_FRONTEND=noninteractive
apt-get update -y
apt-get install -y python3 python3-venv curl
mkdir -p /opt/golden-egg
cd /opt/golden-egg
curl -fsSL --retry 10 --retry-all-errors --retry-delay 2 -o app.py "https://cdn.jsdelivr.net/gh/Wintermatheazy/golden-egg@main/app.py"
python3 -m venv .venv
.venv/bin/pip install -q -i https://mirrors.cloud.tencent.com/pypi/simple flask qrcode pillow python-docx
# Secrets live only on the server, never in this repo.
if [ ! -f /opt/golden-egg/secrets.env ]; then
  umask 077
  printf 'ADMIN_PASSWORD=egg-%s\nSECRET_KEY=%s\n' "$(head -c 4 /dev/urandom | od -An -tx1 | tr -d ' \n')" "$(head -c 32 /dev/urandom | od -An -tx1 | tr -d ' \n')" > /opt/golden-egg/secrets.env
fi
cat > /etc/systemd/system/golden-egg.service <<'UNIT'
[Unit]
Description=Golden Egg
After=network.target
[Service]
WorkingDirectory=/opt/golden-egg
Environment=PORT=80
Environment=BASE_URL=http://139.199.231.118
EnvironmentFile=/opt/golden-egg/secrets.env
ExecStart=/opt/golden-egg/.venv/bin/python app.py
Restart=always
[Install]
WantedBy=multi-user.target
UNIT
systemctl daemon-reload
systemctl enable golden-egg
systemctl restart golden-egg
sleep 2
curl -s -o /dev/null -w "HTTP %{http_code}\n" http://127.0.0.1/
echo "DEPLOY DONE"
