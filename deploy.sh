#!/bin/bash
set -e
export DEBIAN_FRONTEND=noninteractive
apt-get update -y
apt-get install -y python3 python3-venv curl
mkdir -p /opt/golden-egg
cd /opt/golden-egg
curl -fsSL --retry 10 --retry-all-errors --retry-delay 2 -o app.py "https://cdn.jsdelivr.net/gh/Wintermatheazy/golden-egg@main/app.py"
python3 -m venv .venv
.venv/bin/pip install -q -i https://mirrors.cloud.tencent.com/pypi/simple flask qrcode pillow
cat > /etc/systemd/system/golden-egg.service <<'EOF'
[Unit]
Description=Golden Egg
After=network.target
[Service]
WorkingDirectory=/opt/golden-egg
Environment=PORT=80
Environment=BASE_URL=http://139.199.231.118
Environment=ADMIN_PASSWORD=egg-b6826d
Environment=SECRET_KEY=3d7fbcfbe5508f4c64dc406548615edd9041827aaabf9d44
ExecStart=/opt/golden-egg/.venv/bin/python app.py
Restart=always
[Install]
WantedBy=multi-user.target
EOF
systemctl daemon-reload
systemctl enable golden-egg
systemctl restart golden-egg
sleep 2
curl -s -o /dev/null -w "HTTP %{http_code}\n" http://127.0.0.1/
echo "DEPLOY DONE"
