#!/bin/bash
# Oracle Cloud VM 一键部署脚本
# 在 SSH 连接到 VM 后运行此脚本

set -e

echo "=== 1. 更新系统 ==="
sudo apt update && sudo apt upgrade -y

echo "=== 2. 安装 Python 3.11 和依赖 ==="
sudo apt install -y python3 python3-pip python3-venv git nginx

echo "=== 3. 克隆项目 ==="
cd ~
git clone https://github.com/Ethanwithtech/ethans-tool-kingdom.git
cd ethans-tool-kingdom/ethan_tool

echo "=== 4. 创建虚拟环境并安装依赖 ==="
python3 -m venv venv
source venv/bin/activate
pip install -r requirements.txt
pip install gunicorn

echo "=== 5. 创建 systemd 服务 ==="
sudo tee /etc/systemd/system/ethantool.service > /dev/null <<EOF
[Unit]
Description=Ethan's Tool Kingdom
After=network.target

[Service]
User=ubuntu
WorkingDirectory=/home/ubuntu/ethans-tool-kingdom/ethan_tool
Environment="PATH=/home/ubuntu/ethans-tool-kingdom/ethan_tool/venv/bin"
Environment="PORT=8000"
ExecStart=/home/ubuntu/ethans-tool-kingdom/ethan_tool/venv/bin/gunicorn -w 2 -b 127.0.0.1:8000 --timeout 300 app:app
Restart=always
RestartSec=5

[Install]
WantedBy=multi-user.target
EOF

echo "=== 6. 配置 Nginx 反向代理 ==="
sudo tee /etc/nginx/sites-available/ethantool > /dev/null <<EOF
server {
    listen 80;
    server_name _;
    client_max_body_size 200M;

    location / {
        proxy_pass http://127.0.0.1:8000;
        proxy_set_header Host \$host;
        proxy_set_header X-Real-IP \$remote_addr;
        proxy_set_header X-Forwarded-For \$proxy_add_x_forwarded_for;
        proxy_read_timeout 300s;
        proxy_connect_timeout 300s;
    }
}
EOF

sudo ln -sf /etc/nginx/sites-available/ethantool /etc/nginx/sites-enabled/
sudo rm -f /etc/nginx/sites-enabled/default

echo "=== 7. 开放防火墙端口 ==="
sudo iptables -I INPUT 6 -m state --state NEW -p tcp --dport 80 -j ACCEPT
sudo iptables -I INPUT 6 -m state --state NEW -p tcp --dport 443 -j ACCEPT
sudo netfilter-persistent save 2>/dev/null || true

echo "=== 8. 启动服务 ==="
sudo systemctl daemon-reload
sudo systemctl enable ethantool
sudo systemctl start ethantool
sudo systemctl restart nginx

echo ""
echo "========================================="
echo "  部署完成！"
echo "  访问: http://$(curl -s ifconfig.me)"
echo "========================================="
