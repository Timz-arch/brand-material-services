#!/bin/bash
echo "=== DEGSON 桌卡生成平台 ==="
echo "正在启动服务..."
cd "$(dirname "$0")"
pip install flask pymupdf openpyxl -q
python3 app.py
