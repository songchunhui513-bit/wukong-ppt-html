#!/bin/bash
cd "$(dirname "$0")"
python3 -m http.server 8888 &
echo "PPT 已启动！请在浏览器打开："
echo "http://localhost:8888"
open "http://localhost:8888"
