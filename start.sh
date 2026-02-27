#!/bin/bash
cd /root/.openclaw/workspace/financial_report
export FLASK_APP=app.py
export FLASK_ENV=production
python3 -c "from app import app; app.run(host='0.0.0.0', port=8080, debug=False, threaded=True)" > /tmp/flask.log 2>&1 &
echo "Flask应用已启动在端口8080"
sleep 2
curl -s http://localhost:8080/ > /dev/null && echo "✅ 服务正常" || echo "❌ 启动失败"