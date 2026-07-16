import os
from app import app

if __name__ == '__main__':
    print("==================================================")
    print("🔥 GPEC 外籍员工薪酬独立核算系统正在启动 Web 服务...")
    print("访问地址: http://127.0.0.1:5002")
    print("==================================================")
    app.run(host='0.0.0.0', port=5002, debug=True)
