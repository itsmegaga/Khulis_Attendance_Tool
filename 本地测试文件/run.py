from api.index import app

if __name__ == '__main__':
    print("正在启动自动补卡系统本地 Web 服务...")
    print("访问地址: http://127.0.0.1:5002")
    app.run(host='0.0.0.0', port=5002, debug=True)
