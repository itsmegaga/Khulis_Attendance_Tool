from api.index import app

if __name__ == '__main__':
    print("正在启动考勤系统 Web 服务...")
    print("访问地址: http://127.0.0.1:5001")
    app.run(host='0.0.0.0', port=5001, debug=True)
