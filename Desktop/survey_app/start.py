"""
石头扫地机器人问卷调查系统 - 启动器
支持 Serveo.net 公网隧道，顾客可直接访问
"""

import sys
import os
import subprocess
import threading
import time
import signal
import re

# ===== 配置 =====
# 数据保存目录（可改成任意你想要的路径）
DATA_DIR = r"C:\Users\Lenovo\Desktop\survey_app\data"


def start_flask():
    os.environ["SURVEY_DATA_DIR"] = DATA_DIR
    os.makedirs(DATA_DIR, exist_ok=True)
    from app import app
    print(f"\n[数据] 保存目录: {DATA_DIR}")
    app.run(host="0.0.0.0", port=5000, debug=False)


def try_serveo():
    """通过 serveo.net 创建 SSH 隧道，获取公网链接"""
    print("\n[网络] 正在通过 serveo.net 创建公网链接...")
    try:
        proc = subprocess.Popen(
            ["ssh", "-o", "StrictHostKeyChecking=no", "-o", "ServerAliveInterval=60",
             "-R", "80:localhost:5000", "serveo.net"],
            stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
            universal_newlines=True, bufsize=1
        )
        url = None
        for line in proc.stdout:
            stripped = line.strip()
            if stripped:
                print(f"  {stripped}")
            # 匹配 https://xxx.serveousercontent.com 格式的链接
            start = stripped.find("https://")
            if start >= 0:
                end = stripped.find(" ", start)
                if end < 0:
                    end = len(stripped)
                candidate = stripped[start:end].rstrip('.')
                if "serveo" in candidate.lower():
                    url = candidate
                    break
        if url:
            return url, proc
        proc.kill()
    except Exception as e:
        print(f"  [网络] serveo 失败: {e}")
    return None, None


def main():
    print("=" * 55)
    print("  石头扫地机器人问卷调查系统 v2")
    print("=" * 55)
    print(f"  数据目录: {DATA_DIR}")
    print("=" * 55)

    # 启动 Flask（后台线程）
    flask_thread = threading.Thread(target=start_flask, daemon=True)
    flask_thread.start()
    time.sleep(2)

    # 获取公网链接
    tunnel_url = None
    tunnel_proc = None

    url, proc = try_serveo()
    if url:
        tunnel_url, tunnel_proc = url, proc

    print("\n" + "=" * 55)
    print("  [OK] 问卷调查系统已启动！")
    print("=" * 55)

    if tunnel_url:
        print(f"\n  [公网链接] 顾客填写地址（可粘贴到店铺页面）:")
        print(f"     {tunnel_url}")
        print()
    else:
        print("\n  [提示] 未能创建公网隧道")
        print("  仅内网可访问: http://192.168.x.x:5000")
        print()

    print(f"  [本机]    http://127.0.0.1:5000")
    print(f"  [导出]    http://127.0.0.1:5000/export")
    print(f"  [数据]    {DATA_DIR}")
    print(f"\n  按 Ctrl+C 停止服务")
    print("=" * 55)

    try:
        while True:
            time.sleep(1)
    except KeyboardInterrupt:
        print("\n正在停止...")
        if tunnel_proc:
            tunnel_proc.kill()
        os.kill(os.getpid(), signal.SIGTERM)


if __name__ == "__main__":
    main()
