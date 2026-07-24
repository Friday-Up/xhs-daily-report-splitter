#!/usr/bin/env python3
"""启动器：自动扫描 docs 目录，让用户选择文件后执行拆分或发送邮件。"""
import getpass
import glob
import os
import subprocess
import sys

# Windows 中文控制台默认 GBK，重配 stdout/stderr 为 UTF-8 避免 UnicodeEncodeError
try:
    sys.stdout.reconfigure(encoding="utf-8")
    sys.stderr.reconfigure(encoding="utf-8")
except (AttributeError, OSError):
    pass

SPLIT_SCRIPT = "split_xhs_daily_reports_v6.py"
SEND_SCRIPT = "send_xhs_daily_emails.py"

PATTERNS = {
    "大日报": ["*大日报*", "*营销*日报*", "*数据源*"],
    "模板":   ["*模板*"],
    "项目清单": ["*项目*", "*清单*"],
    "邮件配置表": ["*邮件*"],
}


def find_files(keywords):
    found = []
    seen = set()
    for kw in keywords:
        for ext in [".xlsx", ".csv"]:
            for f in glob.glob(os.path.join("docs", kw + ext)):
                name = os.path.basename(f)
                if name not in seen:
                    seen.add(name)
                    found.append(f)
    return sorted(found)


def pick(label, keywords):
    files = find_files(keywords)
    if not files:
        print(f"[错误] docs 目录下没有找到{label}文件")
        return None
    if len(files) == 1:
        print(f"  {label}: {os.path.basename(files[0])}")
        return files[0]
    print(f"  请选择{label}文件:")
    for i, f in enumerate(files, 1):
        print(f"    {i}. {os.path.basename(f)}")
    while True:
        try:
            choice = int(input("  请输入编号: "))
            if 1 <= choice <= len(files):
                return files[choice - 1]
        except (ValueError, EOFError):
            pass
        print("  无效编号，请重新输入。")


def choose_function():
    print("请选择功能：")
    print("  1. 拆分日报")
    print("  2. 发送邮件")
    while True:
        try:
            choice = input("  请输入编号: ").strip()
            if choice == "1":
                return "split"
            if choice == "2":
                return "send"
        except (ValueError, EOFError):
            pass
        print("  无效编号，请重新输入。")


def run_split():
    source = pick("大日报", PATTERNS["大日报"])
    if not source:
        input("\n按回车键退出...")
        return

    template = pick("模板", PATTERNS["模板"])
    if not template:
        input("\n按回车键退出...")
        return

    project = pick("项目清单", PATTERNS["项目清单"])
    if not project:
        input("\n按回车键退出...")
        return

    print()
    print("=" * 46)
    print("  开始拆分...")
    print("=" * 46)
    print()

    ret = subprocess.call([
        sys.executable, SPLIT_SCRIPT,
        "--source", source,
        "--template", template,
        "--output-dir", "拆分结果",
        "--project-file", project,
    ])

    print()
    if ret == 0:
        print("=" * 46)
        print("  拆分完成！结果在「拆分结果」文件夹中")
        if sys.platform == "win32":
            print("  已由本机 Microsoft Excel 刷新并保存，可直接发送")
        else:
            print("  打开 Excel 后请点击 数据 → 全部刷新")
        print("=" * 46)
        if sys.platform == "win32":
            os.startfile("拆分结果")
        elif sys.platform == "darwin":
            subprocess.call(["open", "拆分结果"])
    else:
        print("=" * 46)
        print("  拆分出错，请检查上方错误信息")
        print("=" * 46)

    input("\n按回车键退出...")


def run_send():
    config = pick("邮件配置表", PATTERNS["邮件配置表"])
    if not config:
        input("\n按回车键退出...")
        return

    env = os.environ.copy()
    if not env.get("XHS_MAIL_USER") or not env.get("XHS_MAIL_PASS"):
        print()
        print("  未在 .env 或环境变量中检测到完整邮箱凭据。")
        user = input("  请输入 SMTP 账号（如 liqiongqiong@seif.com）: ").strip()
        pwd = getpass.getpass("  请输入 SMTP 密码: ").strip()
        env["XHS_MAIL_USER"] = user
        env["XHS_MAIL_PASS"] = pwd
        if not env.get("XHS_MAIL_SENDER"):
            env["XHS_MAIL_SENDER"] = user.replace("@seif.com", "@ssjxgroup.com")

    print()
    print("=" * 46)
    print("  开始发送邮件...")
    print("=" * 46)
    print()

    ret = subprocess.call([
        sys.executable, SEND_SCRIPT,
        "--config", config,
        "--output-dir", "拆分结果",
    ], env=env)

    print()
    if ret == 0:
        print("=" * 46)
        print("  邮件发送完成")
        print("=" * 46)
    else:
        print("=" * 46)
        print("  发送过程有错误，请检查上方信息")
        print("=" * 46)

    input("\n按回车键退出...")


def main():
    os.chdir(os.path.dirname(os.path.abspath(__file__)))

    print("=" * 46)
    print("  小红书广告日报批量拆分 / 发送工具")
    print("=" * 46)
    print()

    if not os.path.isdir("docs"):
        print("[错误] 未找到 docs 目录")
        input("\n按回车键退出...")
        return

    func = choose_function()
    print()
    if func == "split":
        run_split()
    else:
        run_send()


if __name__ == "__main__":
    main()
