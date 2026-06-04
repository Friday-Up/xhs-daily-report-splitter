#!/usr/bin/env python3
"""启动器：自动扫描 docs 目录，让用户选择文件后执行拆分。"""
import glob
import os
import subprocess
import sys

SCRIPT = "split_xhs_daily_reports_v6.py"

PATTERNS = {
    "大日报": ["*大日报*", "*营销*日报*", "*数据源*"],
    "模板":   ["*模板*"],
    "项目清单": ["*项目*", "*清单*"],
}


def find_files(keywords):
    found = []
    seen = set()
    for kw in keywords:
        for f in glob.glob(os.path.join("docs", kw + ".xlsx")):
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


def main():
    os.chdir(os.path.dirname(os.path.abspath(__file__)))

    print("=" * 46)
    print("  小红书广告日报批量拆分工具")
    print("=" * 46)
    print()

    if not os.path.isdir("docs"):
        print("[错误] 未找到 docs 目录")
        input("\n按回车键退出...")
        return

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
        sys.executable, SCRIPT,
        "--source", source,
        "--template", template,
        "--output-dir", "拆分结果",
        "--project-file", project,
    ])

    print()
    if ret == 0:
        print("=" * 46)
        print("  拆分完成！结果在「拆分结果」文件夹中")
        print("  打开 Excel 后请点击 数据 → 全部刷新")
        print("=" * 46)
        # 尝试打开输出文件夹
        if sys.platform == "win32":
            os.startfile("拆分结果")
        elif sys.platform == "darwin":
            subprocess.call(["open", "拆分结果"])
    else:
        print("=" * 46)
        print("  拆分出错，请检查上方错误信息")
        print("=" * 46)

    input("\n按回车键退出...")


if __name__ == "__main__":
    main()
