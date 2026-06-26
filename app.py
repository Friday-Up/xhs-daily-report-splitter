import glob
import os
import subprocess
import sys
from pathlib import Path

import streamlit as st

# 确保工作目录是脚本所在目录
os.chdir(Path(__file__).parent)

st.set_page_config(page_title="小红书广告日报工具", layout="wide")

st.title("📊 小红书广告日报工具")

tab_split, tab_send = st.tabs(["拆分日报", "发送邮件"])


def run_script(args: list) -> subprocess.CompletedProcess:
    return subprocess.run(
        [sys.executable] + args,
        capture_output=True,
        text=True,
        cwd=Path(__file__).parent,
    )


def find_files(patterns: list, directory: str = "docs") -> list:
    found = []
    seen = set()
    for p in patterns:
        for ext in [".xlsx", ".csv"]:
            for f in glob.glob(os.path.join(directory, p + ext)):
                name = os.path.basename(f)
                if name not in seen:
                    seen.add(name)
                    found.append(f)
    return sorted(found)


def save_uploaded_file(uploaded_file, directory: str) -> str:
    """将上传的内存文件保存到磁盘，返回绝对路径。"""
    directory = Path(directory)
    directory.mkdir(parents=True, exist_ok=True)
    file_path = directory / uploaded_file.name
    file_path.write_bytes(uploaded_file.getvalue())
    return str(file_path)


def open_file_location(path: str) -> None:
    """在系统文件管理器中打开文件所在位置。"""
    path = Path(path).resolve()
    if sys.platform == "darwin":
        subprocess.run(["open", "-R", str(path)], check=False)
    elif sys.platform == "win32":
        subprocess.run(["explorer", "/select," + str(path)], check=False)
    else:
        subprocess.run(["xdg-open", str(path.parent)], check=False)


def file_selector_card(label: str, patterns: list, upload_key: str, upload_dir: Path):
    """渲染一个文件选择卡片：docs 下拉选择 + 可折叠的上传覆盖。"""
    matched = find_files(patterns)
    override_key = f"{upload_key}_override"
    show_upload_key = f"{upload_key}_show_upload"
    upload_path = st.session_state.get(override_key)

    with st.container(border=True):
        st.markdown(f"**{label}**")

        # 下拉选择（若已有上传覆盖则禁用交互但保留展示）
        selected = None
        if matched:
            col_select, col_open = st.columns([8, 1])
            with col_select:
                selected = st.selectbox(
                    label,
                    matched,
                    format_func=os.path.basename,
                    key=f"{upload_key}_select",
                    label_visibility="collapsed",
                    disabled=bool(upload_path),
                )
            with col_open:
                if st.button("📂", key=f"{upload_key}_open", help="打开文件位置"):
                    open_file_location(upload_path or selected)
        else:
            st.caption(f"docs/ 未匹配到 {label}，请直接上传")

        effective = upload_path or selected

        # 上传覆盖状态
        if upload_path:
            st.caption(f"将使用上传文件：{os.path.basename(upload_path)}")
            if st.button("🗑️ 清除", key=f"{upload_key}_clear", help="清除上传，恢复 docs 选择"):
                st.session_state[override_key] = None
                st.rerun()
        else:
            show_upload = st.session_state.get(show_upload_key, False)
            if not show_upload:
                if st.button("⬆️ 上传", key=f"{upload_key}_toggle", help="上传文件覆盖"):
                    st.session_state[show_upload_key] = True
                    st.rerun()
            else:
                uploaded = st.file_uploader(
                    "上传覆盖",
                    type=["xlsx", "csv"],
                    key=f"{upload_key}_upload",
                    label_visibility="collapsed",
                )
                if uploaded:
                    st.session_state[override_key] = save_uploaded_file(uploaded, upload_dir)
                    st.session_state[show_upload_key] = False
                    st.rerun()
                if st.button("取消", key=f"{upload_key}_cancel"):
                    st.session_state[show_upload_key] = False
                    st.rerun()


        return effective


def show_result(result: subprocess.CompletedProcess, title: str = "输出日志") -> None:
    output = (result.stdout or "") + (result.stderr or "")
    if output:
        escaped_lines = []
        for line in output.splitlines():
            stripped = line.lstrip()
            if stripped.startswith(("#", "=", "-", ">")):
                line = "\\" + line
            escaped_lines.append(line)
        body = "  \n".join(escaped_lines)
        st.info(f"**{title}**\n\n{body}")
    if result.returncode == 0:
        st.success("执行成功")
    else:
        st.error(f"执行失败（返回码 {result.returncode}）")


with tab_split:
    st.header("拆分日报")

    upload_dir = Path("runtime/uploads")

    col1, col2, col3 = st.columns(3)
    with col1:
        source = file_selector_card("📊 大日报", ["*大日报*", "*营销*日报*", "*数据源*"], "source", upload_dir)
    with col2:
        template = file_selector_card("📄 小日报模板", ["*模板*"], "template", upload_dir)
    with col3:
        project = file_selector_card("📋 项目清单", ["*项目*", "*清单*"], "project", upload_dir)

    st.divider()
    btn_col, chk_col = st.columns([1, 5])
    with btn_col:
        start_split = st.button("开始拆分", type="primary")
    with chk_col:
        dry_run = st.checkbox("先预检", value=False, key="split_dry_run")

    if start_split:
        if not source or not template or not project:
            st.warning("请选择/上传完整的大日报、模板、项目清单")
        else:
            args = [
                "split_xhs_daily_reports_v6.py",
                "--source", source,
                "--template", template,
                "--output-dir", "拆分结果",
                "--project-file", project,
            ]
            if dry_run:
                args.append("--dry-run")

            with st.spinner("正在拆分..."):
                result = run_script(args)
            show_result(result)


with tab_send:
    st.header("发送邮件")
    st.info("先在 docs/ 邮件配置表.xlsx 维护收件人/抄送人/是否发送")

    top_col1, top_col2 = st.columns([1, 3])
    with top_col1:
        sync_clicked = st.button("同步邮件配置表")
    with top_col2:
        st.caption("从拆分结果自动同步项目，仅需维护收件人/抄送人/是否发送")

    if sync_clicked:
        with st.spinner("正在同步..."):
            result = run_script(["send_xhs_daily_emails.py", "--sync-config"])
        show_result(result, "同步日志")
        st.session_state.editor_key = st.session_state.get("editor_key", 0) + 1

    config_path = Path("docs/邮件配置表.xlsx")
    if config_path.exists():
        try:
            from send_xhs_daily_emails import load_mail_configs, write_simple_xlsx

            configs = load_mail_configs(config_path)
            if configs:
                data = [
                    {
                        "项目名称": c.project,
                        "收件人邮箱": ";".join(c.recipients),
                        "抄送人邮箱": ";".join(c.cc),
                        "邮件标题": c.subject_template or "助推日报-{项目名}-小红书-京东-京汇达-{日期}",
                        "邮件正文": c.body_template or "Dear，附件内容为[{项目名}]日报数据，请查收。",
                        "是否发送": "是" if c.enabled else "否",
                    }
                    for c in configs
                ]
                st.subheader("当前配置表（可直接编辑）")
                editor_key = st.session_state.get("editor_key", 0)
                edited = st.data_editor(
                    data,
                    key=f"mail_config_editor_{editor_key}",
                    use_container_width=True,
                    num_rows="fixed",
                )

                if st.button("保存配置表"):
                    headers = ["项目名称", "收件人邮箱", "抄送人邮箱", "邮件标题", "邮件正文", "是否发送"]
                    try:
                        import pandas as pd
                        records = edited.to_dict("records") if isinstance(edited, pd.DataFrame) else edited
                    except Exception:
                        records = edited
                    rows = [[str(row.get(h, "")) for h in headers] for row in records]
                    write_simple_xlsx(config_path, headers, rows)
                    st.success("配置表已保存，可直接开始发送")
        except Exception as e:
            st.error(f"读取配置表失败：{e}")
    else:
        st.warning("未找到 docs/邮件配置表.xlsx，请先点击「同步邮件配置表」")

    st.divider()
    send_btn_col, send_chk_col = st.columns([1, 5])
    with send_btn_col:
        start_send = st.button("开始发送", type="primary")
    with send_chk_col:
        dry_run_send = st.checkbox("先预检", value=False, key="send_dry_run")

    if start_send:
        args = ["send_xhs_daily_emails.py"]
        if dry_run_send:
            args.append("--dry-run")

        with st.spinner("正在发送..."):
            result = run_script(args)
        show_result(result)
