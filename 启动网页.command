#!/usr/bin/env bash
# 双击启动小红书日报网页工具
cd "$(dirname "$0")"
export STREAMLIT_TELEMETRY_EMAIL=""
export STREAMLIT_BROWSER_GATHER_USAGE_STATS=false
streamlit run app.py --server.maxUploadSize 500
