#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""火种使用事件上报（AllSpark live_tool_usage_event）。

尽力而为：任何失败只记日志，绝不阻断拆分/发送主流程。
配置（.env 或环境变量）：
  XHS_USAGE_EVENT_ENDPOINT         事件接收接口
  XHS_USAGE_EVENT_TOKEN            Bearer token（为空则自动关闭上报）
  XHS_USAGE_EVENT_ENABLED          true/false
  XHS_USAGE_EVENT_TIMEOUT_SECONDS  单次请求超时秒数，默认 2
"""

import getpass
import json
import os
import sys
import uuid
from datetime import datetime
from pathlib import Path
from typing import Optional
from urllib import request as urllib_request

APP_NAME = "xhs-daily-report-splitter"
APP_VERSION = "1.0.0"

DEFAULT_ENDPOINT = "http://114.67.72.156/AllSpark/api/live-tools/events"
ENV_ENDPOINT = "XHS_USAGE_EVENT_ENDPOINT"
ENV_TOKEN = "XHS_USAGE_EVENT_TOKEN"
ENV_ENABLED = "XHS_USAGE_EVENT_ENABLED"
ENV_TIMEOUT = "XHS_USAGE_EVENT_TIMEOUT_SECONDS"

_dotenv_loaded = False


def load_dotenv(path: Path = Path(".env")) -> None:
    """轻量读取 .env 到环境变量（与发送脚本规则一致，重复调用无副作用）。"""
    global _dotenv_loaded
    if _dotenv_loaded:
        return
    _dotenv_loaded = True
    if not path.exists():
        return
    with open(path, "r", encoding="utf-8") as f:
        for line in f:
            line = line.strip()
            if not line or line.startswith("#") or "=" not in line:
                continue
            key, value = line.split("=", 1)
            key = key.strip()
            value = value.strip()
            if len(value) >= 2 and value[0] == value[-1] == '"':
                value = value[1:-1].replace('\\"', '"')
            elif len(value) >= 2 and value[0] == value[-1] == "'":
                value = value[1:-1]
            if key:
                os.environ[key] = value


class UsageReporter:
    """同步发送的使用事件上报器（适配跑完即退的 CLI 进程）。"""

    def __init__(
        self,
        endpoint: str,
        token: str,
        enabled: bool = True,
        timeout_seconds: float = 2.0,
        app_name: str = APP_NAME,
        app_version: str = APP_VERSION,
        user_name: Optional[str] = None,
        session_id: Optional[str] = None,
        id_factory=None,
        now_func=None,
        urlopen=None,
    ):
        self.endpoint = endpoint
        self.token = token
        self.enabled = bool(enabled)
        self.timeout_seconds = timeout_seconds
        self.app_name = app_name
        self.app_version = app_version
        self.user_name = user_name or getpass.getuser()
        self.session_id = session_id or uuid.uuid4().hex
        self.id_factory = id_factory or (lambda: uuid.uuid4().hex)
        self.now_func = now_func or (lambda: datetime.now().astimezone())
        self.urlopen = urlopen or urllib_request.urlopen

    def build_event(
        self,
        tool_code: str,
        action: str,
        task_id: Optional[str] = None,
        item_count: Optional[int] = None,
        success_count: Optional[int] = None,
        fail_count: Optional[int] = None,
        duration_ms: Optional[int] = None,
        status: Optional[str] = None,
        extra: Optional[dict] = None,
    ) -> dict:
        event_time = self.now_func()
        if event_time.tzinfo is None:
            event_time = event_time.astimezone()
        event = {
            "event_id": str(self.id_factory()),
            "event_time": event_time.isoformat(timespec="seconds"),
            "app_name": self.app_name,
            "app_version": self.app_version,
            "tool_code": tool_code,
            "action": action,
            "user_name": self.user_name,
            "session_id": self.session_id,
        }
        optional = {
            "task_id": task_id,
            "item_count": item_count,
            "success_count": success_count,
            "fail_count": fail_count,
            "duration_ms": duration_ms,
            "status": status,
            "extra": extra,
        }
        for key, value in optional.items():
            if value is not None:
                event[key] = value
        return event

    def send_event(self, **kwargs) -> bool:
        """同步发送一个事件；未配置或网络失败时返回 False，不抛异常。"""
        if not self.enabled or not self.endpoint or not self.token:
            return False
        payload = {"events": [self.build_event(**kwargs)]}
        body = json.dumps(payload, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
        request = urllib_request.Request(
            self.endpoint,
            data=body,
            method="POST",
            headers={
                "Content-Type": "application/json",
                "Authorization": "Bearer %s" % self.token,
            },
        )
        try:
            with self.urlopen(request, timeout=self.timeout_seconds) as response:
                response_body = response.read()
        except Exception as exc:
            print(f"[监控] 使用事件上报失败（不影响本次任务）：{exc}", file=sys.stderr)
            return False
        try:
            result = json.loads(response_body.decode("utf-8", "ignore") or "{}")
            data = result.get("data") or {}
            rejected = int(data.get("rejected") or 0)
            if rejected:
                print(f"[监控] {rejected} 条使用事件被服务端拒绝。", file=sys.stderr)
                return False
        except Exception:
            pass
        return True


def create_usage_reporter() -> UsageReporter:
    load_dotenv()
    enabled = os.environ.get(ENV_ENABLED, "true").strip().lower() in {"1", "true", "yes"}
    try:
        timeout = float(os.environ.get(ENV_TIMEOUT, "2.0"))
    except ValueError:
        timeout = 2.0
    return UsageReporter(
        endpoint=os.environ.get(ENV_ENDPOINT, DEFAULT_ENDPOINT).strip(),
        token=os.environ.get(ENV_TOKEN, "").strip(),
        enabled=enabled,
        timeout_seconds=timeout,
    )
