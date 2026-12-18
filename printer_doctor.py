#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
打印机诊断助手 (Printer Doctor)
================================
把 Windows 打印机"连上了但不打印"的排查流程固化成工具：
  1. 打印后台服务 (Spooler) 状态
  2. 打印机清单 / 驱动 / 端口 / 默认打印机
  3. 打印队列：卡死任务识别 (Paused / Retained / Error ...)
  4. 端口与网络：ping、9100/80/443/515/631 端口、设备 Web 识别
  5. 设备状态：HP LEDM ProductStatusDyn.xml（就绪 / 等待纸张 / 缺粉 ...）
  6. 纸张配置：驱动默认纸张 vs 用户级 DevMode vs 系统默认 DevMode 一致性
  7. 历史错误：PrintService/Admin 事件日志（14007 / 2 等常见错误码解读）
  8. 修复动作：清空队列 / 默认纸张改 A4 / 打印测试页 / 打印指定 Word 文档

用法：
  python printer_doctor.py                 # 启动本地 Web 界面并打开浏览器
  python printer_doctor.py --cli           # 命令行诊断并输出文本报告
  python printer_doctor.py --cli --printer "HP LaserJet MFP M227fdn"
  python printer_doctor.py --port 8765
"""
import argparse
import base64
import json
import os
import re
import socket
import subprocess
import sys
import tempfile
import threading
import time
import urllib.request
import webbrowser
import xml.etree.ElementTree as ET
from datetime import datetime, timedelta
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import urlparse, parse_qs

APP_NAME = "打印机诊断助手"
VERSION = "1.0"
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
BACKUP_DIR = os.path.join(BASE_DIR, "backups")
DEFAULT_PORT = 8765

PAPER_NAMES = {
    1: "Letter", 2: "Letter Small", 3: "Tabloid", 4: "Ledger", 5: "Legal",
    6: "Statement", 7: "Executive", 8: "A3", 9: "A4", 10: "A4 Small",
    11: "A5", 12: "B4 (JIS)", 13: "B5 (JIS)", 14: "Folio", 15: "Quarto",
    16: "10x14", 17: "11x17", 18: "Note", 27: "Envelope DL", 28: "Envelope C5",
}

# 设备状态分类 -> (级别, 中文说明, 建议)
DEVICE_STATE_MAP = {
    "ready": ("ok", "就绪", ""),
    "processing": ("info", "正在打印", "打印机正在处理任务，稍候即可。"),
    "mediaPrompt": ("error", "等待纸张 / 介质提示",
                    "打印机面板在等人工确认：到打印机旁按【OK】用现有纸张继续，或按【取消】放弃该任务；"
                    "根因通常是任务请求的纸张(如 Letter)与纸盒实际纸张(如 A4)不一致，需把驱动默认纸张改成 A4。"),
    "cartridgeVeryLow": ("warn", "黑色碳粉余量极低", "尽快更换硒鼓/碳粉盒，否则可能出现字迹变淡。"),
    "cartridgeLow": ("warn", "碳粉余量低", "准备更换硒鼓/碳粉盒。"),
    "cartridgeOut": ("error", "碳粉耗尽", "更换硒鼓/碳粉盒后再打印。"),
    "jam": ("error", "卡纸", "打开前盖/后盖取出卡纸，重新合上盖板。"),
    "paperJam": ("error", "卡纸", "打开前盖/后盖取出卡纸，重新合上盖板。"),
    "doorOpen": ("error", "盖板未关", "检查并关好前盖/后盖/硒鼓舱门。"),
    "mediaEmpty": ("error", "纸盒缺纸", "往纸盒 1 放入 A4 纸。"),
    "sleep": ("info", "休眠", "打印机处于休眠，发送打印任务会自动唤醒。"),
    "off": ("error", "已关机/离线", "检查打印机电源与网络。"),
    "error": ("error", "设备报错", "查看打印机面板提示信息。"),
}


# ----------------------------------------------------------------------------
# PowerShell 执行封装
# ----------------------------------------------------------------------------
def psq(s):
    """PowerShell 单引号字符串转义"""
    return str(s).replace("'", "''")


def run_ps(cmd, timeout=45):
    full = ("[Console]::OutputEncoding=[System.Text.Encoding]::UTF8; "
            "$ProgressPreference='SilentlyContinue'; $ErrorActionPreference='SilentlyContinue'; " + cmd)
    try:
        r = subprocess.run(["powershell.exe", "-NoProfile", "-NonInteractive", "-Command", full],
                           capture_output=True, timeout=timeout)
        out = r.stdout.decode("utf-8", "replace").strip()
        err = r.stderr.decode("utf-8", "replace").strip()
        return out, err
    except subprocess.TimeoutExpired:
        return "", "PowerShell 执行超时"
    except Exception as e:
        return "", str(e)


def ps_json(cmd, timeout=45):
    out, err = run_ps(cmd, timeout)
    if not out:
        return None
    try:
        return json.loads(out)
    except Exception:
        for line in reversed(out.splitlines()):
            line = line.strip()
            if line.startswith("{") or line.startswith("["):
                try:
                    return json.loads(line)
                except Exception:
                    pass
        return None


def as_list(v):
    if v is None:
        return []
    if isinstance(v, list):
        return v
    return [v]


# ----------------------------------------------------------------------------
# 网络探测
# ----------------------------------------------------------------------------
def tcp_open(host, port, timeout=1.5):
    try:
        with socket.create_connection((host, port), timeout=timeout):
            return True
    except Exception:
        return False


def ping(host, count=2, wait_ms=1500):
    try:
        r = subprocess.run(["ping", "-n", str(count), "-w", str(wait_ms), host],
                           capture_output=True, timeout=10)
        return r.returncode == 0
    except Exception:
        return False


def http_get(url, timeout=6):
    req = urllib.request.Request(url, headers={"User-Agent": "PrinterDoctor/1.0"})
    try:
        with urllib.request.urlopen(req, timeout=timeout) as r:
            return r.status, dict(r.headers), r.read(131072)
    except Exception:
        return None


def parse_ledm_status(host, timeout=6):
    """读取 HP LEDM 设备状态。返回 dict 或 None"""
    res = http_get("http://%s/DevMgmt/ProductStatusDyn.xml" % host, timeout)
    if not res:
        return None
    body = res[2].decode("utf-8", "replace")
    try:
        root = ET.fromstring(body)
    except Exception:
        return None
    status = None
    strings = []
    alerts = []
    for el in root.iter():
        tag = el.tag.split("}")[-1]
        txt = (el.text or "").strip()
        if not txt:
            continue
        if tag == "StatusCategory":
            status = txt
        elif tag == "LocString":
            if txt not in strings:
                strings.append(txt)
        elif tag == "ProductStatusAlertID":
            if txt not in alerts:
                alerts.append(txt)
    return {"status": status or "unknown", "strings": strings, "alerts": alerts}


def probe_ews_identity(host, timeout=5):
    """尝试通过 HTTP 响应头/标题识别设备"""
    res = http_get("http://%s/" % host, timeout)
    if not res:
        return None
    headers = res[1]
    body = res[2].decode("utf-8", "replace")
    title = ""
    m = re.search(r"<title[^>]*>(.*?)</title>", body, re.I | re.S)
    if m:
        title = re.sub(r"\s+", " ", m.group(1)).strip()[:80]
    return {"server": headers.get("Server", ""), "title": title}


# ----------------------------------------------------------------------------
# 基础查询
# ----------------------------------------------------------------------------
def list_printers():
    cmd = ("$def = (Get-CimInstance Win32_Printer | Where-Object { $_.Default -eq $true } | Select-Object -First 1).Name; "
           "ConvertTo-Json -Compress -InputObject @(Get-Printer | ForEach-Object { [pscustomobject]@{ "
           "Name=$_.Name; DriverName=$_.DriverName; PortName=$_.PortName; "
           "PrinterStatus=[string]$_.PrinterStatus; JobCount=$_.JobCount; IsDefault=($_.Name -eq $def) } })")
    return as_list(ps_json(cmd))


def pick_default_printer(printers):
    for p in printers:
        if p.get("IsDefault"):
            return p.get("Name")
    return printers[0].get("Name") if printers else None


def get_printer_info(name):
    cmd = ("$def = (Get-CimInstance Win32_Printer | Where-Object { $_.Default -eq $true } | Select-Object -First 1).Name; "
           "Get-Printer -Name '%s' | ForEach-Object { [pscustomobject]@{ Name=$_.Name; DriverName=$_.DriverName; "
           "PortName=$_.PortName; PrinterStatus=[string]$_.PrinterStatus; JobCount=$_.JobCount; "
           "IsDefault=($_.Name -eq $def) } } | ConvertTo-Json -Compress" % psq(name))
    d = ps_json(cmd)
    return d if isinstance(d, dict) else None


def get_jobs(name):
    cmd = ("ConvertTo-Json -Compress -InputObject @(Get-PrintJob -PrinterName '%s' -ErrorAction SilentlyContinue | "
           "ForEach-Object { [pscustomobject]@{ Id=$_.Id; JobStatus=($_.JobStatus -join ', '); Size=$_.Size; "
           "PagesPrinted=$_.PagesPrinted; TotalPages=$_.TotalPages; DocumentName=$_.DocumentName; "
           "Submitted=$_.SubmittedTime.ToString('MM-dd HH:mm:ss') } })" % psq(name))
    return as_list(ps_json(cmd))


def get_port(port_name):
    d = ps_json("$p = Get-PrinterPort -Name '%s'; if($p){ [pscustomobject]@{ Name=$p.Name; "
                "PrinterHostAddress=$p.PrinterHostAddress; PortNumber=$p.PortNumber; Protocol=[string]$p.Protocol; "
                "PortMonitor=$p.PortMonitor } | ConvertTo-Json -Compress }" % psq(port_name))
    return d if isinstance(d, dict) else None


def get_print_config(name):
    d = ps_json("$c = Get-PrintConfiguration -PrinterName '%s'; if($c){ [pscustomobject]@{ "
                "PaperSize=[string]$c.PaperSize; DuplexingMode=[string]$c.DuplexingMode; Color=$c.Color } | ConvertTo-Json -Compress }"
                % psq(name))
    return d if isinstance(d, dict) else None


def read_hkcu_devmode(name):
    """返回 (value_name, bytes) 或 (None, None)"""
    cmd = ("$props = (Get-ItemProperty 'HKCU:\\Printers\\DevModePerUser' -ErrorAction SilentlyContinue).PSObject.Properties; "
           "if(-not $props){ 'NONE'; exit }; "
           "$v = $props | Where-Object { $_.Name -eq '%s' } | Select-Object -First 1; "
           "if(-not $v){ $v = $props | Where-Object { $_.Name -like '*%s*' } | Select-Object -First 1 }; "
           "if($v){ \"$($v.Name)|$([Convert]::ToBase64String([byte[]]$v.Value))\" } else { 'NONE' }"
           % (psq(name), psq(name)))
    out, _ = run_ps(cmd)
    if not out or out == "NONE" or "|" not in out:
        return None, None
    vname, b64 = out.split("|", 1)
    try:
        return vname, base64.b64decode(b64)
    except Exception:
        return None, None


def read_hklm_devmode(name):
    cmd = ("$dm = (Get-ItemProperty 'HKLM:\\SYSTEM\\CurrentControlSet\\Control\\Print\\Printers\\%s' "
           "-ErrorAction SilentlyContinue).'Default DevMode'; "
           "if($dm){ [Convert]::ToBase64String([byte[]]$dm) } else { 'NONE' }" % psq(name))
    out, _ = run_ps(cmd)
    if not out or out == "NONE":
        return None
    try:
        return base64.b64decode(out)
    except Exception:
        return None


def devmode_paper(b):
    """从 DEVMODE 二进制解析 (paperCode, paperLength, paperWidth)"""
    if not b or len(b) < 86:
        return None
    try:
        return (int.from_bytes(b[78:80], "little", signed=True),
                int.from_bytes(b[80:82], "little", signed=True),
                int.from_bytes(b[82:84], "little", signed=True))
    except Exception:
        return None


def paper_label(code):
    return PAPER_NAMES.get(code, "未知(%s)" % code)


# ----------------------------------------------------------------------------
# 诊断主流程
# ----------------------------------------------------------------------------
def diagnose(printer=None):
    checks = []

    def add(cid, title, status, detail, hint=""):
        checks.append({"id": cid, "title": title, "status": status,
                       "detail": detail, "hint": hint})

    # ---- 1. Spooler ----
    sp = ps_json("$s=Get-Service Spooler; [pscustomobject]@{Status=[string]$s.Status; StartType=[string]$s.StartType} | ConvertTo-Json -Compress")
    if sp and str(sp.get("Status")) == "Running":
        add("spooler", "打印后台服务 (Spooler)", "ok",
            "服务运行中 (启动类型: %s)" % sp.get("StartType"))
    else:
        st = sp.get("Status") if sp else "未知"
        add("spooler", "打印后台服务 (Spooler)", "error",
            "服务状态: %s" % st,
            "在「服务」里启动 Print Spooler，或以管理员身份运行本工具点击「重启 Spooler」。")

    # ---- 2. 打印机清单 ----
    printers = list_printers()
    names = [p.get("Name") for p in printers]
    if not printer:
        printer = pick_default_printer(printers)
    if not printer or printer not in names:
        add("printer", "目标打印机", "error",
            "未找到打印机: %s" % printer,
            "请检查打印机是否已添加；可用打印机: %s" % "、".join([n for n in names if n]))
        return {"printer": printer, "checks": checks, "generated": datetime.now().strftime("%Y-%m-%d %H:%M:%S")}

    info = get_printer_info(printer) or {}
    add("printer", "目标打印机", "ok" if info.get("PrinterStatus") == "Normal" else "warn",
        "名称: %s\n驱动: %s\n端口: %s\n状态: %s%s" % (
            printer, info.get("DriverName", "?"), info.get("PortName", "?"),
            info.get("PrinterStatus", "?"), "  (默认打印机)" if info.get("IsDefault") else ""),
        "" if info.get("PrinterStatus") == "Normal" else "打印机状态非 Normal，结合下方设备状态进一步判断。")

    # ---- 3. 打印队列 ----
    jobs = get_jobs(printer)
    if not jobs:
        add("queue", "打印队列", "ok", "队列为空，无滞留任务。")
    else:
        stuck = []
        for j in jobs:
            js = str(j.get("JobStatus", ""))
            bad = any(k in js for k in ("Paused", "Error", "Blocked", "UserIntervention", "PaperOut", "Offline", "Deleting"))
            retained_stuck = ("Retained" in js) and int(j.get("PagesPrinted") or 0) == 0 and int(j.get("Size") or 0) == 0
            if bad or retained_stuck:
                stuck.append(j)
        lines = ["共 %d 个任务:" % len(jobs)]
        for j in jobs:
            lines.append("  #%s [%s] 大小=%s 已打=%s/%s 页  %s  (%s)" % (
                j.get("Id"), j.get("JobStatus"), j.get("Size"), j.get("PagesPrinted"),
                j.get("TotalPages"), str(j.get("DocumentName", ""))[:40], j.get("Submitted")))
        if stuck:
            add("queue", "打印队列", "error", "\n".join(lines),
                "检测到 %d 个疑似卡死任务(暂停/保留/错误/0 字节 0 页)。点击「清空队列」删除后重打；"
                "若任务卡在打印机内部而非 Windows 队列，需到打印机面板按【取消】或断电重启。" % len(stuck))
        else:
            add("queue", "打印队列", "info", "\n".join(lines), "队列有任务正在处理，稍候观察是否出队。")

    # ---- 4. 端口与网络 ----
    host = None
    port_name = info.get("PortName", "")
    port = get_port(port_name) if port_name else None
    if port:
        host = port.get("PrinterHostAddress") or None
    if host:
        reachable = ping(host)
        ports = {p: tcp_open(host, p) for p in (9100, 80, 443, 515, 631)}
        open_ports = [str(p) for p, ok in ports.items() if ok]
        detail = ["端口: %s (%s)  主机: %s  端口号: %s" % (port_name, port.get("Protocol", "?"), host, port.get("PortNumber", "?")),
                  "ping: %s" % ("通" if reachable else "不通"),
                  "开放端口: %s" % (", ".join(open_ports) if open_ports else "无")]
        ews = probe_ews_identity(host)
        if ews:
            detail.append("Web 识别: %s %s" % (ews.get("server", ""), ews.get("title", "")))
        if reachable and ports.get(9100):
            add("network", "端口与网络", "ok", "\n".join(detail))
        elif reachable:
            add("network", "端口与网络", "error", "\n".join(detail),
                "主机能 ping 通但 9100 打印端口未开放：检查打印机网络/端口配置，或在打印机上重新启用网络。")
        else:
            add("network", "端口与网络", "error", "\n".join(detail),
                "打印机 IP 不通：打印机可能关机/休眠/掉线，或 IP 变了（DHCP 重新分配）。检查打印机 IP 并更新端口。")
    else:
        add("network", "端口与网络", "info",
            "端口: %s（非 TCP/IP 主机端口，跳过网络探测）" % (port_name or "?"))

    # ---- 5. 设备状态 (HP LEDM) ----
    if host:
        st = parse_ledm_status(host)
        if st:
            cat = st.get("status", "unknown")
            lvl, zh, hint = DEVICE_STATE_MAP.get(cat, ("info", cat, ""))
            detail = ["状态分类: %s (%s)" % (cat, zh)]
            if st.get("strings"):
                detail.append("设备提示: " + " | ".join(st["strings"][:6]))
            if st.get("alerts"):
                detail.append("告警: " + ", ".join(st["alerts"]))
            add("device", "设备状态 (HP Web 状态页)", lvl, "\n".join(detail), hint)
        else:
            add("device", "设备状态 (HP Web 状态页)", "warn",
                "无法读取 http://%s/DevMgmt/ProductStatusDyn.xml（无响应或超时）" % host,
                "常见于打印机停在面板提示(等待纸张/缺纸)导致 Web 服务卡顿、休眠，或非 HP 设备。"
                "到打印机面板查看显示内容，或按【OK】/【取消】解除提示后再刷新诊断。")
    else:
        add("device", "设备状态 (HP Web 状态页)", "info", "非 TCP/IP 端口打印机，跳过。")

    # ---- 6. 纸张配置一致性 ----
    cfg = get_print_config(printer) or {}
    cfg_paper = cfg.get("PaperSize")
    ud_name, ud_bytes = read_hkcu_devmode(printer)
    ld_bytes = read_hklm_devmode(printer)
    ud_paper = devmode_paper(ud_bytes)
    ld_paper = devmode_paper(ld_bytes)
    lines = []
    lines.append("驱动默认纸张 (PrintConfiguration): %s" % cfg_paper)
    if ud_paper:
        lines.append("用户级 DevMode (HKCU\\Printers\\DevModePerUser): %s  [%d×%d]" % (
            paper_label(ud_paper[0]), ud_paper[2], ud_paper[1]))
    else:
        lines.append("用户级 DevMode: 无（使用系统默认）")
    if ld_paper:
        lines.append("系统默认 DevMode (HKLM Default DevMode): %s" % paper_label(ld_paper[0]))
    else:
        lines.append("系统默认 DevMode: 无")
    mismatch = False
    if ud_paper and cfg_paper and paper_label(ud_paper[0]) != str(cfg_paper):
        mismatch = True
    if ld_paper and cfg_paper and paper_label(ld_paper[0]) != str(cfg_paper):
        mismatch = True
    if mismatch:
        add("paper", "纸张配置一致性", "error", "\n".join(lines),
            "驱动默认纸张与 DevMode 里的纸张代码不一致！Word/WPS 打印会按旧 DevMode(如 Letter) 请求纸张，"
            "打印机纸盒里却是 A4，于是停在「将介质装入纸盒 1: Letter」提示。"
            "点击「默认纸张改 A4」一键修正（自动备份原 DevMode）。")
    elif cfg_paper and str(cfg_paper) != "A4":
        add("paper", "纸张配置一致性", "warn", "\n".join(lines),
            "驱动默认纸张不是 A4(%s)，若纸盒装的是 A4 会触发等待纸张提示。建议点击「默认纸张改 A4」。" % cfg_paper)
    else:
        add("paper", "纸张配置一致性", "ok", "\n".join(lines))

    # ---- 7. 历史错误日志 ----
    ev_cmd = ("ConvertTo-Json -Compress -InputObject @(Get-WinEvent -LogName 'Microsoft-Windows-PrintService/Admin' "
              "-MaxEvents 12 -ErrorAction SilentlyContinue | ForEach-Object { [pscustomobject]@{ "
              "Time=$_.TimeCreated.ToString('yyyy-MM-dd HH:mm'); Level=[string]$_.LevelDisplayName; "
              "Msg=($_.Message -replace '\\s+',' ') } })")
    events = as_list(ps_json(ev_cmd))
    cutoff = datetime.now() - timedelta(days=14)
    recent_err = []
    for e in events:
        lvl = str(e.get("Level", ""))
        msg = str(e.get("Msg", ""))
        try:
            t = datetime.strptime(str(e.get("Time", ""))[:16], "%Y-%m-%d %H:%M")
        except Exception:
            t = None
        if ("错误" in lvl or "Error" in lvl or "警告" in lvl) and (t is None or t >= cutoff):
            recent_err.append((t, msg))
    if recent_err:
        lines = []
        for t, msg in recent_err[:3]:
            lines.append("%s  %s" % (t.strftime("%m-%d %H:%M") if t else "?", msg[:160]))
        hint = ""
        joined = " ".join(m for _, m in recent_err)
        if "14007" in joined:
            hint += "错误 14007 = 打印处理器在激活上下文中找不到查找密钥，常见于 HP V4 驱动打印管线异常/队列状态错乱；" \
                    "先清空队列重打，仍复现则重装官方驱动。 "
        if "错误代码: 2" in joined or "错误代码:2" in joined:
            hint += "错误 2 = 找不到指定文件，多为 0 字节空任务/应用渲染失败，清空队列后重新打印即可。 "
        if any(printer and printer in m for _, m in recent_err):
            hint += "部分错误与当前打印机相关，重点排查队列/驱动。"
        add("events", "历史打印错误 (近 14 天)", "warn", "\n".join(lines), hint.strip())
    else:
        add("events", "历史打印错误 (近 14 天)", "ok", "近 14 天无打印错误事件。")

    return {"printer": printer, "checks": checks,
            "generated": datetime.now().strftime("%Y-%m-%d %H:%M:%S")}


# ----------------------------------------------------------------------------
# 修复动作
# ----------------------------------------------------------------------------
def action_clear_queue(printer):
    cmd = ("$jobs = @(Get-PrintJob -PrinterName '%s' -ErrorAction SilentlyContinue); $n = $jobs.Count; "
           "$jobs | ForEach-Object { Remove-PrintJob -PrinterName '%s' -ID $_.Id -ErrorAction SilentlyContinue }; "
           "Start-Sleep -Milliseconds 900; "
           "$left = @(Get-PrintJob -PrinterName '%s' -ErrorAction SilentlyContinue).Count; \"$n|$left\""
           % (psq(printer), psq(printer), psq(printer)))
    out, err = run_ps(cmd)
    try:
        n, left = [int(x) for x in out.strip().split("|")[:2]]
    except Exception:
        return {"ok": False, "message": "清空队列失败: %s" % (out or err)}
    if left > 0:
        return {"ok": False, "message": "已取消 %d 个任务，但仍有 %d 个任务残留（可能处于待删除/卡死状态），建议重启 Spooler 或稍后重试。" % (n, left)}
    return {"ok": True, "message": "已取消 %d 个队列任务，当前队列为空。" % n}


def action_set_a4(printer):
    msgs = []
    ok_all = True
    out, err = run_ps("Set-PrintConfiguration -PrinterName '%s' -PaperSize A4 -ErrorAction Stop; "
                      "[string](Get-PrintConfiguration -PrinterName '%s').PaperSize" % (psq(printer), psq(printer)))
    if out.strip().endswith("A4") or out.strip() == "A4":
        msgs.append("驱动默认纸张已设为 A4")
    else:
        ok_all = False
        msgs.append("设置驱动默认纸张失败: %s" % (out or err))

    vname, b = read_hkcu_devmode(printer)
    if b is not None:
        p = devmode_paper(b)
        if p and p[0] == 9 and p[1] == 2970 and p[2] == 2100:
            msgs.append("用户级 DevMode 已是 A4，无需修改")
        else:
            os.makedirs(BACKUP_DIR, exist_ok=True)
            ts = datetime.now().strftime("%Y%m%d_%H%M%S")
            bak = os.path.join(BACKUP_DIR, "devmode_%s.bin" % ts)
            with open(bak, "wb") as f:
                f.write(b)
            nb = bytearray(b)
            nb[78:80] = int(9).to_bytes(2, "little", signed=True)
            nb[80:82] = int(2970).to_bytes(2, "little", signed=True)
            nb[82:84] = int(2100).to_bytes(2, "little", signed=True)
            cmd = ("$b=[Convert]::FromBase64String('%s'); Set-ItemProperty -Path 'HKCU:\\Printers\\DevModePerUser' "
                   "-Name '%s' -Value $b -Type Binary; 'OK'" % (base64.b64encode(bytes(nb)).decode(), psq(vname)))
            out2, err2 = run_ps(cmd)
            if out2.strip() == "OK":
                msgs.append("用户级 DevMode 已修正为 A4（原值备份: %s）" % os.path.basename(bak))
            else:
                ok_all = False
                msgs.append("修正用户级 DevMode 失败: %s" % (out2 or err2))
    else:
        msgs.append("未找到用户级 DevMode（无需修正）")

    return {"ok": ok_all, "message": "；".join(msgs)}


def action_restart_spooler():
    out, err = run_ps("try { Restart-Service Spooler -Force -ErrorAction Stop; 'OK' } catch { 'ERR:' + $_.Exception.Message }")
    if out.strip() == "OK":
        return {"ok": True, "message": "打印后台服务已重启。"}
    return {"ok": False, "message": "重启 Spooler 失败（通常需要管理员权限）: %s" % (out or err)}


def action_test_print(printer):
    f = os.path.join(tempfile.gettempdir(), "printer_doctor_test_%d.txt" % int(time.time()))
    with open(f, "w", encoding="ascii", errors="ignore") as fh:
        fh.write("Printer Doctor test page\n%s\n" % datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
    cmd = "Get-Content -LiteralPath '%s' | Out-Printer -Name '%s'" % (psq(f), psq(printer))
    out, err = run_ps(cmd)
    if err and "Out-Printer" in err:
        return {"ok": False, "message": "测试页提交失败: %s" % err[:200]}
    time.sleep(3)
    jobs = get_jobs(printer)
    host = None
    info = get_printer_info(printer) or {}
    port = get_port(info.get("PortName", "")) if info.get("PortName") else None
    if port:
        host = port.get("PrinterHostAddress")
    st = parse_ledm_status(host) if host else None
    parts = ["测试页已提交到「%s」" % printer]
    parts.append("队列剩余任务: %d" % len(jobs))
    if st:
        cat = st.get("status")
        parts.append("打印机状态: %s (%s)" % (cat, DEVICE_STATE_MAP.get(cat, ("", cat, ""))[1]))
        if cat == "mediaPrompt":
            return {"ok": False, "message": "；".join(parts) + "。打印机停在等待纸张提示，请到面板按【OK】或先执行「默认纸张改 A4」。", "status": st}
    return {"ok": True, "message": "；".join(parts) + "。请确认打印机是否出纸。"}


def action_print_doc(printer, path):
    path = (path or "").strip().strip('"')
    if not path or not os.path.isfile(path):
        return {"ok": False, "message": "文件不存在: %s" % path}
    script = (
        "$word=$null; $doc=$null; "
        "try { "
        "$word = New-Object -ComObject Word.Application; $word.Visible=$false; $word.DisplayAlerts=0; "
        "$word.ActivePrinter = '%s'; "
        "$doc = $word.Documents.Open('%s', $false, $true); "
        "$doc.PrintOut(); 'SUBMITTED' "
        "} catch { 'ERROR:' + $_.Exception.Message } "
        "finally { if($doc){ try { $doc.Close(0) } catch {} }; if($word){ try { $word.Quit() } catch {} } }"
        % (psq(printer), psq(path)))
    out, err = run_ps(script, timeout=120)
    if "SUBMITTED" in out:
        return {"ok": True, "message": "已通过 Word 提交打印: %s。请稍候查看打印机是否出纸（可点「重新诊断」确认设备状态）。" % os.path.basename(path)}
    return {"ok": False, "message": "Word 打印失败: %s" % (out or err)[:300]}


# ----------------------------------------------------------------------------
# Web 服务
# ----------------------------------------------------------------------------
INDEX_HTML = r"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>打印机诊断助手</title>
<style>
  :root{
    --bg:#eef2f7; --card:#ffffff; --text:#1c2430; --muted:#66748a; --line:#e2e8f0;
    --ok:#0f9d58; --warn:#c77700; --err:#d93025; --info:#1a73e8; --primary:#2563eb;
  }
  *{box-sizing:border-box}
  body{margin:0;background:var(--bg);color:var(--text);font:14px/1.6 "Segoe UI","Microsoft YaHei",system-ui,sans-serif}
  .wrap{max-width:1100px;margin:0 auto;padding:24px 16px 60px}
  header{display:flex;align-items:center;justify-content:space-between;gap:12px;flex-wrap:wrap;margin-bottom:16px}
  h1{font-size:22px;margin:0}
  .sub{color:var(--muted);font-size:12px;margin-top:2px}
  .panel{background:var(--card);border:1px solid var(--line);border-radius:12px;padding:16px;margin-bottom:14px;box-shadow:0 1px 2px rgba(16,24,40,.04)}
  .row{display:flex;gap:10px;align-items:center;flex-wrap:wrap}
  select,input[type=text]{height:36px;border:1px solid var(--line);border-radius:8px;padding:0 10px;font-size:14px;background:#fff;color:var(--text);outline:none}
  select{min-width:260px}
  input[type=text]{flex:1;min-width:260px}
  button{height:36px;border-radius:8px;border:1px solid var(--line);background:#fff;color:var(--text);padding:0 14px;font-size:14px;cursor:pointer;transition:.15s}
  button:hover{border-color:#c3cede;background:#f8fafc}
  button.primary{background:var(--primary);border-color:var(--primary);color:#fff}
  button.primary:hover{background:#1d4ed8}
  button.danger{color:var(--err);border-color:#f3c1bc}
  button.danger:hover{background:#fef2f2}
  button:disabled{opacity:.55;cursor:not-allowed}
  .actions{margin-top:12px;padding-top:12px;border-top:1px dashed var(--line);gap:8px}
  .label{color:var(--muted);font-size:12px;margin-right:2px}
  .summary{display:flex;align-items:center;gap:10px;padding:12px 16px;border-radius:10px;margin-bottom:14px;font-weight:600}
  .summary.ok{background:#e9f7ef;color:#0b6b3d;border:1px solid #bfe8d2}
  .summary.warn{background:#fff7e6;color:#8a5300;border:1px solid #f5deb0}
  .summary.err{background:#fdecea;color:#a50e0e;border:1px solid #f6c7c3}
  .summary.info{background:#e8f0fe;color:#174ea6;border:1px solid #c6dafc}
  .grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(320px,1fr));gap:14px}
  .card{background:var(--card);border:1px solid var(--line);border-radius:12px;padding:14px 16px;box-shadow:0 1px 2px rgba(16,24,40,.04);border-left-width:4px}
  .card.ok{border-left-color:var(--ok)}
  .card.warn{border-left-color:var(--warn)}
  .card.error{border-left-color:var(--err)}
  .card.info{border-left-color:var(--info)}
  .card h3{margin:0;font-size:15px;display:flex;align-items:center;gap:8px}
  .badge{margin-left:auto;font-size:12px;padding:1px 8px;border-radius:999px;font-weight:600;white-space:nowrap}
  .badge.ok{background:#e9f7ef;color:var(--ok)} .badge.warn{background:#fff4e0;color:var(--warn)}
  .badge.error{background:#fdecea;color:var(--err)} .badge.info{background:#e8f0fe;color:var(--info)}
  .detail{white-space:pre-wrap;word-break:break-all;margin-top:8px;color:#334155;font-size:13px}
  .hint{margin-top:10px;background:#f8fafc;border:1px dashed var(--line);border-radius:8px;padding:8px 10px;font-size:12.5px;color:#475569}
  .hint b{color:var(--warn)}
  #log{font:12px/1.6 Consolas,monospace;white-space:pre-wrap;max-height:180px;overflow:auto;color:#334155;margin-top:8px}
  .toast{position:fixed;right:20px;bottom:20px;max-width:420px;background:#111827;color:#fff;padding:12px 16px;border-radius:10px;font-size:13px;box-shadow:0 8px 24px rgba(0,0,0,.25);opacity:0;transform:translateY(10px);transition:.2s;z-index:99}
  .toast.show{opacity:1;transform:none}
  .toast.bad{background:#991b1b}
  .footer{color:var(--muted);font-size:12px;text-align:center;margin-top:24px}
</style>
</head>
<body>
<div class="wrap">
  <header>
    <div>
      <h1>🖨️ 打印机诊断助手</h1>
      <div class="sub">连上了却不打印？按昨天的排查链路：队列 → 端口网络 → 设备状态 → 纸张配置 → 事件日志 → 修复</div>
    </div>
    <div class="sub">v1.0 · 本地运行</div>
  </header>

  <div class="panel">
    <div class="row">
      <span class="label">目标打印机</span>
      <select id="printer"></select>
      <button class="primary" id="btnDiag" onclick="diagnose()">开始诊断</button>
      <button onclick="exportReport()">导出报告</button>
    </div>
    <div class="row actions">
      <span class="label">修复动作</span>
      <button class="danger" onclick="doAction('clear_queue')">清空队列</button>
      <button onclick="doAction('set_a4')">默认纸张改 A4</button>
      <button onclick="doAction('test_print')">打印测试页</button>
      <button onclick="doAction('restart_spooler')">重启 Spooler</button>
    </div>
    <div class="row" style="margin-top:10px">
      <span class="label">打印文档</span>
      <input type="text" id="docPath" placeholder="D:\路径\xxx.doc（用 Word 打开并打印到目标打印机）">
      <button onclick="doAction('print_doc')">打印该文档</button>
    </div>
  </div>

  <div id="summary" class="summary info" style="display:none"></div>
  <div id="cards" class="grid"></div>

  <div class="panel" style="margin-top:14px">
    <div style="font-weight:600;font-size:13px">操作日志</div>
    <div id="log">（尚未操作）</div>
  </div>
  <div class="footer">Printer Doctor · 诊断只读，修复动作（清空队列 / 改 A4 / 重启 Spooler / 打印）需你手动点击触发</div>
</div>
<div id="toast" class="toast"></div>

<script>
const STATUS_ICON = {ok:'✅', warn:'⚠️', error:'❌', info:'ℹ️'};
const STATUS_TEXT = {ok:'通过', warn:'注意', error:'异常', info:'信息'};
let lastData = null;

function log(msg){
  const el = document.getElementById('log');
  const t = new Date().toLocaleTimeString('zh-CN', {hour12:false});
  el.textContent = (el.textContent === '（尚未操作）' ? '' : el.textContent) + `[${t}] ${msg}\n`;
  el.scrollTop = el.scrollHeight;
}
function toast(msg, bad){
  const el = document.getElementById('toast');
  el.textContent = msg; el.className = 'toast show' + (bad ? ' bad' : '');
  clearTimeout(el._t); el._t = setTimeout(()=> el.className = 'toast', 5000);
}
async function api(path, opts){
  const r = await fetch(path, opts);
  return await r.json();
}
async function loadPrinters(){
  try{
    const d = await api('/api/printers');
    const sel = document.getElementById('printer');
    sel.innerHTML = '';
    (d.printers || []).forEach(p => {
      const o = document.createElement('option');
      o.value = p.Name;
      o.textContent = p.Name + (p.IsDefault ? '（默认）' : '');
      sel.appendChild(o);
    });
    if(d.default) sel.value = d.default;
  }catch(e){ toast('读取打印机列表失败: ' + e, true); }
}
async function diagnose(){
  const btn = document.getElementById('btnDiag');
  btn.disabled = true; btn.textContent = '诊断中…';
  try{
    const p = document.getElementById('printer').value;
    log('开始诊断: ' + p);
    const d = await api('/api/diagnose?printer=' + encodeURIComponent(p));
    lastData = d; render(d);
    log('诊断完成');
  }catch(e){ toast('诊断失败: ' + e, true); log('诊断失败: ' + e); }
  finally{ btn.disabled = false; btn.textContent = '开始诊断'; }
}
function render(d){
  const cards = document.getElementById('cards');
  cards.innerHTML = '';
  const sum = document.getElementById('summary');
  let errs = 0, warns = 0;
  (d.checks || []).forEach(c => { if(c.status === 'error') errs++; if(c.status === 'warn') warns++; });

  sum.style.display = 'flex';
  if(errs > 0){ sum.className = 'summary err'; sum.textContent = `❌ 发现 ${errs} 项异常${warns ? '、' + warns + ' 项注意' : ''} —— 按下方红色卡片提示处理`; }
  else if(warns > 0){ sum.className = 'summary warn'; sum.textContent = `⚠️ 未发现致命异常，但有 ${warns} 项需要注意`; }
  else { sum.className = 'summary ok'; sum.textContent = '✅ 各项检查通过，打印链路正常'; }

  (d.checks || []).forEach(c => {
    const div = document.createElement('div');
    div.className = 'card ' + c.status;
    const h3 = document.createElement('h3');
    h3.textContent = (STATUS_ICON[c.status] || '') + ' ' + c.title;
    const b = document.createElement('span');
    b.className = 'badge ' + c.status; b.textContent = STATUS_TEXT[c.status] || c.status;
    h3.appendChild(b);
    div.appendChild(h3);
    const det = document.createElement('div');
    det.className = 'detail'; det.textContent = c.detail || '';
    div.appendChild(det);
    if(c.hint){
      const hint = document.createElement('div');
      hint.className = 'hint'; hint.textContent = '💡 ' + c.hint;
      div.appendChild(hint);
    }
    cards.appendChild(div);
  });
}
async function doAction(name, extra){
  const printer = document.getElementById('printer').value;
  const body = Object.assign({action:name, printer:printer}, extra || {});
  if(name === 'print_doc') body.path = document.getElementById('docPath').value;
  log('执行动作: ' + name + ' …');
  try{
    const r = await api('/api/action', {method:'POST', headers:{'Content-Type':'application/json'}, body: JSON.stringify(body)});
    log((r.ok ? '✔ ' : '✘ ') + r.message);
    toast(r.message, !r.ok);
    if(name !== 'restart_spooler'){ setTimeout(diagnose, 600); }
  }catch(e){ log('动作失败: ' + e); toast('动作失败: ' + e, true); }
}
function exportReport(){
  if(!lastData){ toast('请先执行一次诊断', true); return; }
  let md = `# 打印机诊断报告\n\n- 打印机: ${lastData.printer}\n- 时间: ${lastData.generated}\n\n`;
  (lastData.checks || []).forEach(c => {
    md += `## [${STATUS_TEXT[c.status]}] ${c.title}\n\n${c.detail}\n\n`;
    if(c.hint) md += `> 建议: ${c.hint}\n\n`;
  });
  const blob = new Blob([md], {type:'text/markdown;charset=utf-8'});
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = `printer_report_${new Date().toISOString().slice(0,19).replace(/[:T]/g,'')}.md`;
  a.click();
  log('报告已导出: ' + a.download);
}
window.addEventListener('load', async () => { await loadPrinters(); await diagnose(); });
</script>
</body>
</html>
"""


class Handler(BaseHTTPRequestHandler):
    def log_message(self, fmt, *args):
        pass

    def _send(self, code, body, ctype="application/json; charset=utf-8"):
        if isinstance(body, str):
            body = body.encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(body)

    def _json(self, obj, code=200):
        self._send(code, json.dumps(obj, ensure_ascii=False))

    def do_GET(self):
        u = urlparse(self.path)
        if u.path == "/" or u.path == "/index.html":
            self._send(200, INDEX_HTML, "text/html; charset=utf-8")
            return
        if u.path == "/api/printers":
            ps = list_printers()
            self._json({"printers": ps, "default": pick_default_printer(ps)})
            return
        if u.path == "/api/diagnose":
            qs = parse_qs(u.query)
            printer = (qs.get("printer") or [None])[0]
            try:
                self._json(diagnose(printer))
            except Exception as e:
                self._json({"error": str(e)}, 500)
            return
        self._send(404, "not found", "text/plain; charset=utf-8")

    def do_POST(self):
        u = urlparse(self.path)
        if u.path != "/api/action":
            self._send(404, "not found", "text/plain; charset=utf-8")
            return
        try:
            length = int(self.headers.get("Content-Length", "0"))
            body = json.loads(self.rfile.read(length).decode("utf-8") or "{}")
        except Exception:
            self._json({"ok": False, "message": "请求解析失败"}, 400)
            return
        action = body.get("action")
        printer = body.get("printer")
        try:
            if action == "clear_queue":
                r = action_clear_queue(printer)
            elif action == "set_a4":
                r = action_set_a4(printer)
            elif action == "test_print":
                r = action_test_print(printer)
            elif action == "restart_spooler":
                r = action_restart_spooler()
            elif action == "print_doc":
                r = action_print_doc(printer, body.get("path"))
            else:
                r = {"ok": False, "message": "未知动作: %s" % action}
        except Exception as e:
            r = {"ok": False, "message": "执行异常: %s" % e}
        self._json(r)


# ----------------------------------------------------------------------------
# CLI 模式
# ----------------------------------------------------------------------------
def cli_main(printer=None):
    d = diagnose(printer)
    print("=" * 62)
    print("%s v%s  诊断报告  %s" % (APP_NAME, VERSION, d.get("generated")))
    print("目标打印机: %s" % d.get("printer"))
    print("=" * 62)
    icon = {"ok": "[通过]", "warn": "[注意]", "error": "[异常]", "info": "[信息]"}
    for c in d.get("checks", []):
        print("\n%s %s" % (icon.get(c["status"], "[?]"), c["title"]))
        for line in str(c.get("detail", "")).splitlines():
            print("    " + line)
        if c.get("hint"):
            print("    >> 建议: " + c["hint"])
    errs = sum(1 for c in d.get("checks", []) if c["status"] == "error")
    warns = sum(1 for c in d.get("checks", []) if c["status"] == "warn")
    print("\n" + "=" * 62)
    if errs:
        print("结论: 发现 %d 项异常%s" % (errs, "，%d 项注意" % warns if warns else ""))
    elif warns:
        print("结论: 未发现致命异常，%d 项需注意" % warns)
    else:
        print("结论: 各项检查通过")


def serve(port=DEFAULT_PORT, open_browser=True):
    srv = ThreadingHTTPServer(("127.0.0.1", port), Handler)
    url = "http://127.0.0.1:%d/" % port
    print("%s v%s 已启动: %s  (Ctrl+C 退出)" % (APP_NAME, VERSION, url))
    if open_browser:
        threading.Timer(0.8, lambda: webbrowser.open(url)).start()
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        print("\n已退出")
    finally:
        srv.server_close()


def main():
    ap = argparse.ArgumentParser(description="打印机诊断助手")
    ap.add_argument("--cli", action="store_true", help="命令行诊断模式（不启动 Web）")
    ap.add_argument("--printer", default=None, help="指定打印机名称")
    ap.add_argument("--port", type=int, default=DEFAULT_PORT, help="Web 端口，默认 %d" % DEFAULT_PORT)
    ap.add_argument("--no-browser", action="store_true", help="启动 Web 时不自动打开浏览器")
    args = ap.parse_args()
    if args.cli:
        cli_main(args.printer)
    else:
        serve(args.port, not args.no_browser)


if __name__ == "__main__":
    main()
