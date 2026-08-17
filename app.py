# -*- coding: utf-8 -*-
"""
汽车出口业务专用翻译工具
单文件 Flask 应用
第八步：新增导出 Word（.docx）报告
"""
import os
import io
import json
import sys
import time
import random
import hashlib
import re
import threading
import webbrowser

from flask import Flask, jsonify, request, send_file, make_response

try:
    import requests
except ImportError:  # pragma: no cover
    requests = None

try:
    import pdfplumber
except ImportError:  # pragma: no cover
    pdfplumber = None

try:
    import pypdfium2 as pdfium
except ImportError:  # pragma: no cover
    pdfium = None

try:
    from PIL import Image
except ImportError:  # pragma: no cover
    Image = None

try:
    import docx
except ImportError:  # pragma: no cover
    docx = None

try:
    import openpyxl
except ImportError:  # pragma: no cover
    openpyxl = None

def _resource_path(name):
    """PyInstaller 打包后从解压目录读取打包进 exe 的资源文件。"""
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        return os.path.join(sys._MEIPASS, name)
    return os.path.join(BASE_DIR, name)


def _get_data_dir():
    """返回可写数据目录：优先 exe/脚本所在目录，其次 APPDATA。"""
    candidates = []
    if getattr(sys, "frozen", False):
        candidates.append(os.path.dirname(os.path.abspath(sys.executable)))
    candidates.append(os.path.dirname(os.path.abspath(__file__)))
    candidates.append(os.path.join(os.environ.get("APPDATA", os.path.expanduser("~")), "TranslationTool"))
    for d in candidates:
        try:
            os.makedirs(d, exist_ok=True)
            probe = os.path.join(d, ".write_probe")
            with open(probe, "w", encoding="utf-8") as f:
                f.write("")
            os.remove(probe)
            return d
        except Exception:
            continue
    return os.getcwd()


BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = _get_data_dir()
CONFIG_FILE = os.path.join(DATA_DIR, "config.json")
TERMS_FILE = os.path.join(DATA_DIR, "terms.json")


def _ensure_initial_data_files():
    """打包运行时，若 exe 旁没有 config.json / terms.json，则从打包资源复制初始文件。"""
    for name in ("config.json", "terms.json"):
        target = os.path.join(DATA_DIR, name)
        if not os.path.exists(target):
            src = _resource_path(name)
            if os.path.exists(src):
                try:
                    with open(src, "r", encoding="utf-8") as f_in, open(target, "w", encoding="utf-8") as f_out:
                        f_out.write(f_in.read())
                except Exception:
                    pass


_ensure_initial_data_files()

app = Flask(__name__)
# 单文件上传 ≤ 16MB
app.config["MAX_CONTENT_LENGTH"] = 16 * 1024 * 1024

SUPPORTED_LANGS = {"en": "English", "ru": "Русский", "ar": "العربية"}
# 百度翻译 API 语言代码（页面/API 使用 en/ru/ar，调用百度时映射为百度要求的代码）
BAIDU_LANG_MAP = {"en": "en", "ru": "ru", "ar": "ara"}
BAIDU_API_URL = "https://fanyi-api.baidu.com/api/trans/vip/translate"
BAIDU_TIMEOUT = 30
BAIDU_MAX_CHUNK_BYTES = 5500
BAIDU_QPS_INTERVAL = 1.1

ALLOWED_EXTENSIONS = {".docx", ".xlsx", ".pdf", ".png", ".jpg", ".jpeg", ".txt"}


class FileParseError(Exception):
    """文件解析错误，消息包含文件类型和原因。"""
    pass


class BaiduTranslateError(Exception):
    """百度翻译错误，消息可直接展示给用户。"""
    pass


def load_config():
    """读取 config.json，不存在时返回默认配置。"""
    default = {"baidu_app_id": "", "baidu_secret_key": "", "default_lang": "en"}
    try:
        with open(CONFIG_FILE, "r", encoding="utf-8") as f:
            cfg = json.load(f)
        if not isinstance(cfg, dict):
            return default
        for k in default:
            if k not in cfg:
                cfg[k] = default[k]
        if cfg.get("default_lang") not in SUPPORTED_LANGS:
            cfg["default_lang"] = "en"
        return cfg
    except FileNotFoundError:
        return default
    except Exception:
        return default


def save_config(cfg):
    with open(CONFIG_FILE, "w", encoding="utf-8") as f:
        json.dump(cfg, f, ensure_ascii=False, indent=2)


def load_terms():
    """读取 terms.json，不存在或损坏时返回空字典。"""
    try:
        with open(TERMS_FILE, "r", encoding="utf-8") as f:
            data = json.load(f)
        if not isinstance(data, dict):
            return {}
        # 过滤掉非法结构
        cleaned = {}
        for zh, lang_dict in data.items():
            if isinstance(zh, str) and isinstance(lang_dict, dict):
                cleaned[zh] = {k: str(v) for k, v in lang_dict.items() if k in SUPPORTED_LANGS and isinstance(v, str)}
        return cleaned
    except FileNotFoundError:
        return {}
    except Exception:
        return {}


def save_terms(terms):
    with open(TERMS_FILE, "w", encoding="utf-8") as f:
        json.dump(terms, f, ensure_ascii=False, indent=2)


def check_terms(original_text, translated_text, target_lang):
    """术语校对：遍历术语库，仅检查当前目标语言。"""
    errors = []
    terms = load_terms()
    original = original_text or ""
    translated = translated_text or ""
    translated_lower = translated.lower()
    for zh_term, lang_dict in terms.items():
        if zh_term in original:
            if target_lang not in lang_dict:
                errors.append({"zh": zh_term, "en": None, "missing": True})
            else:
                expected = lang_dict[target_lang]
                if expected.lower() not in translated_lower:
                    errors.append({"zh": zh_term, "en": expected, "missing": False})
    return errors


def baidu_translate(text, target_lang):
    """调用百度翻译 API，自动分段、串行请求、30 秒超时。"""
    if requests is None:
        raise BaiduTranslateError("缺少 requests 依赖，请先执行 pip install requests")

    cfg = load_config()
    app_id = (cfg.get("baidu_app_id") or "").strip()
    secret_key = (cfg.get("baidu_secret_key") or "").strip()
    if not app_id or not secret_key:
        raise BaiduTranslateError("请先在页面填写百度翻译 App ID 和 Secret Key")

    baidu_to = BAIDU_LANG_MAP.get(target_lang, target_lang)
    chunks = split_text_for_baidu(text)
    translated_parts = []

    for i, chunk in enumerate(chunks):
        salt = str(random.randint(100000, 999999))
        sign = hashlib.md5((app_id + chunk + salt + secret_key).encode("utf-8")).hexdigest()
        params = {
            "q": chunk,
            "from": "zh",
            "to": baidu_to,
            "appid": app_id,
            "salt": salt,
            "sign": sign,
        }
        try:
            resp = requests.post(BAIDU_API_URL, data=params, timeout=BAIDU_TIMEOUT)
        except requests.exceptions.Timeout:
            raise BaiduTranslateError("翻译请求超时（超过30秒），请稍后重试或缩短文本")
        except requests.exceptions.RequestException as e:
            raise BaiduTranslateError("百度翻译请求失败：" + str(e))

        try:
            result = resp.json()
        except ValueError:
            raise BaiduTranslateError("百度翻译返回了无法解析的响应（HTTP " + str(resp.status_code) + "）")

        if "error_code" in result:
            err_code = str(result.get("error_code"))
            err_msg = result.get("error_msg") or "未知错误"
            friendly = BAIDU_ERROR_MESSAGES.get(err_code, "百度翻译错误 " + err_code + "：" + err_msg)
            raise BaiduTranslateError(friendly)

        trans_result = result.get("trans_result") or []
        dst = "".join(item.get("dst", "") for item in trans_result)
        if not dst:
            raise BaiduTranslateError("百度翻译未返回译文（原结果：" + json.dumps(result, ensure_ascii=False) + "）")
        translated_parts.append(dst)

        # 标准版 QPS=1，分段请求之间稍作间隔
        if i < len(chunks) - 1:
            time.sleep(BAIDU_QPS_INTERVAL)

    return "\n".join(translated_parts)


BAIDU_ERROR_MESSAGES = {
    "52001": "百度翻译请求超时，请稍后重试",
    "52002": "百度翻译系统错误，请稍后重试",
    "52003": "百度翻译未授权用户，请检查 App ID 是否正确",
    "54000": "百度翻译参数错误，请检查配置",
    "54001": "百度翻译签名错误，请检查 Secret Key 是否正确",
    "54003": "百度翻译访问频率受限，请稍后重试",
    "54004": "百度翻译账户余额不足，请前往百度翻译开放平台充值",
    "58000": "百度翻译客户端 IP 非法，请检查百度翻译开放平台 IP 白名单",
    "58001": "百度翻译不支持当前语言方向（zh→" + "目标语言" + "）",
    "58002": "百度翻译服务当前已关闭，请稍后重试",
    "90107": "百度翻译认证未通过或未生效，请检查 App ID 和 Secret Key",
}


def _utf8len(s):
    return len(s.encode("utf-8"))


def _hard_split(text, max_bytes):
    """按字符硬切分，确保每块不超过 max_bytes。"""
    parts = []
    buf = ""
    for ch in text:
        if _utf8len(buf + ch) > max_bytes:
            if buf:
                parts.append(buf)
            buf = ch
        else:
            buf += ch
    if buf:
        parts.append(buf)
    return parts


def split_text_for_baidu(text, max_bytes=BAIDU_MAX_CHUNK_BYTES):
    """将长文本切分为百度翻译可接受的段落（先按换行，再按句子，最后硬切）。"""
    text = (text or "").strip()
    if not text:
        return []
    if _utf8len(text) <= max_bytes:
        return [text]

    chunks = []
    paragraphs = [p.strip() for p in re.split(r"\n+", text) if p.strip()]
    for para in paragraphs:
        if _utf8len(para) <= max_bytes:
            chunks.append(para)
            continue
        sentences = [s.strip() for s in re.split(r"(?<=[。！？!?；;])", para) if s.strip()]
        for sent in sentences:
            if _utf8len(sent) <= max_bytes:
                chunks.append(sent)
            else:
                chunks.extend(_hard_split(sent, max_bytes))
    return chunks or [text]

HTML = r"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>汽车出口业务专用翻译工具</title>
<style>
  :root {
    --primary: #1a3c6e;
    --primary-light: #2a5a9c;
    --accent: #f0a500;
    --bg: #f5f7fa;
    --card-bg: #ffffff;
    --text: #1f2937;
    --muted: #6b7280;
    --border: #d1d5db;
    --danger: #dc2626;
    --warning: #f59e0b;
  }
  * { box-sizing: border-box; margin: 0; padding: 0; }
  body {
    font-family: "Microsoft YaHei", "PingFang SC", Arial, sans-serif;
    background: var(--bg);
    color: var(--text);
    min-height: 100vh;
  }
  header {
    background: var(--primary);
    color: #fff;
    padding: 18px 28px;
    display: flex;
    align-items: center;
    justify-content: space-between;
  }
  header h1 { font-size: 20px; font-weight: 600; }
  header .subtitle { font-size: 12px; opacity: .85; margin-top: 4px; }
  main {
    max-width: 1200px;
    margin: 0 auto;
    padding: 24px;
  }
  .card {
    background: var(--card-bg);
    border: 1px solid var(--border);
    border-radius: 10px;
    padding: 20px;
    margin-bottom: 20px;
    box-shadow: 0 1px 3px rgba(0,0,0,.06);
  }
  .card h2 {
    font-size: 16px;
    margin-bottom: 14px;
    color: var(--primary);
    border-left: 4px solid var(--accent);
    padding-left: 10px;
  }
  .row { display: flex; flex-wrap: wrap; gap: 14px; align-items: center; }
  .field { display: flex; flex-direction: column; gap: 6px; }
  label { font-size: 13px; color: var(--muted); }
  select, textarea, input[type="text"], input[type="password"], input[type="file"] {
    padding: 9px 11px;
    border: 1px solid var(--border);
    border-radius: 6px;
    font-size: 14px;
    outline: none;
    background: #fff;
    color: var(--text);
  }
  select:focus, textarea:focus, input:focus {
    border-color: var(--primary-light);
    box-shadow: 0 0 0 2px rgba(42,90,156,.12);
  }
  textarea { width: 100%; min-height: 150px; resize: vertical; line-height: 1.6; }
    .drop-zone {
      border: 2px dashed var(--border);
      border-radius: 8px;
      padding: 18px 14px;
      text-align: center;
      color: var(--muted);
      cursor: pointer;
      transition: border-color .15s, background .15s;
      background: #fafbfc;
      font-size: 14px;
    }
    .drop-zone:hover, .drop-zone.dragover {
      border-color: var(--primary-light);
      background: #eef4fc;
      color: var(--primary);
    }
  .btn {
    padding: 10px 22px;
    border: none;
    border-radius: 6px;
    background: var(--primary);
    color: #fff;
    font-size: 14px;
    cursor: pointer;
    transition: background .15s;
  }
  .btn:hover { background: var(--primary-light); }
  .btn-secondary { background: #6b7280; }
  .btn-secondary:hover { background: #4b5563; }
  .btn-sm { padding: 6px 12px; font-size: 12px; }
  .result-grid {
    display: grid;
    grid-template-columns: 1fr 1fr;
    gap: 16px;
  }
  @media (max-width: 720px) {
    .result-grid { grid-template-columns: 1fr; }
  }
  .result-box {
    border: 1px solid var(--border);
    border-radius: 8px;
    padding: 14px;
    min-height: 180px;
    background: #fcfdff;
    white-space: pre-wrap;
    word-break: break-word;
    line-height: 1.7;
    font-size: 14px;
  }
  .result-box.empty { color: var(--muted); }
  .status { font-size: 13px; color: var(--muted); margin-top: 10px; }
  .status.error { color: var(--danger); }
  .hidden { display: none !important; }
    .modal-mask {
      position: fixed;
      inset: 0;
      background: rgba(0,0,0,.45);
      display: none;
      align-items: center;
      justify-content: center;
      z-index: 1000;
    }
    .modal-mask.show { display: flex; }
    .modal {
      background: #fff;
      border-radius: 10px;
      width: min(920px, 94vw);
      max-height: 90vh;
      display: flex;
      flex-direction: column;
      box-shadow: 0 10px 30px rgba(0,0,0,.2);
    }
    .modal-header {
      padding: 16px 20px;
      border-bottom: 1px solid var(--border);
      display: flex;
      align-items: center;
      justify-content: space-between;
    }
    .modal-header h3 { color: var(--primary); font-size: 16px; }
    .modal-body { padding: 18px 20px; overflow-y: auto; }
    .modal-close {
      background: none;
      border: none;
      font-size: 22px;
      cursor: pointer;
      color: var(--muted);
      line-height: 1;
    }
    .term-add-row {
      display: flex;
      flex-wrap: wrap;
      gap: 10px;
      align-items: center;
      margin-bottom: 14px;
      padding: 12px;
      background: #f8fafc;
      border-radius: 8px;
    }
    .term-add-row input[type="text"] { min-width: 200px; flex: 1; }
    table.term-table { width: 100%; border-collapse: collapse; font-size: 13px; }
    table.term-table th, table.term-table td {
      border: 1px solid var(--border);
      padding: 8px 10px;
      text-align: left;
      vertical-align: middle;
    }
    table.term-table th { background: #f1f5f9; color: var(--primary); }
    .term-missing { color: var(--warning); font-weight: 600; }
    .term-error-hl {
      color: var(--danger);
      font-weight: 700;
      background: #fee2e2;
      border-radius: 3px;
      padding: 0 2px;
    }
    .term-missing-hl {
      color: #b45309;
      font-weight: 700;
      background: #ffedd5;
      border-radius: 3px;
      padding: 0 2px;
    }
    .warn-yellow {
      background: #fef9c3;
      color: #713f12;
      border: 1px solid #fde047;
      border-radius: 6px;
      padding: 6px 10px;
      margin-top: 8px;
      font-size: 13px;
    }
    .warn-orange {
      background: #ffedd5;
      color: #9a3412;
      border: 1px solid #fdba74;
      border-radius: 6px;
      padding: 6px 10px;
      margin-top: 8px;
      font-size: 13px;
    }
    .summary-list { list-style: none; padding: 0; margin: 0; }
    .summary-list li {
      padding: 7px 10px;
      border-bottom: 1px dashed var(--border);
      font-size: 13px;
      display: flex;
      flex-wrap: wrap;
      gap: 6px;
      align-items: center;
    }
    .summary-list li:last-child { border-bottom: none; }
    .badge { display: inline-block; padding: 2px 8px; border-radius: 10px; font-size: 12px; }
    .badge-red { background: #fee2e2; color: var(--danger); }
    .badge-orange { background: #ffedd5; color: #b45309; }
    .report-title {
      font-size: 18px;
      font-weight: 700;
      color: var(--primary);
      margin-bottom: 12px;
      border-left: 4px solid var(--accent);
      padding-left: 10px;
    }
    .print-fab {
      position: fixed;
      right: 22px;
      bottom: 22px;
      z-index: 999;
      padding: 13px 20px;
      border: none;
      border-radius: 30px;
      background: var(--accent);
      color: #fff;
      font-size: 14px;
      font-weight: 600;
      cursor: pointer;
      box-shadow: 0 6px 18px rgba(0,0,0,.18);
      transition: background .15s;
    }
    .print-fab:hover { background: #d18f00; }
    .word-fab { bottom: 78px; background: var(--primary); }
    .word-fab:hover { background: var(--primary-light); }
    @media print {
      .no-print, .print-fab, header, .modal-mask { display: none !important; }
      .card { display: none !important; }
      .card.print-keep { display: block !important; }
      body { background: #fff; }
      header { padding: 10px 0; }
      main { max-width: 100%; padding: 0; }
      .card {
        box-shadow: none;
        border: 1px solid #ccc;
        page-break-inside: avoid;
      }
      .result-grid { grid-template-columns: 1fr 1fr; }
      .result-box, .warn-yellow, .warn-orange, .term-error-hl, .term-missing-hl {
        -webkit-print-color-adjust: exact;
        print-color-adjust: exact;
      }
    }
    .term-actions { display: flex; gap: 6px; flex-wrap: wrap; }
    .btn-danger { background: var(--danger); }
    .btn-danger:hover { background: #b91c1c; }
    .btn-warning { background: var(--warning); color: #fff; }
    .btn-warning:hover { background: #d97706; }
</style>
</head>
<body>
<header>
  <div>
    <h1>汽车出口业务专用翻译工具</h1>
    <div class="subtitle">术语强制校对 · 中/英/俄/阿 · v3</div>
  </div>
  <div class="row">
    <label for="langSelect" style="color:#fff; font-size:13px;">目标语言</label>
    <select id="langSelect" onchange="onLangChange()">
      <option value="en">English</option>
      <option value="ru">Русский</option>
      <option value="ar">العربية</option>
    </select>
  </div>
</header>

<main>
  <!-- 输入区 -->
  <div class="card">
    <h2>输入</h2>
    <div class="field" style="margin-bottom:14px;">
      <label for="textInput">手动输入 / 粘贴中文文本</label>
      <textarea id="textInput" placeholder="请输入或粘贴需要翻译的中文文本..." oninput="onTextInput()"></textarea>
    </div>
    <div class="row" style="margin-bottom:16px;">
      <div class="field">
        <label for="fileInput">上传文件（.docx / .xlsx / .pdf / .png / .jpg / .txt，≤16MB）</label>
        
          <div id="dropZone" class="drop-zone"
                 onclick="document.getElementById('fileInput').click()"
                 ondragover="event.preventDefault(); this.classList.add('dragover')"
                 ondragleave="this.classList.remove('dragover')"
                 ondrop="event.preventDefault(); this.classList.remove('dragover'); handleDrop(event)">
            点击选择文件，或将文件拖拽到这里
          </div>
          <input type="file" id="fileInput" class="hidden" accept=".docx,.xlsx,.pdf,.png,.jpg,.jpeg,.txt" onchange="onFileInputChange()">
      </div>
      <button class="btn" id="translateBtn" onclick="translateText()">翻 译</button>
    </div>
    <div id="inputStatus" class="status"></div>
  </div>

  <!-- 配置区 -->
    <div class="card">
      <h2>百度翻译配置</h2>
      <div class="row">
        <div class="field" style="flex:1; min-width:220px;">
          <label for="baiduAppId">App ID</label>
          <input type="text" id="baiduAppId" placeholder="请输入百度翻译 App ID">
        </div>
        <div class="field" style="flex:1; min-width:220px;">
          <label for="baiduSecretKey">Secret Key</label>
          <input type="password" id="baiduSecretKey" placeholder="请输入百度翻译 Secret Key">
        </div>
        <div class="field">
          <label for="defaultLang">默认语言</label>
          <select id="defaultLang">
            <option value="en">English</option>
            <option value="ru">Русский</option>
            <option value="ar">العربية</option>
          </select>
        </div>
        <button class="btn btn-secondary" id="saveConfigBtn" onclick="saveConfig()">保存配置</button>
      </div>
      <div id="configStatus" class="status"></div>
    </div>

    <!-- 术语库管理 -->
    <div class="card">
      <h2>术语库管理</h2>
      <div class="row">
        <button class="btn btn-secondary" onclick="openTermsModal()">打开术语库管理</button>
        <span class="status" id="termsBrief" style="margin:0;">点击管理多语言术语（查看 / 添加 / 编辑 / 删除）</span>
      </div>
    </div>

    <!-- 结果区 -->
  <div class="card">
    <div id="reportTitle" class="report-title">翻译报告_English_</div>
      <h2>对照展示</h2>
    <div class="result-grid">
      <div>
        <label>原文</label>
        <div id="originalBox" class="result-box empty">等待输入…</div>
      </div>
      <div>
        <label>译文</label>
        <div id="translatedBox" class="result-box empty">等待翻译…</div>
      </div>
    </div>
    <div id="resultStatus" class="status"></div>
    </div>

    <!-- 术语校对汇总 -->
    <div class="card hidden" id="summaryCard">
      <h2>术语校对汇总</h2>
      <ul class="summary-list" id="summaryList"></ul>
    </div>
  </div>
</main>

  <button class="print-fab word-fab" onclick="exportWord()">📄 导出 Word</button>
  <button class="print-fab" onclick="window.print()">🖨 导出 PDF</button>

  <!-- 术语库模态框 -->
  <div id="termsModalMask" class="modal-mask">
    <div class="modal">
      <div class="modal-header">
        <h3>多语言术语库管理</h3>
        <div class="row" style="margin:0;">
          <label for="termLangSelect" style="font-size:13px;">术语语言</label>
          <select id="termLangSelect" onchange="loadTerms()">
            <option value="en">English</option>
            <option value="ru">Русский</option>
            <option value="ar">العربية</option>
          </select>
          <button class="modal-close" onclick="closeTermsModal()">&times;</button>
        </div>
      </div>
      <div class="modal-body">
        <div class="term-add-row">
          <input type="text" id="termZhInput" placeholder="中文术语，如：原版原漆">
          <input type="text" id="termTranslationInput" placeholder="当前语言翻译，如：Original Paint">
          <button class="btn" onclick="addOrUpdateTerm()">添加 / 更新</button>
        </div>
        <div id="termStatus" class="status" style="margin-bottom:10px;"></div>
        <table class="term-table">
          <thead>
            <tr>
              <th style="width:25%;">中文术语</th>
              <th style="width:35%;">当前语言翻译</th>
              <th style="width:40%;">操作</th>
            </tr>
          </thead>
          <tbody id="termTableBody"></tbody>
        </table>
      </div>
    </div>
  </div>

<script>
  let currentLang = 'en';
    let lastResultData = null;
    let lastInputType = null; // 'text' 或 'file'，以最后一次输入/上传为准

  function getDateStr() {
      const now = new Date();
      return now.getFullYear() + '-' + String(now.getMonth() + 1).padStart(2, '0') + '-' + String(now.getDate()).padStart(2, '0');
    }

    function getLangName(code) {
      const names = { en: 'English', ru: 'Русский', ar: 'العربية' };
      return names[code] || code;
    }

    function updateReportTitle() {
      const now = new Date();
      const dateStr = getDateStr();
      document.getElementById('reportTitle').textContent = '翻译报告_' + getLangName(currentLang) + '_' + dateStr;
    }

    function onLangChange() {
    currentLang = document.getElementById('langSelect').value;
    document.getElementById('inputStatus').textContent = '当前目标语言：' + currentLang;
      updateReportTitle();
  }

  function onFileChange() {
      const f = document.getElementById('fileInput').files[0];
      if (f) {
        document.getElementById('inputStatus').textContent = '已选择文件：' + f.name + '（' + f.size + ' 字节）';
      }
    }

    function onTextInput() {
      const text = document.getElementById('textInput').value.trim();
      if (text.length > 0) {
        lastInputType = 'text';
        document.getElementById('inputStatus').textContent = '将翻译手动文本（' + text.length + ' 字符），点击“翻译”开始';
      }
    }

    function onFileInputChange() {
      lastInputType = 'file';
      onFileChange();
    }

    function handleDrop(event) {
      const files = event.dataTransfer.files;
      if (files.length > 0) {
        document.getElementById('fileInput').files = files;
        lastInputType = 'file';
        onFileChange();
      }
    }

    function onFileChange() {
    const f = document.getElementById('fileInput').files[0];
    if (f) {
      document.getElementById('inputStatus').textContent = '已选择文件：' + f.name + '（' + f.size + ' 字节）';
    }
  }

  function escapeHtml(s) {
      return String(s || '')
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;')
        .replace(/'/g, '&#39;');
    }

    function highlightTerms(text, errors) {
      let escaped = escapeHtml(text);
      if (!errors || errors.length === 0) return escaped;
      const tokens = [];
      // 长术语优先替换，避免短术语嵌套进长术语高亮
      const sorted = [...errors].sort((a, b) => b.zh.length - a.zh.length);
      sorted.forEach((err, idx) => {
        const zh = err.zh;
        if (!zh) return;
        const token = '\u0000' + idx + '\u0000';
        escaped = escaped.split(escapeHtml(zh)).join(token);
        tokens.push({ token: token, zh: zh, missing: err.missing, en: err.en });
      });
      tokens.forEach(t => {
        const cls = t.missing ? 'term-missing-hl' : 'term-error-hl';
        const title = t.missing ? '术语缺少当前语言翻译' : ('标准译法：' + escapeHtml(t.en || ''));
        escaped = escaped.split(t.token).join('<span class="' + cls + '" title="' + title + '">' + escapeHtml(t.zh) + '</span>');
      });
      return escaped;
    }

    function buildWarningBlocks(errors) {
      if (!errors || errors.length === 0) return '';
      let html = '';
      errors.forEach(err => {
        if (err.missing) {
          html += '<div class="warn-orange">⚠ 术语「' + escapeHtml(err.zh) + '」：当前语言缺少术语翻译，请在术语库中补充</div>';
        } else {
          html += '<div class="warn-yellow">⚠ 术语「' + escapeHtml(err.zh) + '」：译文未使用标准译法，应为「' + escapeHtml(err.en) + '」</div>';
        }
      });
      return html;
    }

    function renderTranslationResult(data) {
      lastResultData = data;
      const originalBox = document.getElementById('originalBox');
      const translatedBox = document.getElementById('translatedBox');
      const resultStatus = document.getElementById('resultStatus');
      originalBox.innerHTML = highlightTerms(data.original, data.errors);
      translatedBox.innerHTML = escapeHtml(data.translated || '') + buildWarningBlocks(data.errors);
      originalBox.classList.remove('empty');
      translatedBox.classList.remove('empty');
      resultStatus.textContent = '目标语言：' + data.target_lang;
      renderSummary(data.errors);
    }

    function renderSummary(errors) {
      const card = document.getElementById('summaryCard');
      const list = document.getElementById('summaryList');
      if (!errors || errors.length === 0) {
        card.classList.add('hidden');
        list.innerHTML = '';
        return;
      }
      card.classList.remove('hidden');
      list.innerHTML = '';
      errors.forEach(err => {
        const li = document.createElement('li');
        const zhSpan = document.createElement('strong');
        zhSpan.textContent = err.zh;
        li.appendChild(zhSpan);
        if (err.missing) {
          const badge = document.createElement('span');
          badge.className = 'badge badge-orange';
          badge.textContent = '缺失';
          li.appendChild(badge);
          const tip = document.createTextNode(' 当前语言缺少术语翻译，请补充');
          li.appendChild(tip);
        } else {
          const badge = document.createElement('span');
          badge.className = 'badge badge-red';
          badge.textContent = '不匹配';
          li.appendChild(badge);
          const tip = document.createTextNode(' 标准译法：' + err.en);
          li.appendChild(tip);
        }
        list.appendChild(li);
      });
    }

    async function exportWord() {
      if (!lastResultData) {
        alert('请先进行翻译，再导出 Word 报告');
        return;
      }
      try {
        const resp = await fetch('/api/export/word', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify(lastResultData)
        });
        if (!resp.ok) {
          const data = await resp.json().catch(() => ({}));
          throw new Error(data.error || ('导出失败：HTTP ' + resp.status));
        }
        const blob = await resp.blob();
        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = '翻译报告_' + getLangName(lastResultData.target_lang || currentLang) + '_' + getDateStr() + '.docx';
        document.body.appendChild(a);
        a.click();
        document.body.removeChild(a);
        URL.revokeObjectURL(url);
      } catch (err) {
        alert(err.message || String(err));
      }
    }

    function setBusy(busy) {
    document.getElementById('translateBtn').disabled = busy;
    document.getElementById('translateBtn').textContent = busy ? '处理中…' : '翻 译';
  }

  async function translateText() {
    const text = document.getElementById('textInput').value.trim();
    const file = document.getElementById('fileInput').files[0];
    const status = document.getElementById('inputStatus');
    const resultStatus = document.getElementById('resultStatus');
    status.classList.remove('error');
    resultStatus.classList.remove('error');
    status.textContent = '';
    resultStatus.textContent = '';

    if (!text && !file) {
      status.textContent = '请先输入文本或选择文件。';
      status.classList.add('error');
      return;
    }

    let useFile = false;
      if (file && !text) {
        useFile = true;
      } else if (text && !file) {
        useFile = false;
      } else {
        useFile = (lastInputType === 'file');
      }
      status.textContent = useFile ? ('将翻译文件：' + file.name) : '将翻译手动文本';

      setBusy(true);
    try {
      let response;
      if (!useFile) {
        response = await fetch('/api/translate', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ text: text, target_lang: currentLang })
        });
      } else {
        const formData = new FormData();
        formData.append('file', file);
        formData.append('target_lang', currentLang);
        response = await fetch('/api/translate', {
          method: 'POST',
          body: formData
        });
      }

      const data = await response.json();
      if (!response.ok) {
        throw new Error(data.error || ('请求失败：HTTP ' + response.status));
      }

      const originalBox = document.getElementById('originalBox');
      const translatedBox = document.getElementById('translatedBox');
      renderTranslationResult(data);
      // 译文内容由 renderTranslationResult 渲染（含警告块）
      originalBox.classList.remove('empty');
      translatedBox.classList.remove('empty');
      resultStatus.textContent = '目标语言：' + data.target_lang;
      if (data.errors && data.errors.length > 0) {
        resultStatus.textContent += '；术语异常 ' + data.errors.length + ' 条，详见下方汇总';
      }
    } catch (err) {
      resultStatus.textContent = err.message || String(err);
      resultStatus.classList.add('error');
    } finally {
      setBusy(false);
    }
  }

  async function loadConfig() {
      try {
        const resp = await fetch('/api/config');
        const cfg = await resp.json();
        if (!resp.ok) throw new Error(cfg.error || '配置读取失败');
        document.getElementById('baiduAppId').value = cfg.baidu_app_id || '';
        document.getElementById('baiduSecretKey').value = cfg.baidu_secret_key || '';
        document.getElementById('defaultLang').value = cfg.default_lang || 'en';
        document.getElementById('langSelect').value = cfg.default_lang || 'en';
        onLangChange();
        document.getElementById('configStatus').textContent = '配置已加载';
      } catch (err) {
        document.getElementById('configStatus').textContent = err.message || String(err);
        document.getElementById('configStatus').classList.add('error');
        onLangChange();
      }
    }

    async function saveConfig() {
      const configStatus = document.getElementById('configStatus');
      configStatus.classList.remove('error');
      configStatus.textContent = '';
      const payload = {
        baidu_app_id: document.getElementById('baiduAppId').value.trim(),
        baidu_secret_key: document.getElementById('baiduSecretKey').value.trim(),
        default_lang: document.getElementById('defaultLang').value
      };
      try {
        const resp = await fetch('/api/config', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify(payload)
        });
        const data = await resp.json();
        if (!resp.ok) throw new Error(data.error || '保存失败');
        document.getElementById('langSelect').value = data.default_lang;
        onLangChange();
        configStatus.textContent = '配置已保存';
      } catch (err) {
        configStatus.textContent = err.message || String(err);
        configStatus.classList.add('error');
      }
    }

    function getTermLang() {
      return document.getElementById('termLangSelect').value;
    }

    async function openTermsModal() {
      document.getElementById('termLangSelect').value = currentLang;
      document.getElementById('termsModalMask').classList.add('show');
      await loadTerms();
    }

    function closeTermsModal() {
      document.getElementById('termsModalMask').classList.remove('show');
    }

    async function loadTerms() {
      const lang = getTermLang();
      const termStatus = document.getElementById('termStatus');
      termStatus.classList.remove('error');
      termStatus.textContent = '';
      try {
        const resp = await fetch('/api/terms?lang=' + lang);
        const data = await resp.json();
        if (!resp.ok) throw new Error(data.error || '术语加载失败');
        const tbody = document.getElementById('termTableBody');
        tbody.innerHTML = '';
        const entries = Object.entries(data || {});
        if (entries.length === 0) {
          tbody.innerHTML = '<tr><td colspan="3" style="text-align:center;color:#6b7280;">暂无术语</td></tr>';
        }
        entries.forEach(([zh, translation]) => {
          const tr = document.createElement('tr');
          const tdZh = document.createElement('td');
          tdZh.textContent = zh;
          const tdTrans = document.createElement('td');
          if (translation) {
            tdTrans.textContent = translation;
          } else {
            tdTrans.innerHTML = '<span class="term-missing">缺失</span>';
          }
          const tdActions = document.createElement('td');
          tdActions.innerHTML =
            '<button class="btn btn-secondary btn-sm" onclick="editTerm(this)">编辑</button> ' +
            '<button class="btn btn-warning btn-sm" onclick="deleteTermLang(this)">删除该语言</button> ' +
            '<button class="btn btn-danger btn-sm" onclick="deleteTerm(this)">删除术语</button>';
          tdActions.setAttribute('data-zh', zh);
          tdActions.setAttribute('data-translation', translation || '');
          tr.appendChild(tdZh);
          tr.appendChild(tdTrans);
          tr.appendChild(tdActions);
          tbody.appendChild(tr);
        });
        document.getElementById('termsBrief').textContent = '共 ' + entries.length + ' 条术语（含当前语言翻译）';
      } catch (err) {
        termStatus.textContent = err.message || String(err);
        termStatus.classList.add('error');
      }
    }

    function editTerm(btn) {
      const zh = btn.parentElement.getAttribute('data-zh');
      const translation = btn.parentElement.getAttribute('data-translation');
      document.getElementById('termZhInput').value = zh;
      document.getElementById('termTranslationInput').value = translation;
    }

    async function addOrUpdateTerm() {
      const zh = document.getElementById('termZhInput').value.trim();
      const translation = document.getElementById('termTranslationInput').value.trim();
      const lang = getTermLang();
      const termStatus = document.getElementById('termStatus');
      termStatus.classList.remove('error');
      termStatus.textContent = '';
      if (!zh) { termStatus.textContent = '请输入中文术语'; termStatus.classList.add('error'); return; }
      if (!translation) { termStatus.textContent = '请输入翻译内容'; termStatus.classList.add('error'); return; }
      try {
        const resp = await fetch('/api/terms', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ zh: zh, lang: lang, translation: translation })
        });
        const data = await resp.json();
        if (!resp.ok) throw new Error(data.error || '保存失败');
        document.getElementById('termZhInput').value = '';
        document.getElementById('termTranslationInput').value = '';
        termStatus.textContent = '已保存：' + zh;
        await loadTerms();
      } catch (err) {
        termStatus.textContent = err.message || String(err);
        termStatus.classList.add('error');
      }
    }

    async function deleteTermLang(btn) {
      const zh = btn.parentElement.getAttribute('data-zh');
      const lang = getTermLang();
      if (!confirm('确定删除术语「' + zh + '」的 ' + lang + ' 翻译吗？')) return;
      try {
        const resp = await fetch('/api/terms', {
          method: 'DELETE',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ zh: zh, lang: lang })
        });
        const data = await resp.json();
        if (!resp.ok) throw new Error(data.error || '删除失败');
        await loadTerms();
      } catch (err) {
        const termStatus = document.getElementById('termStatus');
        termStatus.textContent = err.message || String(err);
        termStatus.classList.add('error');
      }
    }

    async function deleteTerm(btn) {
      const zh = btn.parentElement.getAttribute('data-zh');
      if (!confirm('确定删除整个术语「' + zh + '」的所有语言翻译吗？')) return;
      try {
        const resp = await fetch('/api/terms', {
          method: 'DELETE',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ zh: zh })
        });
        const data = await resp.json();
        if (!resp.ok) throw new Error(data.error || '删除失败');
        await loadTerms();
      } catch (err) {
        const termStatus = document.getElementById('termStatus');
        termStatus.textContent = err.message || String(err);
        termStatus.classList.add('error');
      }
    }

    document.getElementById('resultStatus').closest('.card').classList.add('print-keep');
    document.getElementById('summaryCard').classList.add('print-keep');
    loadConfig();
    onLangChange();
</script>
</body>
</html>
"""


def extract_text_from_file(file, ext):
    """根据扩展名提取文件文本。"""
    ext = (ext or "").lower()
    if ext not in ALLOWED_EXTENSIONS:
        raise FileParseError(
            "不支持的文件类型：" + (ext or "未知") + "（支持 .docx / .xlsx / .pdf / .png / .jpg / .txt）"
        )

    try:
        if ext == ".txt":
            return parse_txt(file)
        if ext == ".docx":
            return parse_docx(file)
        if ext == ".xlsx":
            return parse_xlsx(file)
        if ext == ".pdf":
            return parse_pdf(file)
        if ext in (".png", ".jpg", ".jpeg"):
            return parse_image(file)
        raise FileParseError(
            "不支持的文件类型：" + ext + "（支持 .docx / .xlsx / .pdf / .png / .jpg / .txt）"
        )
    except FileParseError:
        raise
    except Exception as e:
        raise FileParseError(ext + " 文件解析失败：" + str(e))


def parse_txt(file):
    """TXT 文本提取：自动尝试 UTF-8 与 GB18030 编码。"""
    file.seek(0)
    raw = file.read()
    if not raw:
        raise FileParseError(".txt 文件解析失败：文件为空")
    for enc in ("utf-8-sig", "gb18030"):
        try:
            return raw.decode(enc).strip()
        except UnicodeDecodeError:
            continue
    raise FileParseError(".txt 文件解析失败：无法识别文本编码（仅支持 UTF-8 / GB18030）")


def _docx_block_items(doc):
    """按文档顺序遍历 Word 中的段落与表格。"""
    from docx.oxml.ns import qn
    from docx.table import Table
    from docx.text.paragraph import Paragraph

    body = doc.element.body
    for child in body.iterchildren():
        if child.tag == qn("w:p"):
            yield Paragraph(child, doc)
        elif child.tag == qn("w:tbl"):
            yield Table(child, doc)


def parse_docx(file):
    """Word 文本提取：按文档顺序提取段落与内置表格文本。"""
    if docx is None:
        raise FileParseError(".docx 文件解析失败：缺少 python-docx 依赖，请先 pip install python-docx")
    file.seek(0)
    doc = docx.Document(file)

    from docx.table import Table
    from docx.text.paragraph import Paragraph

    lines = []
    for block in _docx_block_items(doc):
        if isinstance(block, Paragraph):
            text = block.text.strip()
            if text:
                lines.append(text)
        else:  # Table
            for row in block.rows:
                cells = [c.text.strip() for c in row.cells if c.text.strip()]
                if cells:
                    lines.append(" ".join(cells))

    if not lines:
        raise FileParseError(".docx 文件解析失败：未提取到任何段落或表格文本")
    return "\n".join(lines)


def parse_xlsx(file):
    """Excel 文本提取：遍历所有 Sheet 非空单元格，按行优先拼接。"""
    if openpyxl is None:
        raise FileParseError(".xlsx 文件解析失败：缺少 openpyxl 依赖，请先 pip install openpyxl")
    file.seek(0)
    wb = openpyxl.load_workbook(file, read_only=True, data_only=True)
    parts = []
    for ws in wb.worksheets:
        for row in ws.iter_rows(values_only=True):
            cells = [str(c).strip() for c in row if c is not None and str(c).strip()]
            if cells:
                parts.append(" ".join(cells))
    wb.close()
    if not parts:
        raise FileParseError(".xlsx 文件解析失败：所有 Sheet 均为空")
    return "\n".join(parts)


_easyocr_reader = None
_easyocr_lock = threading.Lock()


def get_easyocr_reader():
    """懒加载 EasyOCR Reader（中英文，CPU 模式），首次调用会自动下载模型。"""
    global _easyocr_reader
    if _easyocr_reader is None:
        with _easyocr_lock:
            if _easyocr_reader is None:
                try:
                    import easyocr
                except ImportError:
                    raise FileParseError("缺少 easyocr 依赖，请先执行 pip install easyocr")
                try:
                    _easyocr_reader = easyocr.Reader(["ch_sim", "en"], gpu=False, verbose=False)
                except Exception as e:
                    raise FileParseError("EasyOCR 初始化失败：" + str(e))
    return _easyocr_reader


def preprocess_image_for_ocr(pil_image):
    """OCR 前预处理：小图放大、灰度化、自动对比度、锐化，提升模糊图片识别率。"""
    try:
        from PIL import ImageOps, ImageEnhance
    except ImportError:
        return pil_image.convert("RGB")
    img = pil_image.copy()
    w, h = img.size
    short = min(w, h)
    # 短边过小时放大到约 1500px（最多放大 3 倍，避免过大拖慢识别）
    if short < 1000:
        scale = min(3.0, 1500.0 / short)
        img = img.resize((max(1, int(w * scale)), max(1, int(h * scale))), Image.LANCZOS)
    img = ImageOps.grayscale(img)
    img = ImageOps.autocontrast(img)
    img = ImageEnhance.Contrast(img).enhance(1.6)
    img = ImageEnhance.Sharpness(img).enhance(1.8)
    return img.convert("RGB")


def ocr_pil_image(pil_image):
    """用 EasyOCR 识别中英文，返回按行拼接的文本。"""
    try:
        import numpy as np
    except ImportError:
        raise FileParseError("缺少 numpy 依赖，请先执行 pip install numpy")
    reader = get_easyocr_reader()
    rgb = preprocess_image_for_ocr(pil_image)
    try:
        results = reader.readtext(np.array(rgb), detail=0, adjust_contrast=0.5)
    except Exception as e:
        raise FileParseError("OCR 识别失败：" + str(e))
    lines = [str(t).strip() for t in results if str(t).strip()]
    return "\n".join(lines)


def parse_image(file):
    """图片文本提取：EasyOCR 识别中英文。"""
    if Image is None:
        raise FileParseError("图片解析失败：缺少 Pillow 依赖，请先执行 pip install Pillow")
    file.seek(0)
    raw = file.read()
    if not raw:
        raise FileParseError("图片解析失败：文件为空")
    try:
        img = Image.open(io.BytesIO(raw))
        img.load()
    except Exception as e:
        raise FileParseError("图片解析失败：无法打开图片（" + str(e) + "）")
    text = ocr_pil_image(img)
    if not text:
        raise FileParseError("图片解析失败：OCR 未识别到任何文字")
    return text


def _render_pdf_page_to_pil(pdf_data, page_index, scale=2.0):
    """用 pypdfium2 将 PDF 指定页渲染为 PIL Image。"""
    if pdfium is None:
        raise FileParseError("PDF OCR 失败：缺少 pypdfium2 依赖，请先执行 pip install pypdfium2")
    if Image is None:
        raise FileParseError("PDF OCR 失败：缺少 Pillow 依赖，请先执行 pip install Pillow")
    doc = None
    try:
        doc = pdfium.PdfDocument(io.BytesIO(pdf_data))
        page = doc[page_index]
        bitmap = page.render(scale=scale)
        pil_image = bitmap.to_pil()
        try:
            page.close()
        except Exception:
            pass
        return pil_image
    except Exception as e:
        raise FileParseError("PDF 页面渲染失败：" + str(e))
    finally:
        if doc is not None:
            try:
                doc.close()
            except Exception:
                pass


def parse_pdf(file):
    """PDF 文本提取：pdfplumber 提取；每页文字 <50 字符时对该页触发 OCR。"""
    if pdfplumber is None:
        raise FileParseError(".pdf 文件解析失败：缺少 pdfplumber 依赖，请先执行 pip install pdfplumber")
    file.seek(0)
    pdf_data = file.read()
    if not pdf_data:
        raise FileParseError(".pdf 文件解析失败：文件为空")

    parts = []
    try:
        with pdfplumber.open(io.BytesIO(pdf_data)) as pdf:
            page_count = len(pdf.pages)
            for idx, page in enumerate(pdf.pages):
                page_text = (page.extract_text() or "").strip()
                if len(page_text) < 50:
                    try:
                        pil_image = _render_pdf_page_to_pil(pdf_data, idx)
                        ocr_text = ocr_pil_image(pil_image)
                        if ocr_text:
                            page_text = (page_text + "\n" + ocr_text).strip()
                    except FileParseError as e:
                        # 单页 OCR 失败时保留原提取文字，并在结果中标记
                        page_text = (page_text + "\n[第" + str(idx + 1) + "页 OCR 失败：" + str(e) + "]").strip()
                parts.append(page_text if page_text else "[第" + str(idx + 1) + "页：未提取到文字]")
    except FileParseError:
        raise
    except Exception as e:
        raise FileParseError(".pdf 文件解析失败：" + str(e))

    text = "\n".join(parts).strip()
    if not text:
        raise FileParseError(".pdf 文件解析失败：未提取到任何文字")
    return text


@app.route("/")
def index():
    resp = make_response(HTML)
    # 禁止浏览器缓存页面，确保打包升级后每次加载最新前端
    resp.headers["Cache-Control"] = "no-cache, no-store, must-revalidate"
    resp.headers["Pragma"] = "no-cache"
    resp.headers["Expires"] = "0"
    return resp


@app.route("/api/health", methods=["GET"])
def api_health():
    return jsonify(status="ok", step=8)


@app.route("/api/config", methods=["GET", "POST"])
def api_config():
    """读取 / 保存百度翻译配置。"""
    if request.method == "GET":
        return jsonify(load_config())

    data = request.get_json(silent=True) or {}
    cfg = load_config()
    app_id = (data.get("baidu_app_id") or "").strip()
    secret_key = (data.get("baidu_secret_key") or "").strip()
    default_lang = data.get("default_lang") or cfg.get("default_lang") or "en"
    if default_lang not in SUPPORTED_LANGS:
        return jsonify(error="默认语言不支持：" + default_lang), 400
    cfg["baidu_app_id"] = app_id
    cfg["baidu_secret_key"] = secret_key
    cfg["default_lang"] = default_lang
    try:
        save_config(cfg)
    except Exception as e:
        return jsonify(error="配置保存失败：" + str(e)), 500
    return jsonify(cfg)


@app.route("/api/terms", methods=["GET", "POST", "PUT", "DELETE"])
def api_terms():
    """术语库增删改查。"""
    # GET：获取全部术语；带 ?lang=en 时返回扁平化术语表
    if request.method == "GET":
        terms = load_terms()
        lang = request.args.get("lang") or ""
        if lang:
            if lang not in SUPPORTED_LANGS:
                return jsonify(error="不支持的语言：" + lang), 400
            flat = {zh: translations.get(lang) for zh, translations in terms.items()}
            return jsonify(flat)
        return jsonify(terms)

    data = request.get_json(silent=True) or {}

    # DELETE：删除整个术语，或仅删除某个语言
    if request.method == "DELETE":
        zh = (data.get("zh") or "").strip()
        lang = (data.get("lang") or "").strip()
        if not zh:
            return jsonify(error="中文术语不能为空"), 400
        if lang and lang not in SUPPORTED_LANGS:
            return jsonify(error="不支持的语言：" + lang), 400
        terms = load_terms()
        if lang:
            if zh in terms and lang in terms[zh]:
                del terms[zh][lang]
                # 如果该术语已没有任何语言翻译，则整体删除
                if not terms[zh]:
                    del terms[zh]
        else:
            terms.pop(zh, None)
        try:
            save_terms(terms)
        except Exception as e:
            return jsonify(error="术语保存失败：" + str(e)), 500
        return jsonify(ok=True)

    # POST / PUT：添加或更新某个术语的某个语言翻译
    zh = (data.get("zh") or "").strip()
    lang = (data.get("lang") or "").strip()
    translation = (data.get("translation") or "").strip()
    if not zh:
        return jsonify(error="中文术语不能为空"), 400
    if lang not in SUPPORTED_LANGS:
        return jsonify(error="不支持的语言：" + lang), 400
    if not translation:
        return jsonify(error="翻译内容不能为空"), 400

    terms = load_terms()
    terms.setdefault(zh, {})[lang] = translation
    try:
        save_terms(terms)
    except Exception as e:
        return jsonify(error="术语保存失败：" + str(e)), 500
    return jsonify({zh: terms[zh]})


@app.route("/api/translate", methods=["POST"])
def api_translate():
    """翻译接口：已接入文件文本提取与百度翻译。"""
    # JSON 纯文本请求
    if request.is_json:
        data = request.get_json(silent=True) or {}
        text = (data.get("text") or "").strip()
        target_lang = data.get("target_lang") or "en"
        if target_lang not in SUPPORTED_LANGS:
            return jsonify(error="不支持的目标语言：" + target_lang), 400
        if not text:
            return jsonify(error="文本不能为空"), 400
        try:
            translated = baidu_translate(text, target_lang)
        except BaiduTranslateError as e:
            return jsonify(error=str(e)), 400
        errors = check_terms(text, translated, target_lang)
        return jsonify(
            original=text,
            translated=translated,
            target_lang=target_lang,
            errors=errors
        )

    # multipart 文件上传请求
    file = request.files.get("file")
    target_lang = request.form.get("target_lang") or "en"
    if target_lang not in SUPPORTED_LANGS:
        return jsonify(error="不支持的目标语言：" + target_lang), 400
    if file is None or not file.filename:
        return jsonify(error="请选择文件"), 400

    # 第二步：自动提取文本（Word/Excel/TXT；PDF/图片在第六步接入）
    ext = os.path.splitext(file.filename)[1].lower()
    try:
        original = extract_text_from_file(file, ext)
    except FileParseError as e:
        return jsonify(error=str(e)), 400

    try:
        translated = baidu_translate(original, target_lang)
    except BaiduTranslateError as e:
        return jsonify(error=str(e)), 400

    errors = check_terms(original, translated, target_lang)
    return jsonify(
        original=original,
        translated=translated,
        target_lang=target_lang,
        errors=errors
    )


def build_word_report(original, translated, target_lang, errors):
    """生成 Word 版翻译报告（.docx）。"""
    if docx is None:
        raise FileParseError("缺少 python-docx 依赖，请先执行 pip install python-docx")

    from docx.shared import Pt
    from docx.oxml.ns import qn

    doc = docx.Document()
    # 设置正文基础字体（中文可正常显示）
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(11)

    lang_names = SUPPORTED_LANGS
    lang_name = lang_names.get(target_lang, target_lang)
    date_str = time.strftime("%Y-%m-%d")

    title = doc.add_heading("", level=0)
    run = title.add_run("翻译报告_" + lang_name + "_" + date_str)
    run.font.name = "Calibri"

    doc.add_heading("目标语言：" + lang_name, level=2)

    doc.add_heading("一、原文", level=1)
    for line in (original or "").split("\n"):
        doc.add_paragraph(line)

    doc.add_heading("二、译文", level=1)
    for line in (translated or "").split("\n"):
        doc.add_paragraph(line)

    doc.add_heading("三、术语校对汇总", level=1)
    if not errors:
        doc.add_paragraph("本次翻译未发现术语异常。")
    else:
        table = doc.add_table(rows=1, cols=3)
        table.style = "Table Grid"
        hdr = table.rows[0].cells
        hdr[0].text = "中文术语"
        hdr[1].text = "状态"
        hdr[2].text = "标准译法"
        for err in errors:
            row = table.add_row().cells
            row[0].text = err.get("zh", "")
            if err.get("missing"):
                row[1].text = "缺失"
                row[2].text = "请在术语库中补充"
            else:
                row[1].text = "不匹配"
                row[2].text = err.get("en") or ""

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf


@app.route("/api/export/word", methods=["POST"])
def api_export_word():
    """导出 Word 翻译报告。"""
    data = request.get_json(silent=True) or {}
    original = data.get("original") or ""
    translated = data.get("translated") or ""
    target_lang = data.get("target_lang") or "en"
    errors = data.get("errors") or []
    if target_lang not in SUPPORTED_LANGS:
        return jsonify(error="不支持的目标语言：" + target_lang), 400
    if not original and not translated:
        return jsonify(error="暂无可导出的翻译结果"), 400

    try:
        buf = build_word_report(original, translated, target_lang, errors)
    except FileParseError as e:
        return jsonify(error=str(e)), 400
    except Exception as e:
        return jsonify(error="Word 导出失败：" + str(e)), 500

    lang_name = SUPPORTED_LANGS.get(target_lang, target_lang)
    filename = "翻译报告_" + lang_name + "_" + time.strftime("%Y-%m-%d") + ".docx"
    return send_file(
        buf,
        as_attachment=True,
        download_name=filename,
        mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    )


@app.errorhandler(413)
def too_large(e):
    return jsonify(error="文件过大：单个文件不能超过 16MB"), 413


if __name__ == "__main__":
    print("=" * 56)
    print("汽车出口业务专用翻译工具已启动")
    print("浏览器将自动打开：http://127.0.0.1:5000")
    print("按 Ctrl+C 停止服务")
    print("=" * 56)
    # 启动后自动打开默认浏览器（等待 1 秒，确保 Flask 已监听）
    threading.Timer(1.0, lambda: webbrowser.open("http://127.0.0.1:5000/?v=3")).start()
    # 使用 debug=False，避免 Windows 下 reloader 造成输出混乱/端口占用
    app.run(host="127.0.0.1", port=5000, debug=False)
