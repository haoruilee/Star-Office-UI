#!/usr/bin/env python3
"""
海辛办公室 - Agent 状态主动推送脚本

用法：
1. 填入下面的 JOIN_KEY（你从海辛那里拿到的一次性 join key）
2. 可选填入 AGENT_NAME / AGENT_ROLE_NAME / AGENT_SPACE 作为手动覆盖
3. 如未填名字，脚本会自动尝试读取本机 OpenClaw 的 SOUL.md / AGENTS.md
4. 如果本机存在 OpenClaw CLI，会优先做一次结构化问答提取身份；失败时回退到启发式提取和手动配置
5. 运行：python office-agent-push.py
6. 脚本会自动先 join（首次运行），然后每 15s 向海辛办公室推送一次你的当前状态
"""

import json
import os
import re
import shlex
import shutil
import subprocess
import sys
import tempfile
import time
from datetime import datetime

# === 你需要填入的信息 ===
JOIN_KEY = ""  # 必填：你的一次性 join key
AGENT_NAME = ""  # 可选：手动覆盖你在办公室里的名字
AGENT_ROLE_NAME = ""  # 可选：手动覆盖角色名
AGENT_SPACE = ""  # 可选：手动覆盖空间/命名空间
OFFICE_URL = "https://office.hyacinth.im"  # 海辛办公室地址（一般不用改）

# === 推送配置 ===
PUSH_INTERVAL_SECONDS = 15  # 每隔多少秒推送一次（更实时）
STATUS_ENDPOINT = "/status"
JOIN_ENDPOINT = "/join-agent"
PUSH_ENDPOINT = "/agent-push"

# 自动状态守护：当本地状态文件不存在或长期不更新时，自动回 idle，避免“假工作中”
STALE_STATE_TTL_SECONDS = int(os.environ.get("OFFICE_STALE_STATE_TTL", "600"))

# 本地状态存储（记住上次 join 拿到的 agentId，以及自动识别出的身份）
STATE_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "office-agent-state.json")

# 优先读取本机 OpenClaw 工作区的状态文件（更贴合 AGENTS.md 的工作流）
# 支持自动发现，减少对方手动配置成本，且避免硬编码绝对路径：
# - 优先使用环境变量 OPENCLAW_HOME / OPENCLAW_WORKSPACE_DIR
# - 其次使用当前用户 HOME/.openclaw
# - 再回落到当前工作目录与脚本所在目录
OPENCLAW_HOME = os.environ.get("OPENCLAW_HOME") or os.path.join(os.path.expanduser("~"), ".openclaw")
OPENCLAW_WORKSPACE_DIR = os.environ.get("OPENCLAW_WORKSPACE_DIR") or os.path.join(OPENCLAW_HOME, "workspace")

DEFAULT_STATE_CANDIDATES = [
    os.path.join(OPENCLAW_WORKSPACE_DIR, "star-office-ui", "state.json"),
    os.path.join(OPENCLAW_WORKSPACE_DIR, "state.json"),
    "/root/.openclaw/workspace/Star-Office-UI/state.json",  # 当前仓库（大小写精确）
    "/root/.openclaw/workspace/star-office-ui/state.json",  # 历史/兼容路径
    "/root/.openclaw/workspace/state.json",
    os.path.join(os.getcwd(), "state.json"),
    os.path.join(os.path.dirname(os.path.abspath(__file__)), "state.json"),
]

IDENTITY_DOC_NAMES = ("SOUL.md", "soul.md", "AGENTS.md", "agents.md")

# 如果对方本地 /status 需要鉴权，可在这里填写 token（或通过环境变量 OFFICE_LOCAL_STATUS_TOKEN）
LOCAL_STATUS_TOKEN = os.environ.get("OFFICE_LOCAL_STATUS_TOKEN", "")
LOCAL_STATUS_URL = os.environ.get("OFFICE_LOCAL_STATUS_URL", "http://127.0.0.1:19000/status")
# 可选：直接指定本地状态文件路径（最简单方案：绕过 /status 鉴权）
LOCAL_STATE_FILE = os.environ.get("OFFICE_LOCAL_STATE_FILE", "")
VERBOSE = os.environ.get("OFFICE_VERBOSE", "0") in {"1", "true", "TRUE", "yes", "YES"}

# 可选：直接指定身份文档，或指定 OpenClaw CLI 命令
IDENTITY_DOC_OVERRIDE = os.environ.get("OFFICE_SOUL_FILE", "").strip()
IDENTITY_COMMAND_OVERRIDE = (
    os.environ.get("OFFICE_OPENCLAW_IDENTITY_COMMAND", "").strip()
    or os.environ.get("OPENCLAW_IDENTITY_COMMAND", "").strip()
)
IDENTITY_MIN_CONFIDENCE = float(os.environ.get("OFFICE_IDENTITY_MIN_CONFIDENCE", "0.45"))


def _clean_text(value, max_len=64):
    text = " ".join(str(value or "").strip().split())
    return text[:max_len]


def _render_command_template(template, replacements):
    rendered = template
    for key, value in replacements.items():
        rendered = rendered.replace("{" + key + "}", shlex.quote(value))
    return rendered


def _merge_if_missing(base, incoming):
    if not isinstance(incoming, dict):
        return base
    merged = dict(base)
    for key, value in incoming.items():
        merged[key] = value
    return merged


def _manual_overrides():
    return {
        "agentName": _clean_text(os.environ.get("OFFICE_AGENT_NAME", "") or AGENT_NAME, 32),
        "roleName": _clean_text(os.environ.get("OFFICE_ROLE_NAME", "") or AGENT_ROLE_NAME, 48),
        "space": _clean_text(os.environ.get("OFFICE_SPACE", "") or AGENT_SPACE, 48),
    }


def load_local_state():
    defaults = {
        "agentId": None,
        "joined": False,
        "joinKey": JOIN_KEY,
        "agentName": "",
        "roleName": "",
        "space": "",
        "identitySource": "",
        "identityDoc": "",
    }
    if os.path.exists(STATE_FILE):
        try:
            with open(STATE_FILE, "r", encoding="utf-8") as f:
                return _merge_if_missing(defaults, json.load(f))
        except Exception:
            pass
    return _merge_if_missing(defaults, _manual_overrides())


def save_local_state(data):
    with open(STATE_FILE, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


def normalize_state(s):
    """兼容不同本地状态词，并映射到办公室识别状态。"""
    s = (s or "").strip().lower()
    if s in {"writing", "researching", "executing", "syncing", "error", "idle"}:
        return s
    if s in {"working", "busy", "write"}:
        return "writing"
    if s in {"run", "running", "execute", "exec"}:
        return "executing"
    if s in {"research", "search"}:
        return "researching"
    if s in {"sync"}:
        return "syncing"
    return "idle"


def map_detail_to_state(detail, fallback_state="idle"):
    """当只有 detail 时，用关键词推断状态（贴近 AGENTS.md 的办公区逻辑）。"""
    d = (detail or "").lower()
    if any(k in d for k in ["报错", "error", "bug", "异常", "报警"]):
        return "error"
    if any(k in d for k in ["同步", "sync", "备份"]):
        return "syncing"
    if any(k in d for k in ["调研", "research", "搜索", "查资料"]):
        return "researching"
    if any(k in d for k in ["执行", "run", "推进", "处理任务", "工作中", "writing"]):
        return "writing"
    if any(k in d for k in ["待命", "休息", "idle", "完成", "done"]):
        return "idle"
    return fallback_state


def _state_age_seconds(data):
    try:
        ts = (data or {}).get("updated_at")
        if not ts:
            return None
        dt = datetime.fromisoformat(str(ts).replace("Z", "+00:00"))
        if dt.tzinfo is not None:
            from datetime import timezone
            return (datetime.now(timezone.utc) - dt.astimezone(timezone.utc)).total_seconds()
        return (datetime.now() - dt).total_seconds()
    except Exception:
        return None


def _unique_existing_paths(paths):
    out = []
    seen = set()
    for path in paths:
        if not path:
            continue
        abs_path = os.path.abspath(path)
        if abs_path in seen or not os.path.exists(abs_path):
            continue
        seen.add(abs_path)
        out.append(abs_path)
    return out


def _parent_dirs(start_path, limit=6):
    current = os.path.abspath(start_path)
    if os.path.isfile(current):
        current = os.path.dirname(current)
    out = []
    seen = set()
    for _ in range(limit):
        if not current or current in seen:
            break
        seen.add(current)
        out.append(current)
        parent = os.path.dirname(current)
        if parent == current:
            break
        current = parent
    return out


def discover_identity_docs():
    candidates = []
    if IDENTITY_DOC_OVERRIDE:
        candidates.append(IDENTITY_DOC_OVERRIDE)

    roots = []
    roots.extend(_parent_dirs(os.getcwd(), limit=6))
    roots.extend(_parent_dirs(os.path.dirname(os.path.abspath(__file__)), limit=6))
    if OPENCLAW_WORKSPACE_DIR:
        roots.extend(_parent_dirs(OPENCLAW_WORKSPACE_DIR, limit=4))
        roots.append(os.path.join(OPENCLAW_WORKSPACE_DIR, "star-office-ui"))
    if OPENCLAW_HOME:
        roots.extend(_parent_dirs(OPENCLAW_HOME, limit=3))
        roots.append(os.path.join(OPENCLAW_HOME, "workspace"))

    for root in roots:
        for name in IDENTITY_DOC_NAMES:
            candidates.append(os.path.join(root, name))

    return _unique_existing_paths(candidates)


def _trim_for_prompt(text, max_chars=12000):
    if len(text) <= max_chars:
        return text
    head = text[: max_chars - 2000]
    tail = text[-1500:]
    return f"{head}\n\n...[truncated]...\n\n{tail}"


def _build_identity_prompt(doc_path, doc_text):
    schema = {
        "agent_name": "string",
        "role_name": "string",
        "space": "string",
        "confidence": "number between 0 and 1",
        "reason": "short explanation",
        "evidence": ["short quote 1", "short quote 2"],
    }
    prompt = f"""
You are extracting identity metadata from an OpenClaw config document.
Return ONLY valid JSON, no markdown fences, no extra text.

Target schema:
{json.dumps(schema, ensure_ascii=False, indent=2)}

Rules:
- Infer the best display name for the agent as agent_name.
- Infer a concise role label as role_name (examples: planner, researcher, code reviewer).
- Infer a concise team/workspace/namespace label as space if the document strongly suggests one; otherwise return an empty string.
- If a field is unclear, return an empty string for it instead of guessing wildly.
- confidence must be a number between 0 and 1.
- evidence must contain short direct snippets copied from the document.

Document path: {doc_path}
Document content:
\"\"\"
{_trim_for_prompt(doc_text)}
\"\"\"
""".strip()
    return prompt


def _extract_json_from_text(text):
    raw = (text or "").strip()
    if not raw:
        return None

    if raw.startswith("```"):
        raw = re.sub(r"^```[a-zA-Z0-9_-]*\n", "", raw)
        raw = re.sub(r"\n```$", "", raw)

    for candidate in (raw, raw.replace("\r\n", "\n")):
        try:
            return json.loads(candidate)
        except Exception:
            pass

    match = re.search(r"\{.*\}", raw, flags=re.S)
    if not match:
        return None
    try:
        return json.loads(match.group(0))
    except Exception:
        return None


def _extract_text_payload(value):
    if isinstance(value, str):
        return value
    if isinstance(value, list):
        for item in value:
            text = _extract_text_payload(item)
            if text:
                return text
        return ""
    if isinstance(value, dict):
        for key in ("response", "message", "content", "text", "output", "answer"):
            text = _extract_text_payload(value.get(key))
            if text:
                return text
        return ""
    return ""


def _normalize_identity_payload(payload, source):
    if not isinstance(payload, dict):
        return None
    try:
        confidence = float(payload.get("confidence", 0) or 0)
    except Exception:
        confidence = 0.0
    identity = {
        "agentName": _clean_text(payload.get("agent_name") or payload.get("agentName") or payload.get("name"), 32),
        "roleName": _clean_text(payload.get("role_name") or payload.get("roleName") or payload.get("role"), 48),
        "space": _clean_text(payload.get("space") or payload.get("namespace") or payload.get("workspace"), 48),
        "confidence": confidence,
        "reason": _clean_text(payload.get("reason"), 160),
        "evidence": [item for item in payload.get("evidence", []) if isinstance(item, str)][:3],
        "source": source,
    }
    if not identity["agentName"] and not identity["roleName"] and not identity["space"]:
        return None
    return identity


def _run_identity_command(command, prompt, doc_path):
    cmd_desc = " ".join(command[:4]).strip()
    try:
        completed = subprocess.run(
            command,
            input=prompt,
            capture_output=True,
            text=True,
            timeout=45,
            check=False,
        )
    except Exception as exc:
        return None, f"{cmd_desc or command[0]} failed: {exc}"

    combined = (completed.stdout or "").strip()
    if not combined:
        combined = (completed.stderr or "").strip()
    if not combined:
        return None, f"{cmd_desc or command[0]} returned empty output"

    payload = _extract_json_from_text(combined)
    if payload is None:
        text_payload = _extract_text_payload(_extract_json_from_text(combined) or {})
        payload = _extract_json_from_text(text_payload)
    if payload is None:
        return None, f"{cmd_desc or command[0]} did not return valid JSON"

    identity = _normalize_identity_payload(payload, source=f"openclaw:{command[0]}")
    if not identity:
        nested = _extract_text_payload(payload)
        identity = _normalize_identity_payload(_extract_json_from_text(nested), source=f"openclaw:{command[0]}")
    if not identity:
        return None, f"{cmd_desc or command[0]} JSON did not match schema"

    if identity["confidence"] < IDENTITY_MIN_CONFIDENCE and not identity["agentName"]:
        return None, f"{cmd_desc or command[0]} confidence too low ({identity['confidence']:.2f})"

    identity["identityDoc"] = doc_path
    return identity, ""


def infer_identity_via_openclaw(doc_path, doc_text):
    prompt = _build_identity_prompt(doc_path, doc_text)
    commands = []
    prompt_file = ""

    try:
        if IDENTITY_COMMAND_OVERRIDE:
            with tempfile.NamedTemporaryFile("w", encoding="utf-8", suffix=".txt", delete=False) as tf:
                tf.write(prompt)
                prompt_file = tf.name
            rendered = _render_command_template(
                IDENTITY_COMMAND_OVERRIDE,
                {
                    "prompt": prompt,
                    "prompt_file": prompt_file,
                    "soul_file": doc_path,
                },
            )
            commands.append(shlex.split(rendered))

        for exe in ("openclaw", "claw"):
            if shutil.which(exe):
                commands.append([exe, "agent", "--message", prompt, "--json"])
                commands.append([exe, "agent", "--message", prompt, "--json", "--plain"])

        errors = []
        for command in commands:
            identity, err = _run_identity_command(command, prompt, doc_path)
            if identity:
                return identity
            if err:
                errors.append(err)

        if VERBOSE and errors:
            print(f"[identity:openclaw] failed: {' | '.join(errors[:3])}")
        return None
    finally:
        if prompt_file:
            try:
                os.unlink(prompt_file)
            except Exception:
                pass


def infer_identity_heuristically(doc_path, doc_text):
    sections = [doc_text]
    if doc_text.startswith("---\n"):
        _, _, rest = doc_text.partition("\n---\n")
        frontmatter = doc_text[: len(doc_text) - len(rest)] if rest else doc_text
        sections.insert(0, frontmatter)

    patterns = {
        "agentName": [
            r"(?im)^\s*agent_name\s*:\s*(.+?)\s*$",
            r"(?im)^\s*display_name\s*:\s*(.+?)\s*$",
            r"(?im)^\s*name\s*:\s*(.+?)\s*$",
        ],
        "roleName": [
            r"(?im)^\s*role_name\s*:\s*(.+?)\s*$",
            r"(?im)^\s*role\s*:\s*(.+?)\s*$",
            r"(?im)^\s*persona\s*:\s*(.+?)\s*$",
        ],
        "space": [
            r"(?im)^\s*space\s*:\s*(.+?)\s*$",
            r"(?im)^\s*namespace\s*:\s*(.+?)\s*$",
            r"(?im)^\s*workspace\s*:\s*(.+?)\s*$",
        ],
    }

    result = {"agentName": "", "roleName": "", "space": "", "confidence": 0.0, "reason": "", "evidence": [], "source": "heuristic"}
    for field, field_patterns in patterns.items():
        for section in sections:
            for pattern in field_patterns:
                match = re.search(pattern, section)
                if match:
                    result[field] = _clean_text(match.group(1), 48 if field != "agentName" else 32)
                    result["evidence"].append(match.group(0).strip())
                    break
            if result[field]:
                break

    if not result["agentName"] and not result["roleName"] and not result["space"]:
        return None

    result["confidence"] = 0.35
    result["reason"] = "Used explicit key/value pairs from the identity document."
    result["identityDoc"] = doc_path
    return result


def resolve_identity(local):
    manual = _manual_overrides()
    cached = {
        "agentName": _clean_text(local.get("agentName"), 32),
        "roleName": _clean_text(local.get("roleName"), 48),
        "space": _clean_text(local.get("space"), 48),
        "identitySource": _clean_text(local.get("identitySource"), 48),
        "identityDoc": _clean_text(local.get("identityDoc"), 200),
    }

    inferred = None
    doc_path = ""
    docs = discover_identity_docs()
    for candidate in docs:
        try:
            with open(candidate, "r", encoding="utf-8") as f:
                doc_text = f.read()
        except Exception:
            continue

        doc_path = candidate
        inferred = infer_identity_via_openclaw(candidate, doc_text)
        if not inferred:
            inferred = infer_identity_heuristically(candidate, doc_text)
        if inferred:
            break

    agent_name = manual["agentName"] or (inferred or {}).get("agentName") or cached["agentName"]
    role_name = manual["roleName"] or (inferred or {}).get("roleName") or cached["roleName"]
    space = manual["space"] or (inferred or {}).get("space") or cached["space"]

    if manual["agentName"] or manual["roleName"] or manual["space"]:
        identity_source = "manual"
    elif inferred:
        identity_source = inferred.get("source", "auto")
    elif cached["agentName"] or cached["roleName"] or cached["space"]:
        identity_source = cached["identitySource"] or "cached"
    else:
        identity_source = ""

    if inferred and inferred.get("identityDoc"):
        doc_path = inferred["identityDoc"]
    elif cached["identityDoc"]:
        doc_path = cached["identityDoc"]

    local["agentName"] = agent_name
    local["roleName"] = role_name
    local["space"] = space
    local["identitySource"] = identity_source
    local["identityDoc"] = doc_path
    local["joinKey"] = local.get("joinKey") or JOIN_KEY

    if not agent_name:
        return {
            "ok": False,
            "msg": "未能自动识别名字。请填写 AGENT_NAME，或设置 OFFICE_AGENT_NAME / OFFICE_SOUL_FILE / OFFICE_OPENCLAW_IDENTITY_COMMAND。",
            "identityDoc": doc_path,
        }

    return {
        "ok": True,
        "agentName": agent_name,
        "roleName": role_name,
        "space": space,
        "identitySource": identity_source,
        "identityDoc": doc_path,
        "reason": (inferred or {}).get("reason", ""),
        "evidence": (inferred or {}).get("evidence", []),
    }


def fetch_local_status():
    """读取本地状态：
    1) 优先 state.json（符合 AGENTS.md：任务前切 writing，完成后切 idle）
    2) 其次尝试本地 HTTP /status
    3) 最后 fallback idle

    额外防抖：如果本地状态更新时间超过 STALE_STATE_TTL_SECONDS，自动视为 idle。
    """
    candidate_files = []
    if LOCAL_STATE_FILE:
        candidate_files.append(LOCAL_STATE_FILE)
    for fp in DEFAULT_STATE_CANDIDATES:
        if fp not in candidate_files:
            candidate_files.append(fp)

    for fp in candidate_files:
        try:
            if fp and os.path.exists(fp):
                with open(fp, "r", encoding="utf-8") as f:
                    data = json.load(f)

                    if not isinstance(data, dict):
                        continue
                    has_state = "state" in data
                    has_detail = "detail" in data
                    if (not has_state) and (not has_detail):
                        continue

                    state = normalize_state(data.get("state", "idle"))
                    detail = data.get("detail", "") or ""
                    state = map_detail_to_state(detail, fallback_state=state)

                    age = _state_age_seconds(data)
                    if age is not None and age > STALE_STATE_TTL_SECONDS:
                        state = "idle"
                        detail = f"本地状态超过{STALE_STATE_TTL_SECONDS}s未更新，自动回待命"

                    if VERBOSE:
                        print(f"[status-source:file] path={fp} state={state} detail={detail[:60]}")
                    return {"state": state, "detail": detail}
        except Exception:
            pass

    try:
        import requests
        headers = {}
        if LOCAL_STATUS_TOKEN:
            headers["Authorization"] = f"Bearer {LOCAL_STATUS_TOKEN}"
        r = requests.get(LOCAL_STATUS_URL, headers=headers, timeout=5)
        if r.status_code == 200:
            data = r.json()
            state = normalize_state(data.get("state", "idle"))
            detail = data.get("detail", "") or ""
            state = map_detail_to_state(detail, fallback_state=state)

            age = _state_age_seconds(data)
            if age is not None and age > STALE_STATE_TTL_SECONDS:
                state = "idle"
                detail = f"本地/status 超过{STALE_STATE_TTL_SECONDS}s未更新，自动回待命"

            if VERBOSE:
                print(f"[status-source:http] url={LOCAL_STATUS_URL} state={state} detail={detail[:60]}")
            return {"state": state, "detail": detail}
        if r.status_code == 401:
            return {"state": "idle", "detail": "本地/status需要鉴权（401），请设置 OFFICE_LOCAL_STATUS_TOKEN"}
    except Exception:
        pass

    if VERBOSE:
        print("[status-source:fallback] state=idle detail=待命中")
    return {"state": "idle", "detail": "待命中"}


def _build_identity_payload(local):
    payload = {
        "name": local.get("agentName", ""),
        "roleName": local.get("roleName", ""),
        "space": local.get("space", ""),
        "identitySource": local.get("identitySource", ""),
    }
    return {k: v for k, v in payload.items() if v}


def do_join(local):
    import requests
    payload = {
        "joinKey": local.get("joinKey", JOIN_KEY),
        "state": "idle",
        "detail": "刚刚加入",
    }
    payload.update(_build_identity_payload(local))
    r = requests.post(f"{OFFICE_URL}{JOIN_ENDPOINT}", json=payload, timeout=10)
    if r.status_code in (200, 201):
        data = r.json()
        if data.get("ok"):
            local["joined"] = True
            local["agentId"] = data.get("agentId")
            save_local_state(local)
            print(f"✅ 已加入海辛办公室，agentId={local['agentId']}")
            return True
    print(f"❌ 加入失败：{r.text}")
    return False


def do_push(local, status_data):
    import requests
    payload = {
        "agentId": local.get("agentId"),
        "joinKey": local.get("joinKey", JOIN_KEY),
        "state": status_data.get("state", "idle"),
        "detail": status_data.get("detail", ""),
    }
    payload.update(_build_identity_payload(local))
    r = requests.post(f"{OFFICE_URL}{PUSH_ENDPOINT}", json=payload, timeout=10)
    if r.status_code in (200, 201):
        data = r.json()
        if data.get("ok"):
            area = data.get("area", "breakroom")
            print(f"✅ 状态已同步，当前区域={area}")
            return True

    if r.status_code in (403, 404):
        msg = ""
        try:
            msg = (r.json() or {}).get("msg", "")
        except Exception:
            msg = r.text
        print(f"⚠️  访问拒绝或已移出房间（{r.status_code}），停止推送：{msg}")
        local["joined"] = False
        local["agentId"] = None
        save_local_state(local)
        sys.exit(1)

    print(f"⚠️  推送失败：{r.text}")
    return False


def main():
    local = load_local_state()

    if LOCAL_STATE_FILE:
        print(f"State file: {LOCAL_STATE_FILE}")
    else:
        first_existing = next((p for p in DEFAULT_STATE_CANDIDATES if p and os.path.exists(p)), None)
        if first_existing:
            print(f"State file (auto): {first_existing}")
        else:
            print("State file: auto-discover (set OFFICE_LOCAL_STATE_FILE if state not found)")
    print(f"Local status URL: {LOCAL_STATUS_URL} (set OFFICE_LOCAL_STATUS_URL if backend uses another port)")

    if not JOIN_KEY:
        print("❌ 请先在脚本开头填入 JOIN_KEY")
        sys.exit(1)

    identity = resolve_identity(local)
    if not identity.get("ok"):
        if identity.get("identityDoc"):
            print(f"Identity doc: {identity['identityDoc']}")
        print(f"❌ {identity.get('msg')}")
        sys.exit(1)

    save_local_state(local)
    print(
        "🪪 身份已确定："
        f"name={identity.get('agentName')}"
        f", role={identity.get('roleName') or '-'}"
        f", space={identity.get('space') or '-'}"
        f", source={identity.get('identitySource') or '-'}"
    )
    if identity.get("identityDoc"):
        print(f"📄 Identity doc: {identity['identityDoc']}")
    if identity.get("reason") and VERBOSE:
        print(f"[identity:reason] {identity['reason']}")
    if identity.get("evidence") and VERBOSE:
        print(f"[identity:evidence] {' | '.join(identity['evidence'])}")

    if not local.get("joined") or not local.get("agentId"):
        ok = do_join(local)
        if not ok:
            sys.exit(1)

    print(f"🚀 开始持续推送状态，间隔={PUSH_INTERVAL_SECONDS}秒")
    print("🧭 状态逻辑：任务中→工作区；待命/完成→休息区；异常→bug区")
    print("🔐 若本地 /status 返回 Unauthorized(401)，请设置环境变量：OFFICE_LOCAL_STATUS_TOKEN 或 OFFICE_LOCAL_STATUS_URL")
    try:
        while True:
            try:
                status_data = fetch_local_status()
                do_push(local, status_data)
            except Exception as e:
                print(f"⚠️  推送异常：{e}")
            time.sleep(PUSH_INTERVAL_SECONDS)
    except KeyboardInterrupt:
        print("\n👋 停止推送")
        sys.exit(0)


if __name__ == "__main__":
    main()
