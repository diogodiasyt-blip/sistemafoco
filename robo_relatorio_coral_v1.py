from __future__ import annotations

import getpass
import os
import queue
import re
import socket
import subprocess
import tempfile
import threading
import time
from dataclasses import dataclass
from datetime import datetime, timedelta, timezone
from zoneinfo import ZoneInfo, ZoneInfoNotFoundError
from pathlib import Path
from tkinter import filedialog, messagebox

import customtkinter as ctk
import pandas as pd
import requests
from PIL import Image


APP_TITLE = "Robo de Relatorio Coral"
APP_GEOMETRY = "660x470"

URL_VALIDACAO = "https://raw.githubusercontent.com/diogodiasyt-blip/validacaofoco/refs/heads/main/chave"
URL_PING_ABERTURA = "https://docs.google.com/forms/d/e/1FAIpQLScmxNbTO-vXw0LEOKIyEhSpIl9aTbw8x5hnEI5VY2eVMRh5gQ/formResponse"
URL_CORAL = "https://coral.aluguefoco.com.br/login"
URL_DASHBOARD_POS_LOGIN = "https://coral.aluguefoco.com.br/precificacao/dashboard"
URL_RELATORIOS = "https://coral.aluguefoco.com.br/relatorios"
CORAL_USERNAME = os.getenv("FOCO_CORAL_USERNAME", "codp")
CORAL_PASSWORD = os.getenv("FOCO_CORAL_PASSWORD", "Foco@2026")

XPATH_LOGIN = "/html/body/foco-app/div[1]/foco-login/div/div/div/div/div[2]/form/div[1]/input"
XPATH_SENHA = "/html/body/foco-app/div[1]/foco-login/div/div/div/div/div[2]/form/div[2]/input"
XPATH_ENTRAR = "/html/body/foco-app/div[1]/foco-login/div/div/div/div/div[2]/form/button"
XPATH_GERAR_RELATORIO = "/html/body/foco-app/div[1]/foco-analytics-home/div/div/div/div/div/div/div[2]/div[1]/div[3]/button/span"
REPORT_NAME = "Relatório Eficiência Brokers Financeiro"

MAIN_BG = "#f6f4f1"
CARD_BG = "#ffffff"
CARD_BORDER = "#eadfdb"
PRIMARY_TEXT = "#d81919"
MUTED_TEXT = "#5c5c5c"
BUTTON_BG = "#ef1a14"
BUTTON_ACTIVE_BG = "#c91410"
SOFT_RED = "#fff1f0"
SUCCESS_GREEN = "#0f8a4b"
WARNING_ORANGE = "#b96a10"


@dataclass
class ConversionResult:
    source_csv: Path
    output_xlsx: Path
    rows: int
    columns: int


def resolve_logo_candidates() -> list[Path]:
    candidates: list[Path] = []
    env_logo = os.environ.get("FOCO_LOGO_PNG", "").strip()
    env_assets = os.environ.get("FOCO_ASSETS_DIR", "").strip()
    if env_logo:
        candidates.append(Path(env_logo))
    if env_assets:
        candidates.append(Path(env_assets) / "logo.png")

    base_dir = Path(__file__).resolve().parent
    candidates.append(base_dir.parent / "assets" / "logo.png")
    candidates.append(Path.cwd() / "DESENVOLVIMENTO" / "assets" / "logo.png")
    candidates.append(Path.cwd() / "assets" / "logo.png")
    return candidates


def get_desktop_dir() -> Path:
    """Detecta automaticamente a Área de Trabalho real do usuário (mesmo com OneDrive personalizado)"""
    user_profile = Path(os.environ.get("USERPROFILE", str(Path.home())))
    
    candidates: list[Path] = []

    # 1. Tentativa via variáveis de ambiente (mais confiável)
    for env_var in ("OneDriveCommercial", "OneDrive", "OneDriveConsumer"):
        onedrive_path = os.environ.get(env_var)
        if onedrive_path:
            onedrive = Path(onedrive_path)
            candidates.extend([
                onedrive / "Desktop",
                onedrive / "Área de Trabalho",
            ])

    # 2. Busca inteligente por pastas OneDrive no perfil do usuário
    try:
        for item in user_profile.iterdir():
            if item.is_dir() and item.name.startswith("OneDrive"):
                candidates.extend([
                    item / "Desktop",
                    item / "Área de Trabalho",
                ])
    except Exception:
        pass  # se der erro na listagem, ignora

    # 3. Pastas locais tradicionais (fallback)
    candidates.extend([
        user_profile / "Desktop",
        user_profile / "Área de Trabalho",
        Path.home() / "Desktop",
        Path.home() / "Área de Trabalho",
    ])

    # Remove duplicatas preservando ordem
    seen = set()
    unique_candidates = []
    for path in candidates:
        resolved = path.resolve()
        if resolved not in seen:
            seen.add(resolved)
            unique_candidates.append(path)

    # Testa qual existe e retorna a primeira válida
    for candidate in unique_candidates:
        if candidate.exists():
            return candidate

    # Último fallback
    return user_profile / "Desktop"


def parse_ptbr_date(value: str) -> datetime:
    return datetime.strptime(value.strip(), "%d/%m/%Y")


def format_output_name(start_date: str, end_date: str) -> str:
    start_safe = parse_ptbr_date(start_date).strftime("%Y%m%d")
    end_safe = parse_ptbr_date(end_date).strftime("%Y%m%d")
    timestamp = datetime.now().strftime("%H%M%S")
    return f"Relatorio_Coral_{start_safe}_a_{end_safe}_{timestamp}.xlsx"


def read_coral_csv(csv_path: Path) -> pd.DataFrame:
    errors: list[str] = []
    for encoding in ("utf-8-sig", "utf-8", "latin1"):
        try:
            dataframe = pd.read_csv(csv_path, sep=",", decimal=".", encoding=encoding, dtype=str)
            return normalize_numeric_columns(dataframe)
        except Exception as exc:
            errors.append(f"{encoding}: {exc}")
    raise RuntimeError("Nao foi possivel ler o CSV exportado pelo Coral. " + " | ".join(errors))


def normalize_numeric_columns(dataframe: pd.DataFrame) -> pd.DataFrame:
    numeric_pattern = re.compile(r"^-?\d+(\.\d+)?$")
    result = dataframe.copy()
    for column in result.columns:
        if not pd.api.types.is_object_dtype(result[column]):
            continue
        values = result[column].dropna().astype(str).str.strip()
        if values.empty:
            continue
        sample = values.head(50)
        numeric_like = sample.map(lambda item: bool(numeric_pattern.fullmatch(item))).mean()
        if numeric_like >= 0.9:
            result[column] = pd.to_numeric(result[column], errors="coerce")
    return result


def convert_coral_csv_to_xlsx(csv_path: Path, output_dir: Path, start_date: str, end_date: str) -> ConversionResult:
    if not csv_path.exists():
        raise FileNotFoundError(f"CSV nao encontrado: {csv_path}")

    dataframe = read_coral_csv(csv_path)
    output_dir.mkdir(parents=True, exist_ok=True)
    output_path = output_dir / format_output_name(start_date, end_date)
    dataframe.to_excel(output_path, index=False)
    return ConversionResult(
        source_csv=csv_path,
        output_xlsx=output_path,
        rows=len(dataframe),
        columns=len(dataframe.columns),
    )


CORAL_API_BASE_URL = "https://servicescoral.aluguefoco.com.br"
CORAL_REPORT_KEY = "finance-brokers-efficiency"
HUMAN_CHECK_AUTH_TIMEOUT_SECONDS = 300

_JWT_PATTERN = re.compile(r"eyJ[A-Za-z0-9_-]{10,}\.[A-Za-z0-9_-]{10,}\.[A-Za-z0-9_-]{10,}")

_INSTALL_AUTH_CAPTURE_JS = """
(() => {
  if (window.__focoAuthCaptureInstalled) return;
  window.__focoAuthCaptureInstalled = true;
  window.__focoCapturedToken = null;
  const jwtRe = /eyJ[A-Za-z0-9_-]{10,}\\.[A-Za-z0-9_-]{10,}\\.[A-Za-z0-9_-]{10,}/;

  const inspectValue = (val) => {
    if (!val || window.__focoCapturedToken) return;
    const text = typeof val === 'string' ? val : JSON.stringify(val);
    const match = text && text.match(jwtRe);
    if (match) window.__focoCapturedToken = match[0];
  };

  if (window.fetch) {
    const origFetch = window.fetch;
    window.fetch = function(input, init) {
      try {
        const hdrs = init && init.headers;
        if (hdrs) {
          if (typeof hdrs.get === 'function') inspectValue(hdrs.get('Authorization') || hdrs.get('authorization'));
          else inspectValue(hdrs.Authorization || hdrs.authorization);
        }
      } catch (e) {}
      return origFetch.apply(this, arguments).then((resp) => {
        try {
          const url = typeof input === 'string' ? input : (input && input.url) || '';
          if (url.includes('/api/auth/login') && resp && resp.ok) {
            resp.clone().text().then(inspectValue).catch(() => {});
          }
        } catch (e) {}
        return resp;
      });
    };
  }

  const origSetHeader = XMLHttpRequest.prototype.setRequestHeader;
  XMLHttpRequest.prototype.setRequestHeader = function(name, value) {
    try {
      if (String(name || '').toLowerCase() === 'authorization') inspectValue(value);
    } catch (e) {}
    return origSetHeader.apply(this, arguments);
  };

  const origOpen = XMLHttpRequest.prototype.open;
  XMLHttpRequest.prototype.open = function(method, url) {
    this.__focoUrl = String(url || '');
    return origOpen.apply(this, arguments);
  };

  const origSend = XMLHttpRequest.prototype.send;
  XMLHttpRequest.prototype.send = function() {
    this.addEventListener('load', function() {
      try {
        if ((this.__focoUrl || '').includes('/api/auth/login') && this.status >= 200 && this.status < 300) {
          inspectValue(this.responseText);
        }
      } catch (e) {}
    });
    return origSend.apply(this, arguments);
  };
})();
"""

_READ_CAPTURED_TOKEN_JS = """
return (() => {
  const cleanToken = (val) => {
    if (typeof val !== 'string') return null;
    const t = val.trim().replace(/^Bearer\\s+/i, '').trim();
    return t.length >= 8 ? t : null;
  };
  if (window.__focoCapturedToken) {
    const t = cleanToken(String(window.__focoCapturedToken));
    if (t) return t;
  }
  try {
    const rawUser = window.localStorage && window.localStorage.getItem('user');
    if (rawUser) {
      const parsedUser = JSON.parse(rawUser);
      if (parsedUser && typeof parsedUser.token === 'string') {
        const t = cleanToken(parsedUser.token);
        if (t) return t;
      }
    }
  } catch (e) {}
  const jwtRe = /eyJ[A-Za-z0-9_-]{10,}\\.[A-Za-z0-9_-]{10,}\\.[A-Za-z0-9_-]{10,}/;
  const extractFromObj = (obj) => {
    if (!obj || typeof obj !== 'object') return null;
    for (const [k, v] of Object.entries(obj)) {
      if (typeof v === 'string') {
        const m = v.match(jwtRe);
        if (m) return m[0];
        if (/token|jwt|bearer/i.test(k)) {
          const t = cleanToken(v);
          if (t) return t;
        }
      } else if (v && typeof v === 'object') {
        const nested = extractFromObj(v);
        if (nested) return nested;
      }
    }
    return null;
  };
  const stores = [window.localStorage, window.sessionStorage];
  for (const store of stores) {
    try {
      for (let i = 0; i < store.length; i++) {
        const key = String(store.key(i) || '');
        const val = store.getItem(key);
        if (!val) continue;
        const m = String(val).match(jwtRe);
        if (m) return m[0];
        if (/token|auth|session|user|coral/i.test(key)) {
          try {
            const parsed = JSON.parse(val);
            const found = extractFromObj(parsed);
            if (found) return found;
          } catch (e) {
            if (/token/i.test(key)) {
              const t = cleanToken(val.replace(/^"|"$/g, ''));
              if (t) return t;
            }
          }
        }
      }
    } catch (e) {}
  }
  return null;
})();
"""

_CAPTURE_BEARER_HEADER_JS = """
(() => {
  if (window.__focoBearerHookInstalled) return;
  window.__focoBearerHookInstalled = true;
  window.__focoCapturedToken = window.__focoCapturedToken || null;
  window.__focoSeenHeaders = window.__focoSeenHeaders || [];
  const jwtRe = /eyJ[A-Za-z0-9_-]{10,}\\.[A-Za-z0-9_-]{10,}\\.[A-Za-z0-9_-]{10,}/;
  const saveAuth = (name, val) => {
    try {
      if (name && window.__focoSeenHeaders.indexOf(String(name)) === -1 && window.__focoSeenHeaders.length < 30) {
        window.__focoSeenHeaders.push(String(name));
      }
    } catch (e) {}
    if (!val || window.__focoCapturedToken) return;
    const text = String(val).trim();
    const jm = text.match(jwtRe);
    if (jm) {
      window.__focoCapturedToken = jm[0];
      return;
    }
    if (/auth|token/i.test(String(name || '')) || /^Bearer\\s+/i.test(text)) {
      const token = text.replace(/^Bearer\\s+/i, '').trim();
      if (token.length >= 8) {
        window.__focoCapturedToken = token;
      }
    }
  };
  if (window.fetch) {
    const origFetch = window.fetch;
    window.fetch = function(input, init) {
      try {
        const h = init && init.headers;
        if (h) {
          if (typeof h.forEach === 'function') h.forEach((v, k) => saveAuth(k, v));
          else if (Array.isArray(h)) h.forEach((p) => p && saveAuth(p[0], p[1]));
          else Object.entries(h).forEach(([k, v]) => saveAuth(k, v));
        }
      } catch (e) {}
      return origFetch.apply(this, arguments);
    };
  }
  const origSetHeader = XMLHttpRequest.prototype.setRequestHeader;
  XMLHttpRequest.prototype.setRequestHeader = function(name, value) {
    saveAuth(name, value);
    return origSetHeader.apply(this, arguments);
  };
})();
"""


class ReportCancelled(Exception):
    pass


def _is_human_check_response(response) -> bool:
    if getattr(response, "status_code", None) != 403:
        return False
    try:
        payload = response.json()
        data = payload.get("data") if isinstance(payload, dict) else None
        if isinstance(data, dict) and str(data.get("code", "")).strip() == "HumanCheckRequired":
            return True
    except Exception:
        pass
    try:
        text = getattr(response, "text", "") or ""
        if "HumanCheckRequired" in text or "Human verification required" in text:
            return True
    except Exception:
        pass
    return False


def _find_local_browser_executable() -> str:
    candidates = [
        os.path.join(os.environ.get("PROGRAMFILES", ""), "Google", "Chrome", "Application", "chrome.exe"),
        os.path.join(os.environ.get("PROGRAMFILES(X86)", ""), "Google", "Chrome", "Application", "chrome.exe"),
        os.path.join(os.environ.get("LOCALAPPDATA", ""), "Google", "Chrome", "Application", "chrome.exe"),
        os.path.join(os.environ.get("PROGRAMFILES(X86)", ""), "Microsoft", "Edge", "Application", "msedge.exe"),
        os.path.join(os.environ.get("PROGRAMFILES", ""), "Microsoft", "Edge", "Application", "msedge.exe"),
    ]
    for path in candidates:
        if path and os.path.exists(path):
            return path
    raise RuntimeError("Google Chrome ou Microsoft Edge nao encontrado neste computador.")


def _find_free_local_port() -> int:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as sock:
        sock.bind(("127.0.0.1", 0))
        return int(sock.getsockname()[1])


def authenticate_coral_in_browser(
    *,
    login: str | None = None,
    password: str | None = None,
    log=lambda message: None,
    should_stop=lambda: False,
    timeout_seconds: int = HUMAN_CHECK_AUTH_TIMEOUT_SECONDS,
    previous_token: str = "",
) -> dict[str, object]:
    """Abre o Chrome real do Windows (sem Selenium/chromedriver durante o login) para o operador
    fazer o login normalmente no Coral; assim que sair da tela /login, captura o token Bearer
    e cookies da sessao autenticada e fecha o navegador."""
    try:
        from selenium import webdriver
        from selenium.webdriver.chrome.options import Options as ChromeOptions
    except ImportError as exc:
        raise RuntimeError(
            "Selenium nao disponivel para capturar a sessao apos o login."
        ) from exc

    browser_exe = _find_local_browser_executable()
    debug_port = _find_free_local_port()
    profile_dir = Path(os.environ.get("LOCALAPPDATA", tempfile.gettempdir())) / "SistemaFOCO" / "coral_browser_profile"
    profile_dir.mkdir(parents=True, exist_ok=True)

    cmd = [
        browser_exe,
        f"--remote-debugging-port={debug_port}",
        f"--user-data-dir={profile_dir}",
        "--no-first-run",
        "--no-default-browser-check",
        "--window-size=1100,820",
        "--new-window",
        URL_CORAL,
    ]

    log("Abrindo navegador local para login no Coral...")
    proc = subprocess.Popen(cmd, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    driver = None
    try:
        log("Faca o login normalmente no navegador que abriu. Ele fechara automaticamente apos entrar.")
        deadline = time.monotonic() + max(30, int(timeout_seconds))
        logged_in_url = ""

        # Aguarda o operador concluir o login sem anexar WebDriver nem injetar scripts na tela /login
        while time.monotonic() < deadline:
            if should_stop():
                raise ReportCancelled("Execucao interrompida pelo usuario.")
            if proc.poll() is not None:
                raise RuntimeError("Navegador fechado antes da conclusao do login no Coral.")
            try:
                resp = requests.get(f"http://127.0.0.1:{debug_port}/json/list", timeout=1.5)
                if resp.status_code == 200:
                    pages = resp.json()
                    for page in pages:
                        if not isinstance(page, dict) or page.get("type") != "page":
                            continue
                        url = str(page.get("url") or "")
                        if "coral.aluguefoco.com.br" in url.lower() and "/login" not in url.lower():
                            logged_in_url = url
                            break
                    if logged_in_url:
                        break
            except Exception:
                pass
            time.sleep(0.5)

        if not logged_in_url:
            raise RuntimeError("Tempo esgotado aguardando a conclusao do login no Coral.")

        # Pequena espera para o Angular gravar o token no storage apos redirecionar
        time.sleep(1.0)

        options = ChromeOptions()
        options.add_experimental_option("debuggerAddress", f"127.0.0.1:{debug_port}")
        try:
            driver = webdriver.Chrome(options=options)
        except Exception:
            from selenium.webdriver.chrome.service import Service as ChromeService
            from webdriver_manager.chrome import ChromeDriverManager

            driver = webdriver.Chrome(
                service=ChromeService(ChromeDriverManager().install()),
                options=options,
            )

        # Garante que o driver esta posicionado na aba do Coral
        try:
            for handle in driver.window_handles:
                driver.switch_to.window(handle)
                if "coral.aluguefoco.com.br" in str(driver.current_url or "").lower():
                    break
        except Exception:
            pass

        def _get_all_browser_cookies() -> list[dict]:
            try:
                res = driver.execute_cdp_cmd("Network.getAllCookies", {})
                if isinstance(res, dict) and isinstance(res.get("cookies"), list):
                    return res["cookies"]
            except Exception:
                pass
            try:
                return driver.get_cookies() or []
            except Exception:
                return []

        def _extract_token_from_cookies(cookie_list) -> str | None:
            for item in cookie_list or []:
                if not isinstance(item, dict):
                    continue
                name = str(item.get("name") or "")
                value = str(item.get("value") or "").strip()
                if not value:
                    continue
                match = _JWT_PATTERN.search(value)
                if match:
                    return match.group(0)
                if any(k in name.lower() for k in ("token", "auth", "jwt")) and len(value) > 20:
                    return value.strip('"')
            return None

        prev_tok = str(previous_token or "").strip()
        captured_token = None
        cleared_expired = False
        read_deadline = time.monotonic() + (max(30, int(timeout_seconds)) if prev_tok else 6)
        # 1) Tenta ler direto do storage ou cookies (ignorando previous_token se expirou)
        while time.monotonic() < read_deadline:
            if should_stop():
                raise ReportCancelled("Execucao interrompida pelo usuario.")
            try:
                raw_token = driver.execute_script(_READ_CAPTURED_TOKEN_JS)
                cand = raw_token.strip() if isinstance(raw_token, str) and len(raw_token.strip()) > 15 else None
                if not cand:
                    cand = _extract_token_from_cookies(_get_all_browser_cookies())
                if cand:
                    if prev_tok and cand == prev_tok:
                        if not cleared_expired:
                            cleared_expired = True
                            log("Sessao antiga expirada no navegador. Redirecionando para novo login...")
                            driver.execute_script("try { window.localStorage.removeItem('user'); } catch(e) {}")
                            driver.get(URL_CORAL)
                    else:
                        captured_token = cand
                        break
            except Exception:
                pass
            time.sleep(0.4)

        # 2) Se o storage estiver criptografado/em memoria, captura o header Authorization ao abrir /relatorios ja autenticado
        if not captured_token:
            log("Capturando token Bearer da sessao autenticada...")
            try:
                driver.execute_cdp_cmd(
                    "Page.addScriptToEvaluateOnNewDocument",
                    {"source": _CAPTURE_BEARER_HEADER_JS},
                )
                driver.get(URL_RELATORIOS)
            except Exception:
                pass

            token_deadline = time.monotonic() + 15
            while time.monotonic() < token_deadline:
                if should_stop():
                    raise ReportCancelled("Execucao interrompida pelo usuario.")
                try:
                    raw_token = driver.execute_script(_READ_CAPTURED_TOKEN_JS)
                    if isinstance(raw_token, str) and len(raw_token.strip()) > 15:
                        captured_token = raw_token.strip()
                        break
                except Exception:
                    pass
                time.sleep(0.4)

        if not captured_token:
            diag = ""
            try:
                user_shape = driver.execute_script("""
                    const raw = window.localStorage ? window.localStorage.getItem('user') : null;
                    if (!raw) return 'none';
                    try { return 'json_keys:' + Object.keys(JSON.parse(raw)).join(','); }
                    catch (e) { return 'str_prefix:' + String(raw).slice(0, 12) + '_len:' + String(raw).length; }
                """)
                seen_hdrs = driver.execute_script("return window.__focoSeenHeaders || [];") or []
                all_ck = [f"{c.get('domain')}:{c.get('name')}" for c in _get_all_browser_cookies() if isinstance(c, dict)]
                diag = f" (user={user_shape}; hdrs={seen_hdrs}; all_cookies={all_ck})"
            except Exception:
                pass
            raise RuntimeError(f"Login detectado, mas nao foi possivel localizar o token da sessao no navegador.{diag}")

        try:
            user_agent = str(driver.execute_script("return navigator.userAgent;") or "").strip()
        except Exception:
            user_agent = ""
        cookies = _get_all_browser_cookies()

        log("Login no Coral confirmado! Fechando navegador e continuando via API...")
        return {
            "token": captured_token,
            "user_agent": user_agent,
            "cookies": cookies,
        }
    finally:
        if driver is not None:
            try:
                driver.quit()
            except Exception:
                pass
        if proc.poll() is None:
            try:
                proc.terminate()
                proc.wait(timeout=4)
            except Exception:
                try:
                    proc.kill()
                except Exception:
                    pass


def _apply_browser_session(session, session_data: dict[str, object]) -> dict[str, str]:
    headers: dict[str, str] = {}
    user_agent = str(session_data.get("user_agent") or "").strip()
    if user_agent:
        headers["User-Agent"] = user_agent
    headers["Origin"] = "https://coral.aluguefoco.com.br"
    headers["Referer"] = "https://coral.aluguefoco.com.br/"
    cookies = session_data.get("cookies")
    if isinstance(cookies, list) and hasattr(session, "cookies"):
        for item in cookies:
            if not isinstance(item, dict):
                continue
            name = item.get("name")
            value = item.get("value")
            if name and value is not None:
                try:
                    session.cookies.set(name, str(value), domain=item.get("domain") or ".aluguefoco.com.br")
                except Exception:
                    pass
    return headers


def report_api_params(start_date: str, end_date: str) -> dict[str, str]:
    start, end = parse_ptbr_date(start_date), parse_ptbr_date(end_date)
    if end < start:
        raise ValueError("A data final nao pode ser menor que a data inicial.")
    if (start.year, start.month) != (end.year, end.month):
        raise ValueError("Selecione datas dentro do mesmo mes, como no portal de faturamento.")
    try:
        zone = ZoneInfo("America/Sao_Paulo")
    except ZoneInfoNotFoundError:
        if start.year < 2020:
            raise ValueError("Fuso historico indisponivel para o periodo selecionado.") from None
        zone = timezone(timedelta(hours=-3))
    def iso(value):
        return value.replace(tzinfo=zone).astimezone(timezone.utc).isoformat(timespec="milliseconds").replace("+00:00", "Z")
    return {"periodStart": start.strftime("%Y-%m-%d"), "periodEnd": end.strftime("%Y-%m-%d"),
            "start": iso(start), "end": iso(end)}


def download_coral_report_api(start_date, end_date, download_dir, *, login=None,
                              password=None, log=lambda message: None,
                              should_stop=lambda: False, session_factory=requests.Session,
                              interactive_auth=None, session_cache: dict | None = None):
    params = report_api_params(start_date, end_date)
    def check_stop():
        if should_stop():
            raise ReportCancelled("Execucao interrompida pelo usuario.")
    def raw_request(session, method, path, **kwargs):
        check_stop()
        try:
            response = session.request(method, CORAL_API_BASE_URL + path,
                                       allow_redirects=False, **kwargs)
        except requests.RequestException:
            raise RuntimeError("Coral API: falha de conexao ou tempo limite; tente novamente.") from None
        check_stop()
        return response
    def request(session, method, path, **kwargs):
        response = raw_request(session, method, path, **kwargs)
        if not 200 <= response.status_code < 300:
            raise RuntimeError(f"Coral API: HTTP {response.status_code} na etapa {path.split('/')[2]}.")
        return response
    def json_data(response):
        try:
            return response.json()["data"]
        except (ValueError, KeyError, TypeError):
            raise RuntimeError("Coral API: resposta JSON invalida ou sem data.") from None

    def resolve_auth(session, force_fresh: bool = False, previous_token: str = "") -> tuple[str, dict[str, str]]:
        if not force_fresh and isinstance(session_cache, dict):
            cached_token = session_cache.get("token")
            if isinstance(cached_token, str) and cached_token.strip():
                log("Coral API: reutilizando sessao autenticada em memoria.")
                extra_headers = _apply_browser_session(session, session_cache)
                return cached_token.strip(), extra_headers

        log("Coral API: autenticando.")
        auth_response = raw_request(
            session,
            "POST",
            "/api/auth/login",
            json={"login": login if login is not None else CORAL_USERNAME,
                  "password": password if password is not None else CORAL_PASSWORD},
            headers={"Accept": "application/json"},
            timeout=(10, 30),
        )
        if 200 <= auth_response.status_code < 300:
            auth = json_data(auth_response)
            token = auth.get("token") if isinstance(auth, dict) else None
            if not isinstance(token, str) or not token.strip():
                raise RuntimeError("Coral API: autenticacao nao retornou token.")
            if isinstance(session_cache, dict):
                session_cache.clear()
                session_cache["token"] = token.strip()
            return token.strip(), {}

        if _is_human_check_response(auth_response) and callable(interactive_auth):
            log("Coral API solicitou verificacao humana (CAPTCHA). Iniciando login assistido no Chrome...")
            ia_kwargs = dict(login=login, password=password, log=log, should_stop=should_stop)
            if previous_token:
                ia_kwargs["previous_token"] = previous_token
            browser_session = interactive_auth(**ia_kwargs)
            token = browser_session.get("token") if isinstance(browser_session, dict) else None
            if not isinstance(token, str) or not token.strip():
                raise RuntimeError("Login assistido no navegador nao retornou token valido.")
            if isinstance(session_cache, dict):
                session_cache.clear()
                session_cache.update(browser_session)
            extra_headers = _apply_browser_session(session, browser_session)
            return token.strip(), extra_headers

        raise RuntimeError(f"Coral API: HTTP {auth_response.status_code} na etapa auth.")

    with session_factory() as session:
        token, extra_headers = resolve_auth(session, force_fresh=False)
        headers = {**extra_headers, "Accept": "application/json", "Authorization": f"Bearer {token}"}
        log("Coral API: gerando relatorio Eficiência Brokers Financeiro.")
        gen_response = raw_request(
            session,
            "GET",
            f"/api/analytics/report/generate/{CORAL_REPORT_KEY}",
            params=params,
            headers=headers,
            timeout=(10, 60),
        )
        # Se o token em cache expirou (401/403), renova sessao uma vez automaticamente
        if gen_response.status_code in (401, 403) and isinstance(session_cache, dict) and session_cache.get("token"):
            log("Coral API: sessao anterior expirou. Renovando autenticacao...")
            expired_tok = str(session_cache.get("token") or "")
            session_cache.clear()
            token, extra_headers = resolve_auth(session, force_fresh=True, previous_token=expired_tok)
            headers = {**extra_headers, "Accept": "application/json", "Authorization": f"Bearer {token}"}
            gen_response = request(
                session,
                "GET",
                f"/api/analytics/report/generate/{CORAL_REPORT_KEY}",
                params=params,
                headers=headers,
                timeout=(10, 60),
            )
        elif not 200 <= gen_response.status_code < 300:
            raise RuntimeError(f"Coral API: HTTP {gen_response.status_code} na etapa analytics.")

        data = json_data(gen_response)
        filename = data[0] if isinstance(data, list) and data else None
        if not isinstance(filename, str) or not re.fullmatch(r"[a-zA-Z0-9._-]+\.csv", filename, re.IGNORECASE):
            raise RuntimeError("Coral API: nome do CSV ausente ou invalido.")
        log("Coral API: baixando CSV.")
        response = request(session, "GET",
            f"/api/analytics/bitstream/{CORAL_REPORT_KEY}/{filename}",
            headers={**headers, "Accept": "text/csv, application/octet-stream"}, timeout=(10, 60))
        content = response.content
        sample = content[:2048].decode("utf-8-sig", errors="replace").lstrip()
        content_type = response.headers.get("Content-Type", "").lower()
        if (not content or not any(separator in sample for separator in ",;\t")
                or sample.startswith(("<", "{", "[")) or "json" in content_type or "html" in content_type):
            raise RuntimeError("Coral API: resposta de download vazia ou nao e um CSV valido.")
        check_stop()
        # Cada execucao tem sua propria pasta: nao reutiliza nem apaga CSV de outra instancia.
        run_dir = Path(tempfile.mkdtemp(prefix="coral_report_", dir=download_dir))
        csv_path = run_dir / filename
        csv_path.write_bytes(content)
        log("Coral API: download confirmado.")
        return csv_path


class RoboRelatorioCoralApp(ctk.CTk):
    def __init__(self) -> None:
        super().__init__()
        ctk.set_appearance_mode("light")
        ctk.set_default_color_theme("blue")

        self.title(APP_TITLE)
        self.geometry(APP_GEOMETRY)
        self.minsize(600, 390)
        self.configure(fg_color=MAIN_BG)

        today = datetime.now().strftime("%d/%m/%Y")
        self.start_date_var = ctk.StringVar(value=today)
        self.end_date_var = ctk.StringVar(value=today)
        self.output_dir_var = ctk.StringVar(value=str(get_desktop_dir()))
        self.status_var = ctk.StringVar(value="Aguardando inicio")
        self.visible_mode_var = ctk.BooleanVar(value=False)
        self.keep_csv_var = ctk.BooleanVar(value=False)

        self.log_queue: queue.Queue[str] = queue.Queue()
        self.processing_thread: threading.Thread | None = None
        self.stop_requested = False
        self.driver = None
        self.coral_session_cache: dict[str, object] = {}
        self.download_dir = Path(tempfile.gettempdir()) / "SistemaFOCO" / "downloads_relatorio_coral"
        self.logo_image = None

        self._build_layout()
        self._poll_log_queue()
        self._update_action_buttons()

    def _build_layout(self) -> None:
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(0, weight=1)

        container = ctk.CTkFrame(self, fg_color="transparent")
        container.grid(row=0, column=0, sticky="nsew", padx=16, pady=14)
        container.grid_columnconfigure(0, weight=1)

        self._build_header(container)
        self._build_period_section(container)
        self._build_execution_section(container)

    def _build_header(self, parent) -> None:
        card = self._card(parent)
        card.grid(row=0, column=0, sticky="ew", pady=(0, 10))
        card.grid_columnconfigure(1, weight=1)

        logo_loaded = False
        for candidate in resolve_logo_candidates():
            try:
                if candidate.exists():
                    image = Image.open(candidate)
                    self.logo_image = ctk.CTkImage(light_image=image, dark_image=image, size=(82, 40))
                    ctk.CTkLabel(card, image=self.logo_image, text="").grid(row=0, column=0, rowspan=3, padx=(14, 16), pady=12)
                    logo_loaded = True
                    break
            except Exception:
                continue

        if not logo_loaded:
            ctk.CTkLabel(card, text="foco", text_color=PRIMARY_TEXT, font=("Segoe UI", 26, "bold")).grid(
                row=0, column=0, rowspan=3, padx=(14, 16), pady=12
            )

        ctk.CTkLabel(
            card,
            text="Relatorio Coral",
            text_color=PRIMARY_TEXT,
            font=("Segoe UI", 22, "bold"),
            anchor="w",
        ).grid(row=0, column=1, sticky="ew", padx=(0, 16), pady=(14, 2))
        ctk.CTkLabel(
            card,
            text="Selecione o periodo e gere o Excel corrigido.",
            text_color=MUTED_TEXT,
            font=("Segoe UI", 13),
            anchor="w",
        ).grid(row=1, column=1, sticky="ew", padx=(0, 20))
        ctk.CTkLabel(
            card,
            text="OPERACAO DE RELATORIOS",
            text_color="#b65748",
            font=("Segoe UI", 11, "bold"),
            anchor="w",
        ).grid(row=2, column=1, sticky="ew", padx=(0, 16), pady=(6, 14))

    def _build_period_section(self, parent) -> None:
        card = self._section(parent, "Periodo do relatorio", 1)
        card.grid_columnconfigure((0, 1), weight=1)

        start_frame = ctk.CTkFrame(card, fg_color="transparent")
        start_frame.grid(row=1, column=0, sticky="ew", padx=(14, 8), pady=(6, 12))
        start_frame.grid_columnconfigure(0, weight=1)
        self._label(start_frame, "Data inicial").grid(row=0, column=0, sticky="w", pady=(0, 4))
        self._entry(start_frame, self.start_date_var).grid(row=1, column=0, sticky="ew", padx=(0, 8))
        self._secondary_button(start_frame, "Calendario", lambda: self._open_calendar(self.start_date_var), width=112).grid(
            row=1, column=1, sticky="e"
        )

        end_frame = ctk.CTkFrame(card, fg_color="transparent")
        end_frame.grid(row=1, column=1, sticky="ew", padx=(8, 14), pady=(6, 12))
        end_frame.grid_columnconfigure(0, weight=1)
        self._label(end_frame, "Data final").grid(row=0, column=0, sticky="w", pady=(0, 4))
        self._entry(end_frame, self.end_date_var).grid(row=1, column=0, sticky="ew", padx=(0, 8))
        self._secondary_button(end_frame, "Calendario", lambda: self._open_calendar(self.end_date_var), width=112).grid(
            row=1, column=1, sticky="e"
        )

    def _build_execution_section(self, parent) -> None:
        card = self._section(parent, "Execucao", 2)
        card.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(card, textvariable=self.status_var, text_color=MUTED_TEXT, font=("Segoe UI", 13)).grid(
            row=1, column=0, sticky="w", padx=14, pady=(6, 6)
        )
        self.progress_bar = ctk.CTkProgressBar(
            card,
            height=16,
            progress_color=BUTTON_BG,
            fg_color=SOFT_RED,
            corner_radius=12,
        )
        self.progress_bar.grid(row=2, column=0, sticky="ew", padx=14, pady=(0, 12))
        self.progress_bar.set(0)

        actions = ctk.CTkFrame(card, fg_color="transparent")
        actions.grid(row=3, column=0, sticky="ew", padx=14, pady=(2, 14))
        actions.grid_columnconfigure((0, 1, 2), weight=1)

        self.start_button = self._primary_button(actions, "Iniciar robo", self.start_processing)
        self.start_button.grid(row=0, column=0, sticky="ew", padx=(0, 8))
        self.manual_button = self._secondary_button(actions, "Converter CSV manual", self.convert_csv_manual)
        self.manual_button.grid(row=0, column=1, sticky="ew", padx=8)
        self.stop_button = self._secondary_button(actions, "Parar", self.stop_processing)
        self.stop_button.grid(row=0, column=2, sticky="ew", padx=(8, 0))

    def _card(self, parent):
        return ctk.CTkFrame(parent, fg_color=CARD_BG, border_color=CARD_BORDER, border_width=1, corner_radius=18)

    def _section(self, parent, title: str, row: int):
        card = self._card(parent)
        card.grid(row=row, column=0, sticky="ew", pady=(0, 10))
        ctk.CTkLabel(card, text=title, text_color=PRIMARY_TEXT, font=("Segoe UI", 16, "bold")).grid(
            row=0, column=0, columnspan=4, sticky="w", padx=14, pady=(12, 0)
        )
        return card

    def _label(self, parent, text: str):
        return ctk.CTkLabel(parent, text=text, text_color="#242424", font=("Segoe UI", 12, "bold"))

    def _entry(self, parent, variable, show: str | None = None):
        return ctk.CTkEntry(
            parent,
            textvariable=variable,
            show=show,
            height=38,
            fg_color="#ffffff",
            border_color=CARD_BORDER,
            border_width=1,
            corner_radius=12,
            text_color="#202020",
            font=("Segoe UI", 13),
        )

    def _primary_button(self, parent, text: str, command, width: int | None = None):
        return ctk.CTkButton(
            parent,
            text=text,
            command=command,
            width=width or 150,
            height=38,
            fg_color=BUTTON_BG,
            hover_color=BUTTON_ACTIVE_BG,
            text_color="#ffffff",
            corner_radius=14,
            font=("Segoe UI", 13, "bold"),
        )

    def _secondary_button(self, parent, text: str, command, width: int | None = None):
        return ctk.CTkButton(
            parent,
            text=text,
            command=command,
            width=width or 150,
            height=38,
            fg_color="#ffffff",
            hover_color=SOFT_RED,
            border_color=CARD_BORDER,
            border_width=1,
            text_color=PRIMARY_TEXT,
            corner_radius=14,
            font=("Segoe UI", 13, "bold"),
        )

    def log(self, message: str) -> None:
        self.log_queue.put(f"[{datetime.now().strftime('%H:%M:%S')}] {message}")

    def _poll_log_queue(self) -> None:
        latest_message = None
        try:
            while True:
                latest_message = self.log_queue.get_nowait()
        except queue.Empty:
            pass
        if latest_message:
            clean_message = re.sub(r"^\[\d{2}:\d{2}:\d{2}\]\s*", "", latest_message)
            self.status_var.set(clean_message)
        self.after(200, self._poll_log_queue)

    def choose_output_dir(self) -> None:
        folder = filedialog.askdirectory(title="Selecione a pasta de salvamento")
        if folder:
            self.output_dir_var.set(folder)

    def _open_calendar(self, target_var: ctk.StringVar) -> None:
        try:
            selected = parse_ptbr_date(target_var.get())
        except Exception:
            selected = datetime.now()

        popup = ctk.CTkToplevel(self)
        popup.title("Selecionar data")
        popup.geometry("320x330")
        popup.resizable(False, False)
        popup.configure(fg_color=MAIN_BG)
        popup.transient(self)
        popup.grab_set()

        current = {"year": selected.year, "month": selected.month}

        header = ctk.CTkFrame(popup, fg_color="transparent")
        header.pack(fill="x", padx=16, pady=(16, 8))
        title_var = ctk.StringVar()

        def render_calendar() -> None:
            for widget in days.winfo_children():
                widget.destroy()
            title_var.set(datetime(current["year"], current["month"], 1).strftime("%B/%Y").upper())
            week_days = ["S", "T", "Q", "Q", "S", "S", "D"]
            for col, label in enumerate(week_days):
                ctk.CTkLabel(days, text=label, text_color=MUTED_TEXT, font=("Segoe UI", 11, "bold")).grid(row=0, column=col, padx=2, pady=2)
            first = datetime(current["year"], current["month"], 1)
            start_col = first.weekday()
            if current["month"] == 12:
                next_month = datetime(current["year"] + 1, 1, 1)
            else:
                next_month = datetime(current["year"], current["month"] + 1, 1)
            total_days = (next_month - first).days
            row = 1
            col = start_col
            for day in range(1, total_days + 1):
                chosen = datetime(current["year"], current["month"], day)
                button = ctk.CTkButton(
                    days,
                    text=str(day),
                    width=36,
                    height=32,
                    corner_radius=10,
                    fg_color=BUTTON_BG if chosen.date() == selected.date() else "#ffffff",
                    hover_color=SOFT_RED,
                    text_color="#ffffff" if chosen.date() == selected.date() else "#202020",
                    border_color=CARD_BORDER,
                    border_width=1,
                    command=lambda date_value=chosen: choose_date(date_value),
                )
                button.grid(row=row, column=col, padx=2, pady=2)
                col += 1
                if col > 6:
                    col = 0
                    row += 1

        def previous_month() -> None:
            if current["month"] == 1:
                current["month"] = 12
                current["year"] -= 1
            else:
                current["month"] -= 1
            render_calendar()

        def next_month() -> None:
            if current["month"] == 12:
                current["month"] = 1
                current["year"] += 1
            else:
                current["month"] += 1
            render_calendar()

        def choose_date(date_value: datetime) -> None:
            target_var.set(date_value.strftime("%d/%m/%Y"))
            popup.destroy()

        self._secondary_button(header, "<", previous_month, width=44).pack(side="left")
        ctk.CTkLabel(header, textvariable=title_var, text_color=PRIMARY_TEXT, font=("Segoe UI", 14, "bold")).pack(side="left", expand=True)
        self._secondary_button(header, ">", next_month, width=44).pack(side="right")

        days = ctk.CTkFrame(popup, fg_color="transparent")
        days.pack(padx=16, pady=8)
        render_calendar()

    def _validate_inputs(self) -> bool:
        if not CORAL_USERNAME or not CORAL_PASSWORD:
            messagebox.showwarning(
                "Credenciais Coral",
                "Defina FOCO_CORAL_USERNAME e FOCO_CORAL_PASSWORD nas variaveis de ambiente antes de executar.",
            )
            return False
        try:
            start = parse_ptbr_date(self.start_date_var.get())
            end = parse_ptbr_date(self.end_date_var.get())
        except Exception:
            messagebox.showwarning("Validacao", "Informe as datas no formato dd/mm/aaaa.")
            return False
        if end < start:
            messagebox.showwarning("Validacao", "A data final nao pode ser menor que a data inicial.")
            return False
        try:
            report_api_params(self.start_date_var.get(), self.end_date_var.get())
        except ValueError as exc:
            messagebox.showwarning("Validacao", str(exc))
            return False
        output_dir = Path(self.output_dir_var.get().strip())
        if not output_dir.exists():
            messagebox.showwarning("Validacao", "A pasta de salvamento nao existe.")
            return False
        return True

    def registrar_abertura(self) -> None:
        try:
            usuario_windows = os.environ.get("USERNAME", "").strip() or getpass.getuser().strip()
            usuario_registro = CORAL_USERNAME or usuario_windows or "usuario_desconhecido"
            data = {
                "entry.1320712185": "Robo Relatorio Coral",
                "entry.1823299431": usuario_registro,
                "entry.1825360926": datetime.now().strftime("%d/%m/%Y %H:%M:%S"),
            }
            requests.post(URL_PING_ABERTURA, data=data, timeout=5)
            self.log(f"Abertura registrada. Usuario: {usuario_registro}.")
        except Exception as exc:
            self.log(f"Falha ao registrar abertura: {exc}")

    def verificar_chave(self) -> bool:
        try:
            response = requests.get(URL_VALIDACAO, timeout=10)
            status = response.text.strip().upper()
            self.log(f"STATUS DO ROBO: {status or 'INDEFINIDO'}")
            return status == "ATIVO"
        except Exception as exc:
            self.log(f"Falha ao validar chave remota: {exc}. Mantendo execucao liberada.")
            return True

    def start_processing(self) -> None:
        if not self._validate_inputs():
            return
        if self.processing_thread is not None and self.processing_thread.is_alive():
            messagebox.showinfo("Execucao", "O robo ja esta em execucao.")
            return
        self.stop_requested = False
        self.status_var.set("Iniciando processamento...")
        self.progress_bar.set(0.03)
        self._update_action_buttons()
        self.processing_thread = threading.Thread(target=self._run_processing, daemon=True)
        self.processing_thread.start()

    def stop_processing(self) -> None:
        self.stop_requested = True
        self.status_var.set("Parada solicitada...")
        self.log("Parada solicitada pelo usuario.")

    def convert_csv_manual(self) -> None:
        csv_file = filedialog.askopenfilename(
            title="Selecione o CSV exportado pelo Coral",
            filetypes=[("CSV", "*.csv"), ("Todos os arquivos", "*.*")],
        )
        if not csv_file:
            return
        try:
            self._validate_dates_only()
            self.status_var.set("Convertendo CSV manual...")
            self.progress_bar.set(0.45)
            result = convert_coral_csv_to_xlsx(
                Path(csv_file),
                Path(self.output_dir_var.get().strip()),
                self.start_date_var.get().strip(),
                self.end_date_var.get().strip(),
            )
            self.progress_bar.set(1)
            self.status_var.set("CSV convertido com sucesso.")
            self.log(f"CSV convertido: {result.source_csv}")
            self.log(f"Excel gerado: {result.output_xlsx}")
            messagebox.showinfo("Conversao concluida", f"Arquivo gerado:\n{result.output_xlsx}")
        except Exception as exc:
            self.progress_bar.set(0)
            self.status_var.set("Falha ao converter CSV.")
            self.log(f"Erro na conversao manual: {exc}")
            messagebox.showerror("Erro na conversao", str(exc))

    def _validate_dates_only(self) -> None:
        start = parse_ptbr_date(self.start_date_var.get())
        end = parse_ptbr_date(self.end_date_var.get())
        if end < start:
            raise ValueError("A data final nao pode ser menor que a data inicial.")

    def _run_processing(self) -> None:
        try:
            self.progress_bar.set(0.08)
            self.registrar_abertura()
            self.progress_bar.set(0.14)
            if not self.verificar_chave():
                self.status_var.set("Robo bloqueado remotamente.")
                self.log("Execucao bloqueada pela validacao remota.")
                self.progress_bar.set(0)
                return

            self.progress_bar.set(0.22)
            self.download_dir.mkdir(parents=True, exist_ok=True)
            csv_path = download_coral_report_api(
                self.start_date_var.get().strip(),
                self.end_date_var.get().strip(),
                self.download_dir,
                log=self.log,
                should_stop=lambda: self.stop_requested,
                interactive_auth=authenticate_coral_in_browser,
                session_cache=self.coral_session_cache,
            )
            self.progress_bar.set(0.82)
            result = convert_coral_csv_to_xlsx(
                csv_path,
                Path(self.output_dir_var.get().strip()),
                self.start_date_var.get().strip(),
                self.end_date_var.get().strip(),
            )
            self.progress_bar.set(1)
            self.status_var.set("Relatorio convertido com sucesso.")
            self.log(f"Arquivo final gerado: {result.output_xlsx}")
            if not self.keep_csv_var.get():
                try:
                    result.source_csv.unlink(missing_ok=True)
                    self.log("CSV original removido apos conversao.")
                except Exception as exc:
                    self.log(f"Nao foi possivel remover CSV original: {exc}")
            messagebox.showinfo("Concluido", f"Relatorio gerado com sucesso:\n{result.output_xlsx}")
        except ReportCancelled:
            self.progress_bar.set(0)
            self.status_var.set("Execucao interrompida pelo usuario.")
        except Exception as exc:
            self.progress_bar.set(0)
            self.status_var.set("Falha na execucao.")
            self.log(f"ERRO: {exc}")
            messagebox.showerror("Erro na execucao", str(exc))
        finally:
            self._update_action_buttons()

    def _update_action_buttons(self) -> None:
        running = self.processing_thread is not None and self.processing_thread.is_alive()
        self.start_button.configure(state="disabled" if running else "normal")
        self.manual_button.configure(state="disabled" if running else "normal")
        self.stop_button.configure(state="normal" if running else "disabled")


if __name__ == "__main__":
    app = RoboRelatorioCoralApp()
    app.mainloop()
