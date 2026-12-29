import time
import queue
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
import customtkinter as ctk
import base64
import copy
import hashlib
import json
import os
import re
import sys
import requests
import getpass
import unicodedata
from datetime import date, datetime, time as dt_time, timezone
from pathlib import Path
from urllib.parse import quote, urlparse

import pythoncom
import win32com.client as win32
from openpyxl import Workbook, load_workbook
from PIL import Image
try:
    import keyring
except Exception:
    keyring = None

from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium import webdriver
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC


class RevisaoManualObrigatoria(Exception):
    pass


class ExecucaoInterrompida(Exception):
    pass


def _evp_bytes_to_key_md5(passphrase, salt, key_len=32, iv_len=16):
    """Compatibilidade com CryptoJS/OpenSSL quando AES.encrypt recebe uma passphrase."""
    material = b""
    previous = b""
    while len(material) < key_len + iv_len:
        previous = hashlib.md5(previous + passphrase + salt).digest()
        material += previous
    return material[:key_len], material[key_len:key_len + iv_len]


def _pkcs7_pad(data, block_size=16):
    padding = block_size - (len(data) % block_size)
    return data + bytes([padding]) * padding


def _cryptojs_aes_encrypt_json(payload, passphrase):
    """Replica CryptoJS.AES.encrypt(JSON.stringify(payload), passphrase)."""
    if not passphrase:
        raise RuntimeError("CORAL_WALLET_ENCODE nao configurado.")
    plaintext = json.dumps(payload, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
    salt = os.urandom(8)
    key, iv = _evp_bytes_to_key_md5(passphrase.encode("utf-8"), salt)
    padded = _pkcs7_pad(plaintext)
    try:
        from Crypto.Cipher import AES as pycrypto_aes

        ciphertext = pycrypto_aes.new(key, pycrypto_aes.MODE_CBC, iv).encrypt(padded)
    except ImportError:
        try:
            from cryptography.hazmat.primitives.ciphers import Cipher, algorithms, modes
        except ImportError as exc:
            raise RuntimeError(
                "Para cobrar pela Wallet API, instale 'cryptography' ou 'pycryptodome'."
            ) from exc
        encryptor = Cipher(algorithms.AES(key), modes.CBC(iv)).encryptor()
        ciphertext = encryptor.update(padded) + encryptor.finalize()
    return base64.b64encode(b"Salted__" + salt + ciphertext).decode("ascii")


def _wallet_payment_date_iso(data_ref=None):
    """Replica a serializacao do seletor de data do frontend do Coral."""
    data_ref = data_ref or date.today()
    local_tz = datetime.now().astimezone().tzinfo
    local_midnight = datetime.combine(data_ref, dt_time.min, tzinfo=local_tz)
    return local_midnight.astimezone(timezone.utc).isoformat(timespec="milliseconds").replace("+00:00", "Z")


def localizar_logo():
    candidatos = []
    if getattr(sys, "_MEIPASS", None):
        candidatos.append(os.path.join(sys._MEIPASS, "assets", "logo.png"))
    base_atual = os.path.dirname(os.path.abspath(__file__))
    candidatos.append(os.path.join(os.path.dirname(base_atual), "assets", "logo.png"))
    candidatos.append(os.path.join(os.getcwd(), "DESENVOLVIMENTO", "assets", "logo.png"))
    candidatos.append(os.path.join(os.getcwd(), "assets", "logo.png"))
    for caminho in candidatos:
        if os.path.exists(caminho):
            return caminho
    return None


class BarraProgressoAdapter:
    def __init__(self, widget):
        self.widget = widget
        self.value = 0.0

    def __setitem__(self, chave, valor):
        if chave != "value":
            raise KeyError(chave)
        self.value = float(valor)
        self.widget.set(max(0.0, min(1.0, self.value / 100.0)))

    def __getitem__(self, chave):
        if chave != "value":
            raise KeyError(chave)
        return self.value

    def pack(self, *args, **kwargs):
        return self.widget.pack(*args, **kwargs)

    def grid(self, *args, **kwargs):
        return self.widget.grid(*args, **kwargs)

    def configure(self, *args, **kwargs):
        return self.widget.configure(*args, **kwargs)



# ====================== LOGIN ASSISTIDO CORAL (HUMAN CHECK) ======================
def _coral_is_human_check_payload(parsed):
    if not isinstance(parsed, dict):
        return False
    if int(parsed.get("_http_status") or 0) != 403:
        return False
    data = parsed.get("data")
    if isinstance(data, dict) and str(data.get("code", "")).strip() == "HumanCheckRequired":
        return True
    raw_msg = str(parsed.get("message") or "") + " " + str(data or "")
    return "HumanCheckRequired" in raw_msg or "Human verification required" in raw_msg


def _coral_find_local_browser():
    import os as _os
    candidates = [
        _os.path.join(_os.environ.get("PROGRAMFILES", ""), "Google", "Chrome", "Application", "chrome.exe"),
        _os.path.join(_os.environ.get("PROGRAMFILES(X86)", ""), "Google", "Chrome", "Application", "chrome.exe"),
        _os.path.join(_os.environ.get("LOCALAPPDATA", ""), "Google", "Chrome", "Application", "chrome.exe"),
        _os.path.join(_os.environ.get("PROGRAMFILES(X86)", ""), "Microsoft", "Edge", "Application", "msedge.exe"),
        _os.path.join(_os.environ.get("PROGRAMFILES", ""), "Microsoft", "Edge", "Application", "msedge.exe"),
    ]
    for path in candidates:
        if path and _os.path.exists(path):
            return path
    raise RuntimeError("Google Chrome ou Microsoft Edge nao encontrado neste computador.")


def _coral_autenticar_navegador(log=None, should_stop=None, timeout_seconds=300, previous_token=""):
    import json as _json
    import os as _os
    import socket as _socket
    import subprocess as _subprocess
    import tempfile as _tempfile
    import time as _time
    from pathlib import Path as _Path
    from urllib.request import urlopen as _urlopen
    from selenium import webdriver as _webdriver
    from selenium.webdriver.chrome.options import Options as _ChromeOptions

    _log = log or (lambda msg: None)
    _stop = should_stop or (lambda: False)
    browser_exe = _coral_find_local_browser()
    with _socket.socket(_socket.AF_INET, _socket.SOCK_STREAM) as s:
        s.bind(("127.0.0.1", 0))
        debug_port = int(s.getsockname()[1])

    profile_dir = _Path(_os.environ.get("LOCALAPPDATA", _tempfile.gettempdir())) / "SistemaFOCO" / "coral_browser_profile"
    profile_dir.mkdir(parents=True, exist_ok=True)
    cmd = [
        browser_exe,
        f"--remote-debugging-port={debug_port}",
        f"--user-data-dir={profile_dir}",
        "--no-first-run",
        "--no-default-browser-check",
        "--window-size=1100,820",
        "--new-window",
        "https://coral.aluguefoco.com.br/login",
    ]
    _log("Coral API solicitou verificacao humana. Abrindo Chrome local para login...")
    proc = _subprocess.Popen(cmd, stdout=_subprocess.DEVNULL, stderr=_subprocess.DEVNULL)
    driver = None
    try:
        _log("Faca o login normalmente no Chrome que abriu. Ele fechara automaticamente apos entrar.")
        deadline = _time.monotonic() + max(30, int(timeout_seconds))
        logged_in_url = ""
        while _time.monotonic() < deadline:
            if _stop():
                raise RuntimeError("Execucao interrompida pelo usuario.")
            if proc.poll() is not None:
                raise RuntimeError("Navegador fechado antes da conclusao do login no Coral.")
            try:
                with _urlopen(f"http://127.0.0.1:{debug_port}/json/list", timeout=1.5) as resp:
                    pages = _json.loads(resp.read().decode("utf-8", errors="replace"))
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
            _time.sleep(0.5)

        if not logged_in_url:
            raise RuntimeError("Tempo esgotado aguardando o login no Coral.")

        _time.sleep(1.0)
        opts = _ChromeOptions()
        opts.add_experimental_option("debuggerAddress", f"127.0.0.1:{debug_port}")
        try:
            driver = _webdriver.Chrome(options=opts)
        except Exception:
            from selenium.webdriver.chrome.service import Service as _ChromeService
            from webdriver_manager.chrome import ChromeDriverManager as _CDM
            driver = _webdriver.Chrome(service=_ChromeService(_CDM().install()), options=opts)

        try:
            for handle in driver.window_handles:
                driver.switch_to.window(handle)
                if "coral.aluguefoco.com.br" in str(driver.current_url or "").lower():
                    break
        except Exception:
            pass

        read_js = """
        return (() => {
          const clean = (v) => {
            if (typeof v !== 'string') return null;
            const t = v.trim().replace(/^Bearer\\s+/i, '').trim();
            return t.length >= 8 ? t : null;
          };
          try {
            const raw = window.localStorage && window.localStorage.getItem('user');
            if (raw) {
              const p = JSON.parse(raw);
              if (p && typeof p.token === 'string') {
                const t = clean(p.token);
                if (t) return t;
              }
            }
          } catch (e) {}
          const jwtRe = /eyJ[A-Za-z0-9_-]{10,}\\.[A-Za-z0-9_-]{10,}\\.[A-Za-z0-9_-]{10,}/;
          for (const st of [window.localStorage, window.sessionStorage]) {
            try {
              for (let i = 0; i < st.length; i++) {
                const val = st.getItem(st.key(i));
                const m = val && String(val).match(jwtRe);
                if (m) return m[0];
              }
            } catch (e) {}
          }
          return null;
        })();
        """
        prev_tok = str(previous_token or "").strip()
        token = None
        cleared_expired = False
        token_deadline = _time.monotonic() + (max(30, int(timeout_seconds)) if prev_tok else 12)
        while _time.monotonic() < token_deadline:
            if _stop():
                raise RuntimeError("Execucao interrompida pelo usuario.")
            try:
                val = driver.execute_script(read_js)
                if isinstance(val, str) and len(val.strip()) >= 8:
                    cand = val.strip()
                    if prev_tok and cand == prev_tok:
                        if not cleared_expired:
                            cleared_expired = True
                            _log("Sessao antiga expirada detectada no navegador. Redirecionando para novo login...")
                            driver.execute_script("try { window.localStorage.removeItem('user'); } catch(e) {}")
                            driver.get("https://coral.aluguefoco.com.br/login")
                    else:
                        token = cand
                        break
            except Exception:
                pass
            _time.sleep(0.45)

        if not token:
            raise RuntimeError("Login detectado, mas nao foi possivel ler o token do Coral.")

        try:
            user_agent = str(driver.execute_script("return navigator.userAgent;") or "").strip()
        except Exception:
            user_agent = ""

        cookies = {}
        try:
            cdp = driver.execute_cdp_cmd("Network.getAllCookies", {})
            raw_ck = cdp.get("cookies", []) if isinstance(cdp, dict) else []
        except Exception:
            raw_ck = driver.get_cookies() or []
        for item in raw_ck:
            if isinstance(item, dict) and item.get("name") and item.get("value") is not None:
                dom = str(item.get("domain") or "").lower()
                if not dom or "aluguefoco.com.br" in dom:
                    cookies[str(item["name"])] = str(item["value"])

        _log("Login no Coral confirmado! Fechando navegador e continuando via API...")
        return {"token": token, "user_agent": user_agent, "cookies": cookies}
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


class RoboCobrancaMensalApp:
    CREDENTIAL_SERVICE = "SistemaFOCO"
    CREDENTIAL_MODULE_KEY = "cobranca_coral"
    OUTLOOK_FOLDER_OUTBOX = 4
    OUTLOOK_FOLDER_SENT = 5
    OUTLOOK_SEND_CONFIRM_TIMEOUT_SECONDS = 30
    OUTLOOK_SEND_CONFIRM_POLL_SECONDS = 2
    MAIN_BG = "#f4f6f8"
    CARD_BG = "#ffffff"
    CARD_BORDER = "#e3e7ec"
    PRIMARY_TEXT = "#18212f"
    MUTED_TEXT = "#667085"
    BUTTON_BG = "#e1262f"
    BUTTON_ACTIVE_BG = "#bd1d25"
    SUCCESS_TEXT = "#16804a"
    SOFT_RED = "#fff0f1"
    SIDEBAR_BG = "#181c24"
    SIDEBAR_MUTED = "#aeb6c4"
    INPUT_BG = "#f8fafc"
    INFO_BLUE = "#2764d8"
    WARNING_TEXT = "#b54708"

    URL_BASE = "https://coral.aluguefoco.com.br/"
    URL_CONTRATOS = "https://coral.aluguefoco.com.br/contratos"
    URL_VALIDACAO = "https://raw.githubusercontent.com/diogodiasyt-blip/validacaofoco/refs/heads/main/chave"
    URL_WHATSAPP_WEB = "https://web.whatsapp.com/"

    CORAL_API_BASE_URL = os.environ.get(
        "CORAL_API_BASE_URL", "https://servicescoral.aluguefoco.com.br"
    ).rstrip("/")
    CORAL_API_LOGIN_URL = f"{CORAL_API_BASE_URL}/api/auth/login"
    CORAL_API_RENT_AGREEMENT_URL = f"{CORAL_API_BASE_URL}/api/rentagreement"
    CORAL_API_RENT_AGREEMENT_PAYMENT_URL = f"{CORAL_API_BASE_URL}/api/rentagreement/payment"
    CORAL_API_REMOVE_ALLOCATION_URL = f"{CORAL_API_BASE_URL}/api/rentagreement/public/removeAllocation"
    CORAL_API_TOKENS_URL = (
        f"{CORAL_API_BASE_URL}/api/payment/integration/adyen-ecommerce-payment/tokens"
    )
    CORAL_API_WALLET_PAYMENT_URL = (
        f"{CORAL_API_BASE_URL}/api/payment/integration/adyen-ecommerce-payment/wallet-payment"
    )
    CORAL_API_PAY_BY_LINK_CREATE_URL = f"{CORAL_API_BASE_URL}/api/adyen-pay-by-link/v2/create"
    CORAL_API_WHATSAPP_SEND_URL = f"{CORAL_API_BASE_URL}/api/messenger/whatsapp/send"
    CORAL_API_HTTP_TIMEOUT_SECONDS = int(os.environ.get("CORAL_API_HTTP_TIMEOUT_SECONDS", "45"))
    CORAL_WALLET_ENCODE = os.environ.get("CORAL_WALLET_ENCODE", "7HjWayV1f0")
    API_CHECKPOINT_DIR = (
        Path(os.environ.get("LOCALAPPDATA") or Path.home())
        / "SistemaFOCO"
        / "cobranca_mensal"
    )

    STATUS_AGUARDANDO_DEVOLUCAO = "aguardando devolução"
    STATUS_VENCIDO = "vencido"

    TOLERANCIA_VALOR = 0.01

    # Campos aceitos pelo PUT de edição do contrato no Coral. O PUT é usado
    # somente depois de uma autorização confirmada pela Wallet API e preserva
    # os pagamentos que o próprio Coral já colocou no contrato.
    RENT_AGREEMENT_PUT_FIELDS = (
        "addressStreet", "alias", "birthDate", "cep", "city", "comment", "complement",
        "country", "coupons", "customerCountryIso", "customerExperience", "digitalFineValue",
        "discountPricePrepayment", "disregardDma", "documentNumber", "driverLicense",
        "driverLicenseIssueDate", "driverLicenseNotRequired", "driverLicenseValidateDate", "email",
        "extraDays", "id", "isOldPrice", "lastScore", "lastScoreDate", "name", "nationality",
        "neighborhood", "nonRevPermissionFinished", "nonRevPermissionPosted", "number", "optionals",
        "packageNumber", "paidPrice", "passport", "payments", "phone1", "phone2",
        "phoneAcceptWhatsapp", "regardDma", "rescue", "return", "searchId", "state", "status",
        "tagPrice", "type", "upgradeReason", "upgradeType", "upgradeUpsellComment",
        "upgradeVehicleClass", "useInternationalDocument",
    )

    TIMEOUT_PADRAO = 30
    TIMEOUT_LONGO = 60
    TIMEOUT_CURTO = 5
    TIMEOUT_POPUP = 8
    TIMEOUT_PAGAMENTOS_RAPIDO = 10

    MAX_TENTATIVAS_ITEM = 2
    MAX_TENTATIVAS_BUSCA = 2
    MAX_TENTATIVAS_TELA_CRITICA = 2

    ASSUNTO_EMAIL_LINK = "Link de Pagamento - Foco Aluguel de Carros"
    EMAIL_REMETENTE_CORPORATIVO = "cobranca@aluguefoco.com.br"
    MODALIDADE_MENSAL = "Mensal"
    MODALIDADE_QUINZENAL = "Quinzenal"

    # LOGIN
    XPATH_USUARIO = "/html/body/foco-app/div[1]/foco-login/div/div/div/div/div[2]/form/div[1]/input"
    XPATH_SENHA = "/html/body/foco-app/div[1]/foco-login/div/div/div/div/div[2]/form/div[2]/input"
    XPATH_BOTAO_ENTRAR = "/html/body/foco-app/div[1]/foco-login/div/div/div/div/div[2]/form/button"

    # CONTRATOS
    XPATH_MENU_CONTRATOS = "/html/body/foco-app/div[1]/div/ul/li[5]/a/i"
    XPATH_ABA_CONTRATOS = "/html/body/foco-app/div[1]/foco-rent-agreement-home/div/ngb-tabset/ul/li[3]/a"
    XPATH_CAMPO_BUSCA = "/html/body/foco-app/div[1]/foco-rent-agreement-home/div/div/div[2]/input"
    XPATH_TD_CONTRATO_RESULTADO = "/html/body/foco-app/div[1]/foco-rent-agreement-home/div/ngb-tabset/div/div/div/div/foco-rent-agreement-list/div/div/div[3]/table/tbody/tr/td[2]"
    XPATH_TD_STATUS_RESULTADO = "/html/body/foco-app/div[1]/foco-rent-agreement-home/div/ngb-tabset/div/div/div/div/foco-rent-agreement-list/div/div/div[3]/table/tbody/tr/td[7]"
    XPATH_MAIS_OPCOES = "/html/body/foco-app/div[1]/foco-rent-agreement-home/div/ngb-tabset/div/div/div/div/foco-rent-agreement-list/div/div/div[3]/table/tbody/tr/td[8]/div/div"
    XPATH_EDITAR = "/html/body/foco-app/div[1]/foco-rent-agreement-home/div/ngb-tabset/div/div/div/div/foco-rent-agreement-list/div/div/div[3]/table/tbody/tr/td[8]/div/div/div/button[1]"

    # EDIÇÃO / PAGAMENTOS
    XPATH_ABA_DADOS_CLIENTE = "/html/body/foco-app/div[1]/foco-rent-agreement-edit/div/div[1]/div/div/div[2]/div[1]/button"
    XPATH_ABA_PAGAMENTOS_RAPIDA = "/html/body/foco-app/div[1]/foco-rent-agreement-edit/div/div[1]/div/div/div[2]/div[11]/button"
    XPATH_ABA_PAGAMENTOS_RAPIDA_ICONE = "/html/body/foco-app/div[1]/foco-rent-agreement-edit/div/div[1]/div/div/div[2]/div[11]/button/i"
    XPATH_POPUP_SIM = "/html/body/ngb-modal-window/div/div/foco-confirm-modal/div[3]/button[2]"
    XPATH_ABA_DADOS_COMPLEMENTARES = "/html/body/foco-app/div[1]/foco-rent-agreement-edit/div/div[1]/div/div/div[2]/div[7]/button/i"
    XPATH_TEXTO_DADOS_COMPLEMENTARES = "/html/body/foco-app/div[1]/foco-rent-agreement-edit/div/div[2]/div[4]/foco-rent-agreement-extra-info-form/div/div[1]/div[1]"
    XPATH_BOTAO_AVANCAR_DADOS_COMPLEMENTARES = "/html/body/foco-app/div[1]/foco-rent-agreement-edit/div/div[3]/div/div/div[2]/button[2]"
    XPATH_AVANCAR_1 = "/html/body/foco-app/div[1]/foco-rent-agreement-edit/div/div[3]/div/div/div[2]/button"
    XPATH_AVANCAR_2 = "/html/body/foco-app/div[1]/foco-rent-agreement-edit/div/div[3]/div/div/div[2]/button[3]"
    XPATH_AVANCAR_3 = "/html/body/foco-app/div[1]/foco-rent-agreement-edit/div/div[3]/div/div/div[2]/button[2]"
    XPATH_AVANCAR_4 = "/html/body/foco-app/div[1]/foco-rent-agreement-edit/div/div[3]/div/div/div[2]/button[2]"
    XPATH_TEXTO_PAGAMENTO = "/html/body/foco-app/div[1]/foco-rent-agreement-edit/div/div[2]/div[6]/foco-rent-agreement-payment/div/div[2]/div/div[1]"
    XPATH_BOTAO_CARTEIRA = "/html/body/foco-app/div[1]/foco-rent-agreement-edit/div/div[2]/div[6]/foco-rent-agreement-payment/div/div[2]/div/div[2]/div[1]/div[1]/button[6]"

    # CARTEIRA / COBRANÇA
    XPATH_CONTAINER_CARTOES = "//div[contains(@class,'payment-area')]//form"
    XPATH_CAMPO_VALOR_PAGAMENTO = "/html/body/foco-app/div[1]/foco-rent-agreement-edit/div/div[2]/div[6]/foco-rent-agreement-payment/div/div[2]/div/div[2]/div[11]/div/div[2]/foco-form-input/div/div[1]/input"
    XPATH_LISTA_PAGAMENTOS = "/html/body/foco-app/div[1]/foco-rent-agreement-edit/div/div[2]/div[6]/foco-rent-agreement-payment/div/div[2]/div/div[2]/div[11]/div/div[3]/foco-form-dropdown/div/foco-dropdown/div/button/div"
    XPATH_PARCELAMENTO_1X = "/html/body/foco-app/div[1]/foco-rent-agreement-edit/div/div[2]/div[6]/foco-rent-agreement-payment/div/div[2]/div/div[2]/div[11]/div/div[3]/foco-form-dropdown/div/foco-dropdown/div/div/div[2]/perfect-scrollbar/div/div[1]/button[1]/div"
    XPATH_BOTAO_EFETUAR_PAGAMENTO = "/html/body/foco-app/div[1]/foco-rent-agreement-edit/div/div[2]/div[6]/foco-rent-agreement-payment/div/div[2]/div/div[2]/div[19]/button"

    # RESULTADO PAGAMENTO
    XPATH_POPUP_ERRO_FECHAR = "/html/body/ngb-modal-window/div/div//button[contains(normalize-space(), 'Fechar')]"
    XPATH_HISTORICO_PAGAMENTO = "/html/body/foco-app/div[1]/foco-rent-agreement-edit/div/div[2]/div[6]/foco-rent-agreement-payment/div/div[1]/div/div[3]"
    XPATH_BOTAO_CONCLUIR = "/html/body/foco-app/div[1]/foco-rent-agreement-edit/div/div[3]/div/div/div[2]/button[2]"
    XPATH_BOTAO_ATUALIZAR_CONTRATO = "/html/body/ngb-modal-window/div/div/foco-confirm-modal/div[3]/button[2]"
    XPATH_BOTAO_FECHAR_FINAL = "/html/body/ngb-modal-window/div/div/foco-reservation-created/div[3]/button"

    # DADOS DO CLIENTE / LINK
    XPATH_INPUT_EMAIL_CLIENTE = "/html/body/foco-app/div[1]/foco-rent-agreement-edit/div/div[2]/div[1]/div[2]/foco-rent-agreement-customer-form/div/div[2]/div[6]/div/div[1]/foco-form-input/div/div[1]/input"
    CSS_INPUT_EMAIL_CLIENTE = "input#email"
    XPATH_BOTAO_LINK = "/html/body/foco-app/div[1]/foco-rent-agreement-edit/div/div[2]/div[6]/foco-rent-agreement-payment/div/div[2]/div/div[2]/div[1]/div[1]/button[5]"
    XPATH_CAMPO_VALOR_LINK = "/html/body/foco-app/div[1]/foco-rent-agreement-edit/div/div[2]/div[6]/foco-rent-agreement-payment/div/div[2]/div/div[2]/div[8]/div/div[2]/foco-form-input/div/div[1]/input"
    XPATH_MODALIDADE_A_VENCER = "/html/body/foco-app/div[1]/foco-rent-agreement-edit/div/div[2]/div[6]/foco-rent-agreement-payment/div/div[2]/div/div[2]/div[8]/div/div[3]/foco-form-button-group/div/div/label[1]"
    XPATH_BOTAO_EFETUAR_PAGAMENTO_LINK = "/html/body/foco-app/div[1]/foco-rent-agreement-edit/div/div[2]/div[6]/foco-rent-agreement-payment/div/div[2]/div/div[2]/div[15]/button"
    XPATH_INPUT_LINK_GERADO = "/html/body/ngb-modal-window/div/div/foco-pbl-modal/div[2]/div/div[1]/div/input"
    XPATH_BOTAO_COPIAR_LINK = "/html/body/ngb-modal-window/div/div/foco-pbl-modal/div[2]/div/div[1]/div/button"

    def __init__(self, root):
        ctk.set_appearance_mode("light")
        ctk.set_default_color_theme("blue")
        self.root = root
        self.root.title("Central de Cobrança | Sistema FOCO")
        self.root.geometry("940x720")
        self.root.minsize(860, 660)
        self.root.configure(bg=self.MAIN_BG)

        self.planilha_path = ""
        self.report_path = None
        self.report_rows = []
        self.report_columns = []
        self.whatsapp_report_input_path = ""
        self.whatsapp_report_output_path = None
        self.whatsapp_base_output_path = None
        self.whatsapp_report_rows = []
        self.whatsapp_report_columns = []

        self.log_queue = queue.Queue()
        self.whatsapp_log_queue = queue.Queue()
        self.driver = None
        self.whatsapp_driver = None
        self.df_base = []
        self.df_aptos = []
        self.whatsapp_df_base = []
        self.whatsapp_df_aptos = []
        self.total_aptos = 0
        self.whatsapp_total_aptos = 0
        self.cobrancas_concluidas = 0
        self.links_gerados = 0
        self.total_cartao_sucesso = 0
        self.total_email_sucesso = 0
        self.total_whatsapp_sucesso = 0
        self.total_erros_execucao = 0
        self.whatsapp_enviados = 0
        self.pausado = False
        self.parar_solicitado = False
        self.contrato_em_andamento = ""
        self.whatsapp_pausado = False
        self.whatsapp_parar_solicitado = False
        self.whatsapp_item_em_andamento = ""
        self.logo_image = None
        self.popup_edicao_tratado = False
        self.coral_api_token = ""
        self.coral_api_token_obtained_at = None

        self.configurar_estilo()
        self.criar_interface()
        self.atualizar_logs_periodicamente()

    def configurar_estilo(self):
        style = ttk.Style()
        try:
            style.theme_use("clam")
        except Exception:
            pass
        style.configure("App.TFrame", background=self.MAIN_BG)
        style.configure("Card.TFrame", background=self.CARD_BG)
        style.configure("TLabelframe", background=self.CARD_BG, borderwidth=1, relief="solid")
        style.configure("TLabelframe.Label", background=self.CARD_BG, foreground=self.PRIMARY_TEXT, font=("Segoe UI", 10, "bold"))
        style.configure("TLabel", background=self.CARD_BG, foreground="#303030", font=("Segoe UI", 10))
        style.configure("Muted.TLabel", background=self.MAIN_BG, foreground=self.MUTED_TEXT, font=("Segoe UI", 10))
        style.configure("Status.TLabel", background=self.CARD_BG, foreground=self.SUCCESS_TEXT, font=("Segoe UI", 10, "bold"))
        style.configure("TEntry", padding=6)
        style.configure("TCombobox", padding=4)
        style.configure("TCheckbutton", background=self.CARD_BG, font=("Segoe UI", 10))
        style.configure("Primary.TButton", background=self.BUTTON_BG, foreground="#ffffff", padding=(14, 8), font=("Segoe UI", 10, "bold"), borderwidth=0)
        style.map("Primary.TButton", background=[("active", self.BUTTON_ACTIVE_BG), ("pressed", self.BUTTON_ACTIVE_BG)])
        style.configure("Secondary.TButton", background="#ffffff", foreground=self.PRIMARY_TEXT, padding=(12, 8), font=("Segoe UI", 10, "bold"), borderwidth=1)
        style.map("Secondary.TButton", background=[("active", "#fff3f2")], foreground=[("active", self.PRIMARY_TEXT)])
        style.configure("TNotebook", background=self.MAIN_BG, borderwidth=0)
        style.configure("TNotebook.Tab", padding=(18, 8), font=("Segoe UI", 10, "bold"))
        style.configure("Accent.Horizontal.TProgressbar", troughcolor="#f3e6e3", background=self.BUTTON_BG, bordercolor="#f3e6e3", lightcolor=self.BUTTON_BG, darkcolor=self.BUTTON_BG)

    def carregar_logo(self, reducao=2):
        caminho_logo = localizar_logo()
        if not caminho_logo:
            return None
        try:
            imagem = Image.open(caminho_logo)
            largura = max(1, imagem.width // max(1, reducao))
            altura = max(1, imagem.height // max(1, reducao))
            logo = ctk.CTkImage(
                light_image=imagem,
                dark_image=imagem,
                size=(largura, altura),
            )
            self.logo_image = logo
            return logo
        except Exception:
            return None

    # =========================
    # VALIDAÇÃO REMOTA + PING
    # =========================
    def registrar_abertura(self):
        try:
            url = "https://docs.google.com/forms/d/e/1FAIpQLScmxNbTO-vXw0LEOKIyEhSpIl9aTbw8x5hnEI5VY2eVMRh5gQ/formResponse"
            data = {
                "entry.846583903": getpass.getuser(),
                "entry.1509395143": datetime.now().strftime("%d/%m/%Y %H:%M:%S")
            }
            requests.post(url, data=data, timeout=5)
            self.adicionar_log("Abertura liberada.")
        except Exception as e:
            self.adicionar_log(f"Falha {e}")

    def verificar_chave(self):
        try:
            r = requests.get(self.URL_VALIDACAO, timeout=10)
            ativo = r.text.strip().upper() == "ATIVO"
            self.adicionar_log(f"STATUS DO ROBÔ: {r.text.strip()}")
            return ativo
        except Exception as e:
            self.adicionar_log(f"Falha ao validar chave remota: {e}. Mantendo execução liberada.")
            return True

    # =========================
    # RELATÓRIO EM TEMPO REAL
    # =========================
    def criar_relatorio(self):
        timestamp = time.strftime("%Y%m%d_%H%M%S")
        if self.planilha_path:
            pasta = os.path.dirname(self.planilha_path)
            nome_base = os.path.splitext(os.path.basename(self.planilha_path))[0]
            self.report_path = os.path.join(pasta, f"Relatorio_Cobranca_{nome_base}_{timestamp}.xlsx")
        else:
            self.report_path = f"Relatorio_Cobranca_{timestamp}.xlsx"

        self.report_columns = [
            "Contrato", "Nome", "Telefone", "Valor a Cobrar", "Descricao Cobranca",
            "Tipo", "Status Cobranca", "Tentativas", "Link", "Email Cliente",
            "Status Email", "Status WhatsApp", "Status Final", "Data/Hora", "Erro"
        ]
        self.report_rows = []
        self.salvar_relatorio()
        self.adicionar_log(f"Relatório criado: {os.path.basename(self.report_path)}")

    def atualizar_relatorio(self, dados):
        self.report_rows.append(dados)
        self.salvar_relatorio()
        self.adicionar_log(f"Relatório atualizado (Contrato {dados.get('Contrato', '')})")

    def salvar_relatorio(self):
        wb = Workbook()
        ws = wb.active
        ws.title = "Relatório"
        ws.append(self.report_columns)
        for linha in self.report_rows:
            ws.append([linha.get(coluna, "") for coluna in self.report_columns])
        wb.save(self.report_path)

    def obter_caminho_base_whatsapp_da_cobranca(self):
        if self.whatsapp_base_output_path:
            return self.whatsapp_base_output_path
        if self.report_path:
            pasta = os.path.dirname(self.report_path) or os.getcwd()
            nome_base = os.path.splitext(os.path.basename(self.report_path))[0]
            if nome_base.startswith("Relatorio_Cobranca_"):
                nome_base = nome_base.replace("Relatorio_Cobranca_", "", 1)
            self.whatsapp_base_output_path = os.path.join(pasta, f"Base_WhatsApp_{nome_base}.xlsx")
        else:
            timestamp = time.strftime("%Y%m%d_%H%M%S")
            self.whatsapp_base_output_path = os.path.join(os.getcwd(), f"Base_WhatsApp_{timestamp}.xlsx")
        return self.whatsapp_base_output_path

    def linha_apta_para_base_whatsapp(self, linha):
        return bool(linha.get("Contrato")) and bool(linha.get("Link")) and bool(
            self.normalizar_telefone_whatsapp(linha.get("Telefone"))
        )

    def atualizar_base_whatsapp_da_cobranca(self):
        if not self.report_rows:
            return None

        caminho = self.obter_caminho_base_whatsapp_da_cobranca()
        colunas = [
            "Contrato", "Nome", "Telefone", "Valor a Cobrar", "Descricao Cobranca",
            "Link", "Email Cliente", "Status Email", "Status Final", "Data/Hora", "Erro"
        ]
        linhas_aptas = [linha for linha in self.report_rows if self.linha_apta_para_base_whatsapp(linha)]

        wb = Workbook()
        ws = wb.active
        ws.title = "Base WhatsApp"
        ws.append(colunas)
        for linha in linhas_aptas:
            ws.append([linha.get(coluna, "") for coluna in colunas])
        wb.save(caminho)

        self.whatsapp_report_input_path = caminho
        try:
            self.whatsapp_df_base, self.whatsapp_df_aptos = self.carregar_relatorio_whatsapp(caminho)
            self.whatsapp_total_aptos = len(self.whatsapp_df_aptos)
            if hasattr(self, "label_relatorio_whatsapp"):
                # A atualização pode ocorrer na thread da cobrança; agende a
                # alteração visual na thread principal do Tkinter.
                try:
                    self.root.after(0, self.atualizar_interface_whatsapp)
                except Exception:
                    self.atualizar_interface_whatsapp()
            self.adicionar_log_whatsapp(
                f"Base para WhatsApp atualizada: {os.path.basename(caminho)} | "
                f"Aptos: {self.whatsapp_total_aptos}"
            )
        except Exception as exc:
            self.adicionar_log_whatsapp(f"Nao foi possivel atualizar a base do WhatsApp: {exc}")
        return caminho

    def criar_relatorio_whatsapp(self):
        timestamp = time.strftime("%Y%m%d_%H%M%S")
        if self.whatsapp_report_input_path:
            pasta = os.path.dirname(self.whatsapp_report_input_path)
            nome_base = os.path.splitext(os.path.basename(self.whatsapp_report_input_path))[0]
            self.whatsapp_report_output_path = os.path.join(pasta, f"Relatorio_WhatsApp_{nome_base}_{timestamp}.xlsx")
        else:
            self.whatsapp_report_output_path = f"Relatorio_WhatsApp_{timestamp}.xlsx"

        self.whatsapp_report_columns = [
            "Contrato", "Nome", "Telefone", "Valor a Cobrar", "Descricao Cobranca",
            "Link", "Status WhatsApp", "Status Final", "Data/Hora", "Erro"
        ]
        self.whatsapp_report_rows = []
        self.salvar_relatorio_whatsapp()
        self.adicionar_log_whatsapp(f"Relatório do WhatsApp criado: {os.path.basename(self.whatsapp_report_output_path)}")

    def atualizar_relatorio_whatsapp(self, dados):
        self.whatsapp_report_rows.append(dados)
        self.salvar_relatorio_whatsapp()
        self.adicionar_log_whatsapp(f"Relatório do WhatsApp atualizado (Contrato {dados.get('Contrato', '')})")

    def salvar_relatorio_whatsapp(self):
        wb = Workbook()
        ws = wb.active
        ws.title = "Relatorio WhatsApp"
        ws.append(self.whatsapp_report_columns)
        for linha in self.whatsapp_report_rows:
            ws.append([linha.get(coluna, "") for coluna in self.whatsapp_report_columns])
        wb.save(self.whatsapp_report_output_path)

    # =========================
    # INTERFACE
    # =========================
    def chave_credencial(self, sufixo):
        return f"{self.CREDENTIAL_MODULE_KEY}:{sufixo}"

    def carregar_credenciais_salvas(self):
        if keyring is None:
            return
        try:
            usuario = keyring.get_password(self.CREDENTIAL_SERVICE, self.chave_credencial("usuario")) or ""
            senha = keyring.get_password(self.CREDENTIAL_SERVICE, self.chave_credencial("senha")) or ""
            if usuario:
                self.entry_usuario.delete(0, "end")
                self.entry_usuario.insert(0, usuario)
            if senha:
                self.entry_senha.delete(0, "end")
                self.entry_senha.insert(0, senha)
        except Exception:
            pass

    def salvar_credenciais(self):
        if keyring is None:
            messagebox.showwarning("Salvar acesso", "Biblioteca keyring nao esta disponivel neste ambiente.")
            return
        usuario = self.entry_usuario.get().strip()
        senha = self.entry_senha.get().strip()
        if not usuario or not senha:
            messagebox.showwarning("Salvar acesso", "Preencha usuario e senha antes de salvar.")
            return
        try:
            keyring.set_password(self.CREDENTIAL_SERVICE, self.chave_credencial("usuario"), usuario)
            keyring.set_password(self.CREDENTIAL_SERVICE, self.chave_credencial("senha"), senha)
            messagebox.showinfo("Salvar acesso", "Usuario e senha salvos neste computador.")
        except Exception as exc:
            messagebox.showerror("Salvar acesso", f"Nao foi possivel salvar o acesso:\n{exc}")

    def limpar_credenciais(self):
        if keyring is not None:
            for sufixo in ("usuario", "senha"):
                try:
                    keyring.delete_password(self.CREDENTIAL_SERVICE, self.chave_credencial(sufixo))
                except Exception:
                    pass
        self.entry_usuario.delete(0, "end")
        self.entry_senha.delete(0, "end")
        messagebox.showinfo("Limpar acesso", "Acesso removido deste computador.")

    def criar_secao_card(self, parent, titulo, subtitulo=""):
        frame = ctk.CTkFrame(
            parent,
            fg_color=self.CARD_BG,
            corner_radius=14,
            border_width=1,
            border_color=self.CARD_BORDER,
        )
        cabecalho = ctk.CTkFrame(frame, fg_color="transparent")
        cabecalho.pack(fill="x", padx=18, pady=(14, 10))
        ctk.CTkLabel(
            cabecalho,
            text=titulo,
            text_color=self.PRIMARY_TEXT,
            font=("Segoe UI", 15, "bold"),
        ).pack(anchor="w")
        if subtitulo:
            ctk.CTkLabel(
                cabecalho,
                text=subtitulo,
                text_color=self.MUTED_TEXT,
                font=("Segoe UI", 12),
                justify="left",
                wraplength=290,
            ).pack(anchor="w", pady=(4, 0))
        return frame

    def criar_kpi_card(self, parent, rotulo, valor_inicial, cor_destaque):
        card = ctk.CTkFrame(
            parent,
            fg_color=self.CARD_BG,
            corner_radius=14,
            border_width=1,
            border_color=self.CARD_BORDER,
        )
        accent = ctk.CTkFrame(
            card,
            width=5,
            height=40,
            fg_color=cor_destaque,
            corner_radius=999,
        )
        accent.pack(side="left", padx=(0, 0), pady=10)
        accent.pack_propagate(False)
        conteudo = ctk.CTkFrame(card, fg_color="transparent")
        conteudo.pack(side="left", fill="both", expand=True, padx=14, pady=10)
        ctk.CTkLabel(
            conteudo,
            text=rotulo.upper(),
            text_color=self.MUTED_TEXT,
            font=("Segoe UI", 9, "bold"),
        ).pack(anchor="w")
        label = ctk.CTkLabel(
            conteudo,
            text=valor_inicial,
            text_color=self.PRIMARY_TEXT,
            font=("Segoe UI", 14, "bold"),
            anchor="w",
            justify="left",
            wraplength=165,
        )
        label.pack(fill="x", pady=(3, 0))
        return card, label

    def _criar_interface_anterior(self):
        shell = ctk.CTkFrame(self.root, fg_color=self.MAIN_BG, corner_radius=0)
        shell.pack(fill="both", expand=True)

        sidebar = ctk.CTkFrame(shell, width=248, fg_color=self.SIDEBAR_BG, corner_radius=0)
        sidebar.pack(side="left", fill="y")
        sidebar.pack_propagate(False)

        marca = ctk.CTkFrame(sidebar, fg_color="transparent")
        marca.pack(fill="x", padx=24, pady=(30, 24))
        logo = self.carregar_logo(reducao=2)
        if logo:
            ctk.CTkLabel(marca, text="", image=logo).pack(anchor="w", pady=(0, 18))
        ctk.CTkLabel(
            marca,
            text="CENTRAL DE\nCOBRANÇA",
            text_color="#ffffff",
            font=("Segoe UI", 24, "bold"),
            justify="left",
        ).pack(anchor="w")
        ctk.CTkLabel(
            marca,
            text="Mensal  •  Quinzenal",
            text_color=self.SIDEBAR_MUTED,
            font=("Segoe UI", 12),
        ).pack(anchor="w", pady=(8, 0))

        api_badge = ctk.CTkFrame(sidebar, fg_color="#203b31", corner_radius=12)
        api_badge.pack(fill="x", padx=24, pady=(0, 28))
        ctk.CTkLabel(
            api_badge,
            text="API + WHATSAPP PESSOAL",
            text_color="#85e0b1",
            font=("Segoe UI", 11, "bold"),
        ).pack(anchor="w", padx=14, pady=(11, 2))
        ctk.CTkLabel(
            api_badge,
            text="Coral via API; envio manual",
            text_color="#c7d9d0",
            font=("Segoe UI", 11),
        ).pack(anchor="w", padx=14, pady=(0, 11))

        fluxo = ctk.CTkFrame(sidebar, fg_color="transparent")
        fluxo.pack(fill="x", padx=24)
        ctk.CTkLabel(
            fluxo,
            text="FLUXO OPERACIONAL",
            text_color="#7f8999",
            font=("Segoe UI", 10, "bold"),
        ).pack(anchor="w", pady=(0, 12))
        for numero, texto in (
            ("01", "Validar a campanha"),
            ("02", "Processar cartões"),
            ("03", "Gerar links"),
            ("04", "Enviar comunicações"),
        ):
            linha = ctk.CTkFrame(fluxo, fg_color="transparent")
            linha.pack(fill="x", pady=6)
            ctk.CTkLabel(
                linha,
                text=numero,
                width=30,
                height=26,
                corner_radius=8,
                fg_color="#292f3a",
                text_color="#d7dce4",
                font=("Segoe UI", 10, "bold"),
            ).pack(side="left")
            ctk.CTkLabel(
                linha,
                text=texto,
                text_color="#d7dce4",
                font=("Segoe UI", 12),
            ).pack(side="left", padx=(10, 0))

        ctk.CTkLabel(
            sidebar,
            text="SISTEMA FOCO\nFinanceiro  •  v1.1.25",
            text_color="#7f8999",
            font=("Segoe UI", 10),
            justify="left",
        ).pack(side="bottom", anchor="w", padx=24, pady=26)

        main = ctk.CTkScrollableFrame(
            shell,
            fg_color=self.MAIN_BG,
            corner_radius=0,
            scrollbar_button_color="#cfd5dc",
            scrollbar_button_hover_color="#aeb7c2",
        )
        main.pack(side="left", fill="both", expand=True)

        conteudo = ctk.CTkFrame(main, fg_color="transparent")
        conteudo.pack(fill="both", expand=True, padx=28, pady=26)

        header = ctk.CTkFrame(conteudo, fg_color="transparent")
        header.pack(fill="x", pady=(0, 20))
        header_texto = ctk.CTkFrame(header, fg_color="transparent")
        header_texto.pack(side="left", fill="x", expand=True)
        ctk.CTkLabel(
            header_texto,
            text="Operação de cobrança",
            text_color=self.PRIMARY_TEXT,
            font=("Segoe UI", 29, "bold"),
        ).pack(anchor="w")
        ctk.CTkLabel(
            header_texto,
            text="Configure a campanha, carregue a base e acompanhe o processamento em tempo real.",
            text_color=self.MUTED_TEXT,
            font=("Segoe UI", 13),
        ).pack(anchor="w", pady=(5, 0))
        status = ctk.CTkFrame(header, fg_color="#eaf7f0", corner_radius=12)
        status.pack(side="right", padx=(16, 0))
        ctk.CTkLabel(
            status,
            text="SISTEMA PRONTO",
            text_color=self.SUCCESS_TEXT,
            font=("Segoe UI", 10, "bold"),
        ).pack(padx=16, pady=10)

        configuracao = ctk.CTkFrame(conteudo, fg_color="transparent")
        configuracao.pack(fill="x", pady=(0, 14))
        configuracao.grid_columnconfigure((0, 1), weight=1, uniform="config")

        frame_login = self.criar_secao_card(
            configuracao,
            "Acesso ao Coral",
            "Credenciais utilizadas somente para autenticação segura na API.",
        )
        frame_login.grid(row=0, column=0, sticky="nsew", padx=(0, 7))
        login_grid = ctk.CTkFrame(frame_login, fg_color="transparent")
        login_grid.pack(fill="x", padx=22, pady=(0, 22))
        login_grid.grid_columnconfigure((0, 1), weight=1, uniform="login")
        ctk.CTkLabel(login_grid, text="Usuário", font=("Segoe UI", 12, "bold"), text_color=self.PRIMARY_TEXT).grid(row=0, column=0, sticky="w", padx=(0, 7), pady=(0, 6))
        ctk.CTkLabel(login_grid, text="Senha", font=("Segoe UI", 12, "bold"), text_color=self.PRIMARY_TEXT).grid(row=0, column=1, sticky="w", padx=(7, 0), pady=(0, 6))
        self.entry_usuario = ctk.CTkEntry(
            login_grid,
            height=44,
            corner_radius=10,
            fg_color=self.INPUT_BG,
            border_color=self.CARD_BORDER,
            placeholder_text="Usuário Coral",
        )
        self.entry_usuario.grid(row=1, column=0, sticky="ew", padx=(0, 7))
        self.entry_senha = ctk.CTkEntry(
            login_grid,
            height=44,
            corner_radius=10,
            fg_color=self.INPUT_BG,
            border_color=self.CARD_BORDER,
            placeholder_text="Senha",
            show="*",
        )
        self.entry_senha.grid(row=1, column=1, sticky="ew", padx=(7, 0))
        credenciais_box = ctk.CTkFrame(login_grid, fg_color="transparent")
        credenciais_box.grid(row=2, column=0, columnspan=2, sticky="w", pady=(14, 0))
        ctk.CTkButton(
            credenciais_box,
            text="Salvar acesso",
            command=self.salvar_credenciais,
            height=36,
            width=132,
            corner_radius=9,
            fg_color=self.PRIMARY_TEXT,
            hover_color="#2a3545",
            font=("Segoe UI", 12, "bold"),
        ).pack(side="left", padx=(0, 8))
        ctk.CTkButton(
            credenciais_box,
            text="Limpar",
            command=self.limpar_credenciais,
            height=36,
            width=92,
            corner_radius=9,
            fg_color="#ffffff",
            text_color=self.MUTED_TEXT,
            hover_color="#f0f2f5",
            border_width=1,
            border_color=self.CARD_BORDER,
            font=("Segoe UI", 12, "bold"),
        ).pack(side="left")
        self.carregar_credenciais_salvas()

        frame_config = self.criar_secao_card(
            configuracao,
            "Configuração da campanha",
            "Escolha a régua correta e defina uma cópia opcional dos e-mails.",
        )
        frame_config.grid(row=0, column=1, sticky="nsew", padx=(7, 0))
        config_grid = ctk.CTkFrame(frame_config, fg_color="transparent")
        config_grid.pack(fill="x", padx=22, pady=(0, 22))
        config_grid.grid_columnconfigure((0, 1), weight=1, uniform="campaign")
        ctk.CTkLabel(config_grid, text="Modalidade", font=("Segoe UI", 12, "bold"), text_color=self.PRIMARY_TEXT).grid(row=0, column=0, sticky="w", padx=(0, 7), pady=(0, 6))
        ctk.CTkLabel(config_grid, text="E-mail em cópia", font=("Segoe UI", 12, "bold"), text_color=self.PRIMARY_TEXT).grid(row=0, column=1, sticky="w", padx=(7, 0), pady=(0, 6))
        self.var_modalidade = tk.StringVar(value=self.MODALIDADE_MENSAL)
        self.combo_modalidade = ctk.CTkComboBox(
            config_grid,
            variable=self.var_modalidade,
            values=[self.MODALIDADE_MENSAL, self.MODALIDADE_QUINZENAL],
            state="readonly",
            height=44,
            corner_radius=10,
            fg_color=self.INPUT_BG,
            border_color=self.CARD_BORDER,
            button_color=self.PRIMARY_TEXT,
            button_hover_color="#2a3545",
            command=lambda _valor: self.ao_alterar_modalidade(),
        )
        self.combo_modalidade.grid(row=1, column=0, sticky="ew", padx=(0, 7))
        self.entry_email_copia = ctk.CTkEntry(
            config_grid,
            height=44,
            corner_radius=10,
            fg_color=self.INPUT_BG,
            border_color=self.CARD_BORDER,
            placeholder_text="Opcional",
        )
        self.entry_email_copia.grid(row=1, column=1, sticky="ew", padx=(7, 0))
        ctk.CTkLabel(
            config_grid,
            text="Cartões, links e comunicações são processados integralmente pelas APIs do Coral.",
            text_color=self.MUTED_TEXT,
            font=("Segoe UI", 11),
            justify="left",
            wraplength=280,
        ).grid(row=2, column=0, columnspan=2, sticky="w", pady=(14, 0))

        frame_planilha = self.criar_secao_card(
            conteudo,
            "Base da campanha",
            "Selecione a planilha validada que contém os contratos aptos para processamento.",
        )
        frame_planilha.pack(fill="x", pady=(0, 14))
        planilha_box = ctk.CTkFrame(frame_planilha, fg_color="transparent")
        planilha_box.pack(fill="x", padx=22, pady=(0, 22))
        self.btn_planilha = ctk.CTkButton(
            planilha_box,
            text="Selecionar planilha",
            command=self.selecionar_planilha,
            height=44,
            width=178,
            corner_radius=10,
            fg_color=self.BUTTON_BG,
            hover_color=self.BUTTON_ACTIVE_BG,
            font=("Segoe UI", 13, "bold"),
        )
        self.btn_planilha.pack(side="left", padx=(0, 18))
        info_planilha = ctk.CTkFrame(planilha_box, fg_color="transparent")
        info_planilha.pack(side="left", fill="x", expand=True)
        self.label_planilha = ctk.CTkLabel(
            info_planilha,
            text="Nenhuma planilha selecionada",
            text_color=self.MUTED_TEXT,
            font=("Segoe UI", 12),
            anchor="w",
            justify="left",
        )
        self.label_planilha.pack(fill="x")
        self.label_aptos = ctk.CTkLabel(
            info_planilha,
            text=f"0 contratos aptos para cobrança {self.var_modalidade.get().lower()}",
            text_color=self.PRIMARY_TEXT,
            font=("Segoe UI", 13, "bold"),
            anchor="w",
            justify="left",
        )
        self.label_aptos.pack(fill="x", pady=(5, 0))

        resumo = ctk.CTkFrame(conteudo, fg_color="transparent")
        resumo.pack(fill="x", pady=(0, 14))
        resumo.grid_columnconfigure((0, 1, 2), weight=1, uniform="kpi")
        card_cartao, self.label_total_cartao = self.criar_kpi_card(
            resumo, "Cartão", "0 aprovadas", self.SUCCESS_TEXT
        )
        card_cartao.grid(row=0, column=0, sticky="nsew", padx=(0, 7))
        card_comunicacao, self.label_total_email = self.criar_kpi_card(
            resumo, "Comunicações", "E-mail 0\nWhatsApp 0", self.INFO_BLUE
        )
        card_comunicacao.grid(row=0, column=1, sticky="nsew", padx=7)
        card_erros, self.label_total_erros = self.criar_kpi_card(
            resumo, "Atenção", "0 com erro", self.BUTTON_BG
        )
        card_erros.grid(row=0, column=2, sticky="nsew", padx=(7, 0))

        operacao = ctk.CTkFrame(conteudo, fg_color="transparent")
        operacao.pack(fill="both", expand=True)
        operacao.grid_columnconfigure(0, weight=1)
        operacao.grid_columnconfigure(1, weight=2)

        frame_execucao = self.criar_secao_card(
            operacao,
            "Execução",
            "O processamento pode ser pausado ou interrompido em pontos seguros.",
        )
        frame_execucao.grid(row=0, column=0, sticky="nsew", padx=(0, 7))
        exec_box = ctk.CTkFrame(frame_execucao, fg_color="transparent")
        exec_box.pack(fill="both", expand=True, padx=22, pady=(0, 22))
        self.label_progresso = ctk.CTkLabel(
            exec_box,
            text="0/0  •  Aguardando início",
            text_color=self.PRIMARY_TEXT,
            font=("Segoe UI", 13, "bold"),
            anchor="w",
        )
        self.label_progresso.pack(fill="x", pady=(0, 10))
        self.progress = BarraProgressoAdapter(
            ctk.CTkProgressBar(
                exec_box,
                height=10,
                corner_radius=999,
                progress_color=self.BUTTON_BG,
                fg_color="#e7eaee",
            )
        )
        self.progress.pack(fill="x", pady=(0, 20))
        self.progress.widget.set(0)
        self.btn_iniciar = ctk.CTkButton(
            exec_box,
            text="Iniciar processamento",
            command=self.iniciar_robo,
            height=48,
            corner_radius=11,
            fg_color=self.BUTTON_BG,
            hover_color=self.BUTTON_ACTIVE_BG,
            font=("Segoe UI", 14, "bold"),
        )
        self.btn_iniciar.pack(fill="x", pady=(0, 9))
        controles = ctk.CTkFrame(exec_box, fg_color="transparent")
        controles.pack(fill="x")
        controles.grid_columnconfigure((0, 1), weight=1, uniform="controls")
        self.btn_pausar = ctk.CTkButton(
            controles,
            text="Pausar",
            command=self.alternar_pausa,
            state="disabled",
            height=42,
            corner_radius=10,
            fg_color="#ffffff",
            text_color=self.PRIMARY_TEXT,
            hover_color="#f0f2f5",
            border_width=1,
            border_color=self.CARD_BORDER,
            font=("Segoe UI", 12, "bold"),
        )
        self.btn_pausar.grid(row=0, column=0, sticky="ew", padx=(0, 5))
        self.btn_parar = ctk.CTkButton(
            controles,
            text="Interromper",
            command=self.solicitar_parada,
            state="disabled",
            height=42,
            corner_radius=10,
            fg_color="#ffffff",
            text_color=self.BUTTON_BG,
            hover_color=self.SOFT_RED,
            border_width=1,
            border_color="#f1c9cc",
            font=("Segoe UI", 12, "bold"),
        )
        self.btn_parar.grid(row=0, column=1, sticky="ew", padx=(5, 0))

        frame_logs = self.criar_secao_card(
            operacao,
            "Atividade em tempo real",
            "Eventos técnicos e resultados da campanha atual.",
        )
        frame_logs.grid(row=0, column=1, sticky="nsew", padx=(7, 0))
        logs_box = ctk.CTkFrame(frame_logs, fg_color="transparent")
        logs_box.pack(fill="both", expand=True, padx=22, pady=(0, 22))
        self.txt_logs = ctk.CTkTextbox(
            logs_box,
            height=230,
            corner_radius=12,
            fg_color="#151922",
            border_width=0,
            text_color="#d9e0e9",
            font=("Consolas", 11),
            scrollbar_button_color="#3b4350",
            scrollbar_button_hover_color="#505a69",
        )
        self.txt_logs.pack(fill="both", expand=True)
        self.txt_logs.configure(state="disabled")

    def criar_interface(self):
        shell = ctk.CTkFrame(self.root, fg_color=self.MAIN_BG, corner_radius=0)
        shell.pack(fill="both", expand=True)

        header = ctk.CTkFrame(shell, fg_color="#ffffff", corner_radius=0, height=60)
        header.pack(fill="x")
        header.pack_propagate(False)
        logo = self.carregar_logo(reducao=2)
        if logo:
            ctk.CTkLabel(header, text="", image=logo).pack(side="left", padx=(20, 14))
        titulo_box = ctk.CTkFrame(header, fg_color="transparent")
        titulo_box.pack(side="left", fill="y", pady=8)
        ctk.CTkLabel(
            titulo_box,
            text="Cobrança",
            text_color=self.PRIMARY_TEXT,
            font=("Segoe UI", 20, "bold"),
        ).pack(anchor="w")
        ctk.CTkLabel(
            titulo_box,
            text="Mensal e Quinzenal",
            text_color=self.MUTED_TEXT,
            font=("Segoe UI", 11),
        ).pack(anchor="w")
        ctk.CTkLabel(
            header,
            text="v1.1.25",
            fg_color="#f1f5f9",
            text_color=self.MUTED_TEXT,
            corner_radius=8,
            font=("Segoe UI", 10, "bold"),
        ).pack(side="right", padx=20, ipadx=10, ipady=4)
        ctk.CTkFrame(shell, height=2, fg_color=self.BUTTON_BG, corner_radius=0).pack(fill="x")

        # Tabview principal: Cobrança e WhatsApp separados
        self.tabview = ctk.CTkTabview(
            shell,
            fg_color=self.MAIN_BG,
            segmented_button_selected_color=self.BUTTON_BG,
            segmented_button_selected_hover_color=self.BUTTON_ACTIVE_BG,
            segmented_button_unselected_color="#e2e8f0",
            segmented_button_unselected_hover_color="#cbd5e1",
            text_color="#18212f",
            corner_radius=10,
        )
        self.tabview.pack(fill="both", expand=True, padx=14, pady=(8, 12))

        tab_cobranca = self.tabview.add("Cobrança")
        tab_whatsapp = self.tabview.add("WhatsApp")
        tab_cobranca.configure(fg_color=self.MAIN_BG)
        tab_whatsapp.configure(fg_color=self.MAIN_BG)

        # ==========================================
        # ABA 1: COBRANÇA
        # ==========================================
        scroll_cobranca = ctk.CTkScrollableFrame(
            tab_cobranca,
            fg_color=self.MAIN_BG,
            corner_radius=0,
            scrollbar_button_color="#d7d7d7",
            scrollbar_button_hover_color="#bdbdbd",
        )
        scroll_cobranca.pack(fill="both", expand=True)
        conteudo_cobranca = ctk.CTkFrame(scroll_cobranca, fg_color="transparent")
        conteudo_cobranca.pack(fill="both", expand=True, padx=6, pady=4)

        # Configuração de Acesso e Modalidade
        frame_config = self.criar_secao_card(conteudo_cobranca, "Configuração")
        frame_config.pack(fill="x", pady=(0, 8))
        config = ctk.CTkFrame(frame_config, fg_color="transparent")
        config.pack(fill="x", padx=18, pady=(0, 14))
        config.grid_columnconfigure((0, 1, 2, 3), weight=1, uniform="config")

        for coluna, texto in enumerate(("Usuário", "Senha", "Modalidade", "E-mail em cópia")):
            ctk.CTkLabel(
                config,
                text=texto,
                text_color=self.PRIMARY_TEXT,
                font=("Segoe UI", 11, "bold"),
            ).grid(row=0, column=coluna, sticky="w", padx=(0 if coluna == 0 else 5, 5), pady=(0, 4))

        self.entry_usuario = ctk.CTkEntry(
            config,
            height=38,
            corner_radius=8,
            fg_color=self.INPUT_BG,
            border_color=self.CARD_BORDER,
            placeholder_text="Usuário Coral",
        )
        self.entry_usuario.grid(row=1, column=0, sticky="ew", padx=(0, 5))
        self.entry_senha = ctk.CTkEntry(
            config,
            height=38,
            corner_radius=8,
            fg_color=self.INPUT_BG,
            border_color=self.CARD_BORDER,
            placeholder_text="Senha",
            show="*",
        )
        self.entry_senha.grid(row=1, column=1, sticky="ew", padx=5)
        self.var_modalidade = tk.StringVar(value=self.MODALIDADE_MENSAL)
        self.combo_modalidade = ctk.CTkComboBox(
            config,
            variable=self.var_modalidade,
            values=[self.MODALIDADE_MENSAL, self.MODALIDADE_QUINZENAL],
            state="readonly",
            height=38,
            corner_radius=8,
            fg_color=self.INPUT_BG,
            border_color=self.CARD_BORDER,
            button_color=self.BUTTON_BG,
            button_hover_color=self.BUTTON_ACTIVE_BG,
            command=lambda _valor: self.ao_alterar_modalidade(),
        )
        self.combo_modalidade.grid(row=1, column=2, sticky="ew", padx=5)
        self.entry_email_copia = ctk.CTkEntry(
            config,
            height=38,
            corner_radius=8,
            fg_color=self.INPUT_BG,
            border_color=self.CARD_BORDER,
            placeholder_text="Opcional",
        )
        self.entry_email_copia.grid(row=1, column=3, sticky="ew", padx=(5, 0))

        acesso = ctk.CTkFrame(config, fg_color="transparent")
        acesso.grid(row=2, column=0, columnspan=2, sticky="w", pady=(8, 0))
        ctk.CTkButton(
            acesso,
            text="Salvar acesso",
            command=self.salvar_credenciais,
            height=30,
            width=100,
            corner_radius=7,
            fg_color=self.BUTTON_BG,
            hover_color=self.BUTTON_ACTIVE_BG,
            font=("Segoe UI", 11, "bold"),
        ).pack(side="left", padx=(0, 6))
        ctk.CTkButton(
            acesso,
            text="Limpar",
            command=self.limpar_credenciais,
            height=30,
            width=70,
            corner_radius=7,
            fg_color="#ffffff",
            text_color=self.MUTED_TEXT,
            hover_color="#f1f1f1",
            border_width=1,
            border_color=self.CARD_BORDER,
            font=("Segoe UI", 11, "bold"),
        ).pack(side="left")
        self.carregar_credenciais_salvas()

        # Planilha
        frame_planilha = self.criar_secao_card(conteudo_cobranca, "Planilha da Campanha")
        frame_planilha.pack(fill="x", pady=(0, 8))
        planilha = ctk.CTkFrame(frame_planilha, fg_color="transparent")
        planilha.pack(fill="x", padx=18, pady=(0, 14))
        self.btn_planilha = ctk.CTkButton(
            planilha,
            text="Selecionar arquivo",
            command=self.selecionar_planilha,
            height=36,
            width=140,
            corner_radius=8,
            fg_color=self.BUTTON_BG,
            hover_color=self.BUTTON_ACTIVE_BG,
            font=("Segoe UI", 11, "bold"),
        )
        self.btn_planilha.pack(side="left", padx=(0, 14))
        planilha_info = ctk.CTkFrame(planilha, fg_color="transparent")
        planilha_info.pack(side="left", fill="x", expand=True)
        self.label_planilha = ctk.CTkLabel(
            planilha_info,
            text="Nenhuma planilha selecionada",
            text_color=self.MUTED_TEXT,
            font=("Segoe UI", 11),
            anchor="w",
        )
        self.label_planilha.pack(fill="x")
        self.label_aptos = ctk.CTkLabel(
            planilha_info,
            text="0 contratos aptos",
            text_color=self.PRIMARY_TEXT,
            font=("Segoe UI", 12, "bold"),
            anchor="w",
        )
        self.label_aptos.pack(fill="x", pady=(2, 0))

        # Resumo KPIs Cobrança
        resumo = ctk.CTkFrame(conteudo_cobranca, fg_color="transparent")
        resumo.pack(fill="x", pady=(0, 8))
        resumo.grid_columnconfigure((0, 1), weight=1, uniform="kpi")
        card_cartao, self.label_total_cartao = self.criar_kpi_card(
            resumo, "Cartão", "0 aprovadas", self.BUTTON_BG
        )
        card_cartao.grid(row=0, column=0, sticky="nsew", padx=(0, 4))
        card_erros, self.label_total_erros = self.criar_kpi_card(
            resumo, "Erros", "0 com erro", self.BUTTON_BG
        )
        card_erros.grid(row=0, column=1, sticky="nsew", padx=(4, 0))

        # Execução & Logs da Cobrança
        operacao = ctk.CTkFrame(conteudo_cobranca, fg_color="transparent")
        operacao.pack(fill="both", expand=True)
        operacao.grid_columnconfigure(0, weight=1)
        operacao.grid_columnconfigure(1, weight=2)

        frame_execucao = self.criar_secao_card(operacao, "Execução")
        frame_execucao.grid(row=0, column=0, sticky="nsew", padx=(0, 4))
        exec_box = ctk.CTkFrame(frame_execucao, fg_color="transparent")
        exec_box.pack(fill="both", expand=True, padx=16, pady=(0, 14))
        self.label_progresso = ctk.CTkLabel(
            exec_box,
            text="0/0  •  Aguardando",
            text_color=self.PRIMARY_TEXT,
            font=("Segoe UI", 11, "bold"),
            anchor="w",
        )
        self.label_progresso.pack(fill="x", pady=(0, 6))
        self.progress = BarraProgressoAdapter(
            ctk.CTkProgressBar(
                exec_box,
                height=8,
                corner_radius=999,
                progress_color=self.BUTTON_BG,
                fg_color="#ededed",
            )
        )
        self.progress.pack(fill="x", pady=(0, 12))
        self.progress.widget.set(0)
        self.btn_iniciar = ctk.CTkButton(
            exec_box,
            text="Iniciar Cobrança",
            command=self.iniciar_robo,
            height=40,
            corner_radius=8,
            fg_color=self.BUTTON_BG,
            hover_color=self.BUTTON_ACTIVE_BG,
            font=("Segoe UI", 12, "bold"),
        )
        self.btn_iniciar.pack(fill="x", pady=(0, 6))
        controles = ctk.CTkFrame(exec_box, fg_color="transparent")
        controles.pack(fill="x")
        controles.grid_columnconfigure((0, 1), weight=1, uniform="controle")
        self.btn_pausar = ctk.CTkButton(
            controles,
            text="Pausar",
            command=self.alternar_pausa,
            state="disabled",
            height=34,
            corner_radius=7,
            fg_color="#ffffff",
            text_color=self.PRIMARY_TEXT,
            hover_color="#f1f1f1",
            border_width=1,
            border_color=self.CARD_BORDER,
            font=("Segoe UI", 10, "bold"),
        )
        self.btn_pausar.grid(row=0, column=0, sticky="ew", padx=(0, 3))
        self.btn_parar = ctk.CTkButton(
            controles,
            text="Parar",
            command=self.solicitar_parada,
            state="disabled",
            height=34,
            corner_radius=7,
            fg_color="#ffffff",
            text_color=self.BUTTON_BG,
            hover_color=self.SOFT_RED,
            border_width=1,
            border_color="#efc8cb",
            font=("Segoe UI", 10, "bold"),
        )
        self.btn_parar.grid(row=0, column=1, sticky="ew", padx=(3, 0))

        frame_logs = self.criar_secao_card(operacao, "Auditoria e Logs")
        frame_logs.grid(row=0, column=1, sticky="nsew", padx=(4, 0))
        logs_box = ctk.CTkFrame(frame_logs, fg_color="transparent")
        logs_box.pack(fill="both", expand=True, padx=16, pady=(0, 14))
        self.txt_logs = ctk.CTkTextbox(
            logs_box,
            height=140,
            corner_radius=8,
            fg_color="#fafafa",
            border_width=1,
            border_color=self.CARD_BORDER,
            text_color="#353535",
            font=("Consolas", 10),
            scrollbar_button_color="#d8d8d8",
            scrollbar_button_hover_color="#bdbdbd",
        )
        self.txt_logs.pack(fill="both", expand=True)
        self.txt_logs.configure(state="disabled")

        # ==========================================
        # ABA 2: WHATSAPP
        # ==========================================
        scroll_whatsapp = ctk.CTkScrollableFrame(
            tab_whatsapp,
            fg_color=self.MAIN_BG,
            corner_radius=0,
            scrollbar_button_color="#d7d7d7",
            scrollbar_button_hover_color="#bdbdbd",
        )
        scroll_whatsapp.pack(fill="both", expand=True)
        conteudo_whatsapp = ctk.CTkFrame(scroll_whatsapp, fg_color="transparent")
        conteudo_whatsapp.pack(fill="both", expand=True, padx=6, pady=4)

        # Relatório de Cobrança (Origem dos Links)
        frame_rel_whats = self.criar_secao_card(conteudo_whatsapp, "Relatório da Cobrança")
        frame_rel_whats.pack(fill="x", pady=(0, 8))
        rel_box = ctk.CTkFrame(frame_rel_whats, fg_color="transparent")
        rel_box.pack(fill="x", padx=18, pady=(0, 14))
        self.btn_selecionar_relatorio_whatsapp = ctk.CTkButton(
            rel_box,
            text="Selecionar Relatório",
            command=self.selecionar_relatorio_whatsapp,
            height=36,
            width=160,
            corner_radius=8,
            fg_color=self.BUTTON_BG,
            hover_color=self.BUTTON_ACTIVE_BG,
            font=("Segoe UI", 11, "bold"),
        )
        self.btn_selecionar_relatorio_whatsapp.pack(side="left", padx=(0, 14))
        rel_info = ctk.CTkFrame(rel_box, fg_color="transparent")
        rel_info.pack(side="left", fill="x", expand=True)
        self.label_relatorio_whatsapp = ctk.CTkLabel(
            rel_info,
            text="Nenhum relatório selecionado",
            text_color=self.MUTED_TEXT,
            font=("Segoe UI", 11),
            anchor="w",
        )
        self.label_relatorio_whatsapp.pack(fill="x")
        self.label_whatsapp_aptos = ctk.CTkLabel(
            rel_info,
            text="Contratos aptos para envio no WhatsApp: 0",
            text_color=self.PRIMARY_TEXT,
            font=("Segoe UI", 12, "bold"),
            anchor="w",
        )
        self.label_whatsapp_aptos.pack(fill="x", pady=(2, 0))

        # Resumo KPI Comunicações
        resumo_whats = ctk.CTkFrame(conteudo_whatsapp, fg_color="transparent")
        resumo_whats.pack(fill="x", pady=(0, 8))
        card_comunicacao, self.label_total_email = self.criar_kpi_card(
            resumo_whats, "Comunicações", "E-mail 0\nWhatsApp 0", "#25D366"
        )
        card_comunicacao.pack(fill="x")

        # Execução & Logs do WhatsApp
        operacao_whats = ctk.CTkFrame(conteudo_whatsapp, fg_color="transparent")
        operacao_whats.pack(fill="both", expand=True)
        operacao_whats.grid_columnconfigure(0, weight=1)
        operacao_whats.grid_columnconfigure(1, weight=2)

        frame_exec_whats = self.criar_secao_card(operacao_whats, "Disparo WhatsApp")
        frame_exec_whats.grid(row=0, column=0, sticky="nsew", padx=(0, 4))
        exec_whats_box = ctk.CTkFrame(frame_exec_whats, fg_color="transparent")
        exec_whats_box.pack(fill="both", expand=True, padx=16, pady=(0, 14))

        self.label_progresso_whatsapp = ctk.CTkLabel(
            exec_whats_box,
            text="0/0  •  Aguardando",
            text_color=self.PRIMARY_TEXT,
            font=("Segoe UI", 11, "bold"),
            anchor="w",
        )
        self.label_progresso_whatsapp.pack(fill="x", pady=(0, 6))

        self.progress_whatsapp = BarraProgressoAdapter(
            ctk.CTkProgressBar(
                exec_whats_box,
                height=8,
                corner_radius=999,
                progress_color="#25D366",
                fg_color="#ededed",
            )
        )
        self.progress_whatsapp.pack(fill="x", pady=(0, 12))
        self.progress_whatsapp.widget.set(0)

        self.btn_iniciar_whatsapp = ctk.CTkButton(
            exec_whats_box,
            text="Iniciar WhatsApp",
            command=self.iniciar_robo_whatsapp,
            height=40,
            corner_radius=8,
            fg_color="#25D366",
            hover_color="#1ea952",
            font=("Segoe UI", 12, "bold"),
        )
        self.btn_iniciar_whatsapp.pack(fill="x", pady=(0, 6))

        controles_whats = ctk.CTkFrame(exec_whats_box, fg_color="transparent")
        controles_whats.pack(fill="x")
        controles_whats.grid_columnconfigure((0, 1), weight=1, uniform="controle_whats")

        self.btn_pausar_whatsapp = ctk.CTkButton(
            controles_whats,
            text="Pausar",
            command=self.alternar_pausa_whatsapp,
            state="disabled",
            height=34,
            corner_radius=7,
            fg_color="#ffffff",
            text_color=self.PRIMARY_TEXT,
            hover_color="#f1f1f1",
            border_width=1,
            border_color=self.CARD_BORDER,
            font=("Segoe UI", 10, "bold"),
        )
        self.btn_pausar_whatsapp.grid(row=0, column=0, sticky="ew", padx=(0, 3))

        self.btn_parar_whatsapp = ctk.CTkButton(
            controles_whats,
            text="Parar",
            command=self.solicitar_parada_whatsapp,
            state="disabled",
            height=34,
            corner_radius=7,
            fg_color="#ffffff",
            text_color=self.BUTTON_BG,
            hover_color=self.SOFT_RED,
            border_width=1,
            border_color="#efc8cb",
            font=("Segoe UI", 10, "bold"),
        )
        self.btn_parar_whatsapp.grid(row=0, column=1, sticky="ew", padx=(3, 0))

        frame_logs_whats = self.criar_secao_card(operacao_whats, "Logs WhatsApp")
        frame_logs_whats.grid(row=0, column=1, sticky="nsew", padx=(4, 0))
        logs_whats_box = ctk.CTkFrame(frame_logs_whats, fg_color="transparent")
        logs_whats_box.pack(fill="both", expand=True, padx=16, pady=(0, 14))

        self.txt_logs_whatsapp = ctk.CTkTextbox(
            logs_whats_box,
            height=140,
            corner_radius=8,
            fg_color="#fafafa",
            border_width=1,
            border_color=self.CARD_BORDER,
            text_color="#353535",
            font=("Consolas", 10),
            scrollbar_button_color="#d8d8d8",
            scrollbar_button_hover_color="#bdbdbd",
        )
        self.txt_logs_whatsapp.pack(fill="both", expand=True)
        self.txt_logs_whatsapp.configure(state="disabled")

    # =========================
    # LOGS / PROGRESSO
    # =========================
    def adicionar_log(self, mensagem):
        timestamp = time.strftime("%H:%M:%S")
        self.log_queue.put(f"[{timestamp}] {mensagem}")

    def adicionar_log_whatsapp(self, mensagem):
        timestamp = time.strftime("%H:%M:%S")
        fila = getattr(self, "whatsapp_log_queue", None)
        if fila is not None:
            fila.put(f"[{timestamp}] {mensagem}")

    def processar_fila_logs(self, fila, widget):
        try:
            while True:
                mensagem = fila.get_nowait()
                widget.configure(state="normal")
                widget.insert("end", mensagem + "\n")
                widget.see("end")
                widget.configure(state="disabled")
        except queue.Empty:
            pass

    def atualizar_logs_periodicamente(self):
        self.processar_fila_logs(self.log_queue, self.txt_logs)
        if hasattr(self, "txt_logs_whatsapp"):
            self.processar_fila_logs(self.whatsapp_log_queue, self.txt_logs_whatsapp)
        self.root.after(200, self.atualizar_logs_periodicamente)

    def atualizar_resumo_execucao(self):
        if hasattr(self, "label_total_cartao"):
            self.label_total_cartao.configure(text=f"{self.total_cartao_sucesso} aprovadas")
        if hasattr(self, "label_total_email"):
            self.label_total_email.configure(
                text=(
                    f"E-mail {self.total_email_sucesso}\n"
                    f"WhatsApp {self.total_whatsapp_sucesso}"
                )
            )
        if hasattr(self, "label_total_erros"):
            self.label_total_erros.configure(text=f"{self.total_erros_execucao} com erro")
        self.root.update_idletasks()

    def atualizar_progresso(self, atual, total, texto_extra=""):
        percentual = (atual / total) * 100 if total > 0 else 0
        self.progress["value"] = percentual
        texto = f"{atual}/{total}"
        if texto_extra:
            texto += f"  •  {texto_extra}"
        self.label_progresso.configure(text=texto)
        self.root.update_idletasks()

    def atualizar_progresso_whatsapp(self, atual, total, texto_extra=""):
        percentual = (atual / total) * 100 if total > 0 else 0
        self.progress_whatsapp["value"] = percentual
        texto = f"{atual}/{total}"
        if texto_extra:
            texto += f" - {texto_extra}"
        self.label_progresso_whatsapp.configure(text=texto)
        self.root.update_idletasks()

    # =========================
    # CONTROLES DE EXECUÇÃO
    # =========================
    def alternar_pausa(self):
        self.pausado = not self.pausado
        if self.pausado:
            self.btn_pausar.configure(text="Retomar")
            self.adicionar_log("Pausa solicitada. O robô vai pausar no próximo ponto seguro.")
        else:
            self.btn_pausar.configure(text="Pausar")
            self.adicionar_log("Execução retomada.")

    def solicitar_parada(self):
        self.parar_solicitado = True
        self.pausado = False
        self.btn_pausar.configure(text="Pausar")
        self.adicionar_log("Parada solicitada. O robô vai encerrar no próximo ponto seguro.")

    def verificar_controle_execucao(self):
        if self.parar_solicitado:
            raise ExecucaoInterrompida("Execução interrompida pelo usuário.")
        while self.pausado:
            self.atualizar_progresso(
                self.progress["value"],
                100,
                f"Pausado no contrato {self.contrato_em_andamento}".strip()
            )
            time.sleep(0.5)
            if self.parar_solicitado:
                raise ExecucaoInterrompida("Execução interrompida pelo usuário durante pausa.")

    def alternar_pausa_whatsapp(self):
        self.whatsapp_pausado = not self.whatsapp_pausado
        if self.whatsapp_pausado:
            self.btn_pausar_whatsapp.configure(text="Retomar")
            self.adicionar_log_whatsapp("Pausa solicitada. O envio vai pausar no próximo ponto seguro.")
        else:
            self.btn_pausar_whatsapp.configure(text="Pausar")
            self.adicionar_log_whatsapp("Envio retomado.")

    def solicitar_parada_whatsapp(self):
        self.whatsapp_parar_solicitado = True
        self.whatsapp_pausado = False
        self.btn_pausar_whatsapp.configure(text="Pausar")
        self.adicionar_log_whatsapp("Parada solicitada. O envio vai encerrar no próximo ponto seguro.")

    def verificar_controle_execucao_whatsapp(self):
        if self.whatsapp_parar_solicitado:
            raise ExecucaoInterrompida("Execução do WhatsApp interrompida pelo usuário.")
        while self.whatsapp_pausado:
            self.atualizar_progresso_whatsapp(
                self.progress_whatsapp["value"],
                100,
                f"Pausado no contrato {self.whatsapp_item_em_andamento}".strip()
            )
            time.sleep(0.5)
            if self.whatsapp_parar_solicitado:
                raise ExecucaoInterrompida("Execução do WhatsApp interrompida pelo usuário durante pausa.")

    # =========================
    # PLANILHA
    # =========================
    def valor_vazio(self, valor):
        if valor is None:
            return True
        if isinstance(valor, str):
            texto = valor.strip()
            return texto == "" or texto.lower() in ("nan", "none", "nat")
        return False

    def normalizar_contrato(self, valor):
        if self.valor_vazio(valor):
            return ""
        if isinstance(valor, float) and valor.is_integer():
            return str(int(valor))
        texto = str(valor).strip()
        if texto.endswith(".0"):
            texto = texto[:-2]
        return texto

    def normalizar_texto(self, valor):
        if self.valor_vazio(valor):
            return ""
        texto = str(valor).strip().lower()
        texto = unicodedata.normalize("NFKD", texto).encode("ascii", "ignore").decode("ascii")
        return " ".join(texto.split())

    def identificar_modalidade_periodo(self, periodo):
        texto = self.normalizar_texto(periodo)
        if not texto:
            return "nao_informado"
        if "quinzen" in texto or "15 em 15" in texto or "15 dias" in texto:
            return "quinzenal"
        if "mens" in texto or "30 dias" in texto:
            return "mensal"
        return "outro"

    def obter_modalidades_selecionadas(self):
        modalidade = self.var_modalidade.get()
        if modalidade == self.MODALIDADE_QUINZENAL:
            return {"quinzenal"}
        return {"mensal"}

    def obter_valor_coluna(self, registro, *nomes):
        for nome in nomes:
            if nome in registro:
                return registro.get(nome)
        return None

    def converter_valor_monetario(self, valor):
        if self.valor_vazio(valor):
            return None
        if isinstance(valor, (int, float)):
            return round(float(valor), 2)
        texto = str(valor).strip()
        if not texto:
            return None
        texto = texto.replace("R$", "").replace(" ", "")
        if "," in texto and "." in texto:
            texto = texto.replace(".", "").replace(",", ".")
        elif "," in texto:
            texto = texto.replace(",", ".")
        try:
            return round(float(texto), 2)
        except Exception:
            return None

    def formatar_valor_pagamento(self, valor):
        valor_float = self.converter_valor_monetario(valor)
        if valor_float is None:
            raise Exception(f"Valor inválido para pagamento: {valor}")
        valor_float = round(valor_float, 2)
        return f"{valor_float:.2f}".replace(".", ",")

    def valores_iguais(self, a, b, tolerancia=None):
        if tolerancia is None:
            tolerancia = self.TOLERANCIA_VALOR
        if a is None or b is None:
            return False
        return abs(a - b) <= tolerancia

    def calcular_metade_valor(self, valor):
        valor_convertido = self.converter_valor_monetario(valor)
        if valor_convertido is None:
            return None
        return round(valor_convertido / 2, 2)

    def obter_descricao_modalidade_cobranca(self):
        if self.var_modalidade.get() == self.MODALIDADE_QUINZENAL:
            return "QUINZENA"
        return "MENSALIDADE"

    def validar_colunas_planilha(self, colunas):
        colunas_obrigatorias = [
            "Contratos", "Total", "Pago", "Período", "Meses Utilizados",
            "Mês", "Mensalidade", "R$ Devido de Pagamento", "R$ a Cobrar",
            "Vencimento", "Nome", "Telefone"
        ]
        faltantes = [col for col in colunas_obrigatorias if col not in colunas]
        if faltantes:
            raise Exception("Colunas obrigatórias ausentes:\n- " + "\n- ".join(faltantes))

    def validar_dados_planilha(self, linhas):
        contratos_vazios = [linha for linha in linhas if not linha.get("Contratos")]
        if contratos_vazios:
            raise Exception(f"Existem {len(contratos_vazios)} linhas com contrato vazio.")

        valores_invalidos = [
            linha for linha in linhas
            if linha.get("R$ a Cobrar_num") is None or linha.get("R$ a Cobrar_num") <= 0
        ]
        if valores_invalidos:
            exemplos = ", ".join(str(linha.get("Contratos", "")) for linha in valores_invalidos[:5])
            raise Exception(f"Existem valores inválidos ou zerados em 'R$ a Cobrar'. Exemplos: {exemplos}")

        vistos = set()
        duplicados = []
        for linha in linhas:
            contrato = linha.get("Contratos", "")
            if contrato in vistos and contrato not in duplicados:
                duplicados.append(contrato)
            vistos.add(contrato)
        if duplicados:
            exemplos = ", ".join(map(str, duplicados[:10]))
            raise Exception(f"Existem contratos duplicados na planilha. Exemplos: {exemplos}")

    def ler_planilha_excel(self, caminho):
        if not caminho.lower().endswith(".xlsx"):
            raise Exception("Use uma planilha .xlsx. O formato .xls depende de bibliotecas antigas e foi desativado para evitar o erro do NumPy.")

        wb = load_workbook(caminho, data_only=True)
        ws = wb.active
        linhas = list(ws.iter_rows(values_only=True))
        if not linhas:
            raise Exception("A planilha está vazia.")

        colunas = [str(col).strip() if col is not None else "" for col in linhas[0]]
        self.validar_colunas_planilha(colunas)

        registros = []
        for valores in linhas[1:]:
            registro = {colunas[i]: valores[i] if i < len(valores) else None for i in range(len(colunas))}
            if self.valor_vazio(registro.get("Contratos")):
                continue
            registros.append(registro)
        return registros

    def preparar_dataframe(self, linhas):
        registros = []
        for linha in linhas:
            registro = dict(linha)
            registro["Contratos"] = self.normalizar_contrato(registro.get("Contratos"))
            registro["Nome"] = "" if self.valor_vazio(registro.get("Nome")) else str(registro.get("Nome")).strip()
            registro["Vencimento"] = "" if self.valor_vazio(registro.get("Vencimento")) else str(registro.get("Vencimento")).strip().lower()
            periodo_original = self.obter_valor_coluna(registro, "Período", "Período", "Período", "Periodo")
            registro["Periodo_norm"] = self.normalizar_texto(periodo_original)
            registro["Modalidade"] = self.identificar_modalidade_periodo(periodo_original)
            registro["Mensalidade_num"] = self.converter_valor_monetario(registro.get("Mensalidade"))
            registro["R$ a Cobrar_num"] = self.converter_valor_monetario(registro.get("R$ a Cobrar"))
            registro["Quinzenalidade_num"] = self.calcular_metade_valor(registro.get("Mensalidade"))
            registro["mensalidade_igual_cobrar"] = self.valores_iguais(
                registro["Mensalidade_num"],
                registro["R$ a Cobrar_num"]
            )
            registro["quinzenalidade_igual_cobrar"] = self.valores_iguais(
                registro["Quinzenalidade_num"],
                registro["R$ a Cobrar_num"]
            )
            registros.append(registro)
        self.validar_dados_planilha(registros)
        return registros

    def contrato_esta_apto(self, linha):
        if linha.get("Vencimento") != self.STATUS_VENCIDO:
            return False
        modalidade = self.var_modalidade.get()
        if modalidade == self.MODALIDADE_MENSAL:
            return linha.get("mensalidade_igual_cobrar") is True
        return linha.get("quinzenalidade_igual_cobrar") is True

    def filtrar_contratos_aptos(self, linhas):
        return [linha for linha in linhas if self.contrato_esta_apto(linha)]

    def carregar_e_validar_planilha(self, caminho):
        self.adicionar_log("Lendo planilha Excel...")
        linhas = self.ler_planilha_excel(caminho)
        registros = self.preparar_dataframe(linhas)
        registros_aptos = self.filtrar_contratos_aptos(registros)
        return registros, registros_aptos

    def atualizar_interface_planilha(self):
        self.label_planilha.configure(text=self.planilha_path or "Nenhuma planilha selecionada")
        self.label_aptos.configure(
            text=(
                f"{self.total_aptos} contratos aptos  •  "
                f"{self.var_modalidade.get()}"
            )
        )
        self.atualizar_progresso(0, self.total_aptos, "Planilha carregada" if self.total_aptos > 0 else "Sem contratos aptos")

    def registrar_resumo_planilha(self):
        qtd_vencidos = len([linha for linha in self.df_base if linha.get("Vencimento") == self.STATUS_VENCIDO])
        qtd_mes_igual = len([linha for linha in self.df_base if linha.get("mensalidade_igual_cobrar") is True])
        qtd_quinzenal = len([linha for linha in self.df_base if linha.get("quinzenalidade_igual_cobrar") is True])
        self.adicionar_log(f"Planilha selecionada: {self.planilha_path}")
        self.adicionar_log(f"Total de registros na base: {len(self.df_base)}")
        self.adicionar_log(f"Contratos com vencimento '{self.STATUS_VENCIDO}': {qtd_vencidos}")
        self.adicionar_log(f"Contratos aptos pela regra mensal: {qtd_mes_igual}")
        self.adicionar_log(f"Contratos aptos pela regra quinzenal: {qtd_quinzenal}")
        self.adicionar_log(f"Filtro selecionado antes da execução: {self.var_modalidade.get()}")
        self.adicionar_log(f"Contratos aptos para cobrança ({self.var_modalidade.get()}): {self.total_aptos}")

    def recalcular_contratos_aptos(self):
        if not self.df_base:
            self.df_aptos = []
            self.total_aptos = 0
        else:
            self.df_aptos = self.filtrar_contratos_aptos(self.df_base)
            self.total_aptos = len(self.df_aptos)
        self.atualizar_interface_planilha()

    def ao_alterar_modalidade(self, event=None):
        self.adicionar_log(f"Modalidade selecionada para validação: {self.var_modalidade.get()}")
        self.recalcular_contratos_aptos()

    def limpar_estado_planilha(self):
        self.planilha_path = ""
        self.df_base = []
        self.df_aptos = []
        self.total_aptos = 0
        self.label_planilha.configure(text="Nenhuma planilha selecionada")
        self.label_aptos.configure(
            text=f"0 contratos aptos  •  {self.var_modalidade.get()}"
        )
        self.atualizar_progresso(0, 0, "Erro na leitura da planilha")

    def selecionar_planilha(self):
        caminho = filedialog.askopenfilename(
            title="Selecionar planilha",
            filetypes=[("Arquivos Excel", "*.xlsx")]
        )
        if not caminho:
            return
        try:
            self.planilha_path = caminho
            self.df_base, self.df_aptos = self.carregar_e_validar_planilha(caminho)
            self.total_aptos = len(self.df_aptos)
            self.atualizar_interface_planilha()
            self.registrar_resumo_planilha()
        except Exception as e:
            self.limpar_estado_planilha()
            messagebox.showerror("Erro", f"Falha ao carregar planilha:\n\n{str(e)}")

    def limpar_estado_whatsapp(self):
        self.whatsapp_report_input_path = ""
        self.whatsapp_df_base = []
        self.whatsapp_df_aptos = []
        self.whatsapp_total_aptos = 0
        self.label_relatorio_whatsapp.configure(text="Nenhum relatório selecionado")
        self.label_whatsapp_aptos.configure(text="Contratos aptos para envio no WhatsApp: 0")
        self.atualizar_progresso_whatsapp(0, 0, "Erro na leitura do relatório")

    def normalizar_telefone_whatsapp(self, valor):
        if self.valor_vazio(valor):
            return ""
        telefone = re.sub(r"\D", "", str(valor))
        if not telefone:
            return ""
        telefone = telefone.lstrip("0")
        if not telefone:
            return ""
        if len(telefone) > 11 and telefone.startswith("55"):
            telefone = telefone[2:].lstrip("0")
        if len(telefone) == 10:
            telefone = telefone[:2] + "9" + telefone[2:]
        if len(telefone) != 11:
            return ""
        return f"55{telefone}"

    def ler_relatorio_whatsapp(self, caminho):
        wb = load_workbook(caminho, data_only=True)
        ws = wb.active
        linhas = list(ws.iter_rows(values_only=True))
        if not linhas:
            raise Exception("O relatório selecionado está vazio.")

        colunas = [str(col).strip() if col is not None else "" for col in linhas[0]]
        registros = []
        for valores in linhas[1:]:
            if not valores or all(self.valor_vazio(valor) for valor in valores):
                continue
            registro = {colunas[i]: valores[i] if i < len(valores) else None for i in range(len(colunas))}
            registro["Contrato"] = self.normalizar_contrato(registro.get("Contrato"))
            registro["Nome"] = "" if self.valor_vazio(registro.get("Nome")) else str(registro.get("Nome")).strip()
            registro["Telefone"] = "" if self.valor_vazio(registro.get("Telefone")) else str(registro.get("Telefone")).strip()
            registro["Telefone_whatsapp"] = self.normalizar_telefone_whatsapp(registro.get("Telefone"))
            registro["Link"] = "" if self.valor_vazio(registro.get("Link")) else str(registro.get("Link")).strip()
            registro["Descricao Cobranca"] = (
                "" if self.valor_vazio(registro.get("Descricao Cobranca"))
                else str(registro.get("Descricao Cobranca")).strip().upper()
            )
            registros.append(registro)
        return registros

    def contrato_apto_whatsapp(self, linha):
        return bool(linha.get("Contrato")) and bool(linha.get("Link")) and bool(linha.get("Telefone_whatsapp"))

    def carregar_relatorio_whatsapp(self, caminho):
        self.adicionar_log_whatsapp("Lendo relatório da cobrança para envio no WhatsApp...")
        linhas = self.ler_relatorio_whatsapp(caminho)
        aptos = [linha for linha in linhas if self.contrato_apto_whatsapp(linha)]
        return linhas, aptos

    def atualizar_interface_whatsapp(self):
        self.label_relatorio_whatsapp.configure(text=self.whatsapp_report_input_path or "Nenhum relatório selecionado")
        self.label_whatsapp_aptos.configure(text=f"Contratos aptos para envio no WhatsApp: {self.whatsapp_total_aptos}")
        self.atualizar_progresso_whatsapp(
            0,
            self.whatsapp_total_aptos,
            "Relatório carregado" if self.whatsapp_total_aptos > 0 else "Sem contratos aptos"
        )

    def selecionar_relatorio_whatsapp(self):
        caminho = filedialog.askopenfilename(
            title="Selecionar relatório da cobrança",
            filetypes=[("Arquivos Excel", "*.xlsx")]
        )
        if not caminho:
            return
        try:
            self.whatsapp_report_input_path = caminho
            self.whatsapp_df_base, self.whatsapp_df_aptos = self.carregar_relatorio_whatsapp(caminho)
            self.whatsapp_total_aptos = len(self.whatsapp_df_aptos)
            self.atualizar_interface_whatsapp()
            self.adicionar_log_whatsapp(f"Relatório selecionado: {self.whatsapp_report_input_path}")
            self.adicionar_log_whatsapp(f"Total de registros na base: {len(self.whatsapp_df_base)}")
            self.adicionar_log_whatsapp(f"Contratos aptos para envio no WhatsApp: {self.whatsapp_total_aptos}")
        except Exception as e:
            self.limpar_estado_whatsapp()
            messagebox.showerror("Erro", f"Falha ao carregar relatório:\n\n{str(e)}")

    # =========================
    # VALIDAÇÕES
    # =========================
    def validar_campos(self):
        usuario = self.entry_usuario.get().strip()
        senha = self.entry_senha.get().strip()
        if not usuario:
            messagebox.showwarning("Atenção", "Preencha o usuário.")
            return False
        if not senha:
            messagebox.showwarning("Atenção", "Preencha a senha.")
            return False
        if not self.planilha_path:
            messagebox.showwarning("Atenção", "Selecione a planilha base.")
            return False
        if self.total_aptos <= 0:
            messagebox.showwarning("Atenção", "Não há contratos aptos para cobrança.")
            return False
        email_copia = self.entry_email_copia.get().strip()
        if email_copia and not re.match(r"^[^@\s]+@[^@\s]+\.[^@\s]+$", email_copia):
            messagebox.showwarning("Atenção", "E-mail em cópia inválido.")
            return False
        return True

    # =========================
    # DRIVER / SESSÃO
    # =========================
    def configurar_driver(self):
        raise RuntimeError(
            "A automacao por navegador foi desativada. O fluxo de cobranca opera somente por API."
        )

    def criar_driver_se_necessario(self):
        if self.driver is None:
            self.adicionar_log("Criando nova sessão do navegador...")
            self.driver = self.configurar_driver()

    def fechar_driver(self):
        try:
            if self.driver:
                self.driver.quit()
        except Exception:
            pass
        finally:
            self.driver = None

    def reset_completo_navegador(self, motivo=""):
        self.adicionar_log(f"Reset completo do navegador. Motivo: {motivo}")
        self.fechar_driver()
        self.criar_driver_se_necessario()

    def configurar_driver_whatsapp(self):
        profile_root = Path(
            os.environ.get("FOCO_WHATSAPP_PROFILE_DIR")
            or (
                Path(os.environ.get("LOCALAPPDATA") or Path.home())
                / "SistemaFOCO"
                / "whatsapp_pessoal"
            )
        )
        profile_root.mkdir(parents=True, exist_ok=True)
        options = webdriver.ChromeOptions()
        options.add_argument(f"--user-data-dir={profile_root}")
        options.add_argument("--profile-directory=Default")
        options.add_argument("--start-maximized")
        options.add_argument("--disable-notifications")
        options.add_argument("--disable-popup-blocking")
        options.add_experimental_option("excludeSwitches", ["enable-automation", "enable-logging"])
        self.adicionar_log_whatsapp(
            "Abrindo WhatsApp Web pessoal. Na primeira execução, leia o QR Code com o celular do cobrador."
        )
        return webdriver.Chrome(options=options)

    def criar_driver_whatsapp_se_necessario(self):
        if self.whatsapp_driver is None:
            self.adicionar_log_whatsapp("Criando nova sessão do navegador para o WhatsApp...")
            self.whatsapp_driver = self.configurar_driver_whatsapp()

    def fechar_driver_whatsapp(self):
        try:
            if self.whatsapp_driver:
                self.whatsapp_driver.quit()
        except Exception:
            pass
        finally:
            self.whatsapp_driver = None

    # =========================
    # HELPERS SELENIUM
    # =========================
    def esperar_elemento(self, by, locator, timeout=None):
        if timeout is None:
            timeout = self.TIMEOUT_PADRAO
        return WebDriverWait(self.driver, timeout).until(
            EC.presence_of_element_located((by, locator))
        )

    def esperar_visivel(self, by, locator, timeout=None):
        if timeout is None:
            timeout = self.TIMEOUT_PADRAO
        return WebDriverWait(self.driver, timeout).until(
            EC.visibility_of_element_located((by, locator))
        )

    def esperar_clicavel(self, by, locator, timeout=None):
        if timeout is None:
            timeout = self.TIMEOUT_PADRAO
        return WebDriverWait(self.driver, timeout).until(
            EC.element_to_be_clickable((by, locator))
        )

    def elemento_existe(self, by, locator, timeout=None):
        if timeout is None:
            timeout = self.TIMEOUT_CURTO
        try:
            self.esperar_elemento(by, locator, timeout=timeout)
            return True
        except Exception:
            return False

    def obter_texto(self, by, locator, descricao="", timeout=None):
        el = self.esperar_visivel(by, locator, timeout=timeout)
        texto = el.text.strip()
        if descricao:
            self.adicionar_log(f"{descricao}: {texto}")
        return texto

    def obter_valor_input(self, by, locator, descricao="", timeout=None):
        el = self.esperar_visivel(by, locator, timeout=timeout)
        valor = el.get_attribute("value") or ""
        valor = valor.strip()
        if descricao:
            self.adicionar_log(f"{descricao}: {valor}")
        return valor

    def clicar_seguro(self, by, locator, descricao="", timeout=None):
        if timeout is None:
            timeout = self.TIMEOUT_PADRAO
        try:
            el = self.esperar_clicavel(by, locator, timeout=timeout)
            self.driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", el)
            time.sleep(0.3)
            el.click()
            self.adicionar_log(f"Clique OK em {descricao}.")
            return True
        except Exception as erro_click:
            self.adicionar_log(f"Clique normal falhou em {descricao}: {erro_click}")
            el = self.esperar_elemento(by, locator, timeout=timeout)
            self.driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", el)
            time.sleep(0.3)
            self.driver.execute_script("arguments[0].click();", el)
            self.adicionar_log(f"Clique via JavaScript OK em {descricao}.")
            return True

    def digitar_seguro(self, by, locator, texto, descricao="", timeout=None, limpar=True, enter=False):
        if timeout is None:
            timeout = self.TIMEOUT_PADRAO
        el = self.esperar_visivel(by, locator, timeout=timeout)
        self.driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", el)
        if limpar:
            try:
                el.click()
                el.send_keys(Keys.CONTROL, "a")
                el.send_keys(Keys.DELETE)
            except Exception:
                pass
        el.send_keys(str(texto))
        texto_log = texto
        descricao_normalizada = self.normalizar_texto(descricao)
        if any(chave in descricao_normalizada for chave in ["senha", "password"]):
            texto_log = "*" * max(len(str(texto)), 8)
        self.adicionar_log(f"Texto digitado em {descricao}: {texto_log}")
        if enter:
            el.send_keys(Keys.ENTER)
            self.adicionar_log(f"ENTER enviado em {descricao}.")
        return el

    def preencher_input_valor(self, xpath_input, valor_formatado, descricao):
        campo = self.esperar_visivel(By.XPATH, xpath_input, timeout=self.TIMEOUT_PADRAO)
        self.driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", campo)
        time.sleep(0.3)
        try:
            campo.click()
            time.sleep(0.2)
            campo.send_keys(Keys.CONTROL, "a")
            campo.send_keys(Keys.DELETE)
            time.sleep(0.2)
            campo.send_keys(valor_formatado)
            time.sleep(0.5)
            valor_lido = (campo.get_attribute("value") or "").strip()
            if valor_lido:
                self.adicionar_log(f"{descricao} preenchido com sucesso: {valor_lido}")
                return True
        except Exception as e:
            self.adicionar_log(f"Falha na digitação normal em {descricao}: {e}")

        self.driver.execute_script("arguments[0].value = '';", campo)
        self.driver.execute_script("arguments[0].dispatchEvent(new Event('input', {bubbles:true}));", campo)
        self.driver.execute_script("arguments[0].value = arguments[1];", campo, valor_formatado)
        self.driver.execute_script("arguments[0].dispatchEvent(new Event('input', {bubbles:true}));", campo)
        self.driver.execute_script("arguments[0].dispatchEvent(new Event('change', {bubbles:true}));", campo)
        time.sleep(0.5)
        valor_lido = (campo.get_attribute("value") or "").strip()
        if valor_lido:
            self.adicionar_log(f"{descricao} preenchido via JavaScript: {valor_lido}")
            return True
        raise Exception(f"Não foi possível preencher {descricao}")

    def tentar_ler_clipboard(self):
        try:
            self.root.update()
            texto = self.root.clipboard_get()
            return texto.strip()
        except Exception:
            return ""

    # =========================
    # LOGIN / SESSÃO
    # =========================
    def esta_logado(self):
        return self.elemento_existe(By.XPATH, self.XPATH_MENU_CONTRATOS, timeout=self.TIMEOUT_CURTO)

    def fazer_login(self, usuario, senha):
        self.adicionar_log("Executando login...")
        self.digitar_seguro(By.XPATH, self.XPATH_USUARIO, usuario, "campo usuário", timeout=self.TIMEOUT_PADRAO)
        self.digitar_seguro(By.XPATH, self.XPATH_SENHA, senha, "campo senha", timeout=self.TIMEOUT_PADRAO)
        self.clicar_seguro(By.XPATH, self.XPATH_BOTAO_ENTRAR, "botão Entrar", timeout=self.TIMEOUT_PADRAO)
        WebDriverWait(self.driver, self.TIMEOUT_LONGO).until(lambda d: self.esta_logado())
        self.adicionar_log("Login concluído com sucesso.")

    def abrir_sistema(self, relogin=False):
        self.criar_driver_se_necessario()
        self.adicionar_log("Acessando sistema...")
        self.driver.get(self.URL_BASE)
        if self.esta_logado():
            self.adicionar_log("Sessão já autenticada reaproveitada.")
            return True
        self.adicionar_log("Sessão não autenticada. Login necessário.")
        usuario = self.entry_usuario.get().strip()
        senha = self.entry_senha.get().strip()
        self.esperar_visivel(By.XPATH, self.XPATH_USUARIO, timeout=self.TIMEOUT_LONGO)
        self.fazer_login(usuario, senha)
        return True

    def recuperar_sessao(self):
        self.adicionar_log("Tentando recuperar sessão...")
        try:
            if self.esta_logado():
                self.adicionar_log("Sessão já está válida.")
                return True
            self.abrir_sistema(relogin=False)
            return True
        except Exception as e:
            self.adicionar_log(f"Recuperação simples falhou: {e}")
        self.reset_completo_navegador("Falha ao recuperar sessão")
        self.abrir_sistema(relogin=True)
        return True

    # =========================
    # TELA BASE / CONTRATOS
    # =========================
    def validar_tela_contratos(self):
        self.esperar_visivel(By.XPATH, self.XPATH_CAMPO_BUSCA, timeout=self.TIMEOUT_PADRAO)
        self.adicionar_log("Validação da tela de contratos OK.")
        return True

    def ir_para_contratos(self):
        self.adicionar_log("Indo para a tela base de contratos...")
        if not self.esta_logado():
            self.recuperar_sessao()
        self.driver.get(self.URL_CONTRATOS)
        self.esperar_visivel(By.XPATH, self.XPATH_ABA_CONTRATOS, timeout=self.TIMEOUT_PADRAO)
        self.clicar_seguro(By.XPATH, self.XPATH_ABA_CONTRATOS, "aba Contratos", timeout=self.TIMEOUT_PADRAO)
        self.validar_tela_contratos()
        return True

    def esperar_resultado_busca(self, texto, timeout=None):
        if timeout is None:
            timeout = self.TIMEOUT_PADRAO
        xpath = f'//td[contains(normalize-space(), "{texto}")]'
        self.esperar_elemento(By.XPATH, xpath, timeout=timeout)
        self.adicionar_log(f"Resultado da busca encontrado para contrato {texto}.")
        return True

    def buscar_contrato_seguro(self, numero_contrato, tentativas=None):
        if tentativas is None:
            tentativas = self.MAX_TENTATIVAS_BUSCA
        for tentativa in range(1, tentativas + 1):
            try:
                self.adicionar_log(f"Busca do contrato {numero_contrato} - tentativa {tentativa}/{tentativas}")
                self.digitar_seguro(
                    By.XPATH,
                    self.XPATH_CAMPO_BUSCA,
                    numero_contrato,
                    descricao="campo de busca de contratos",
                    timeout=self.TIMEOUT_PADRAO,
                    limpar=True,
                    enter=True
                )
                self.esperar_resultado_busca(str(numero_contrato), timeout=self.TIMEOUT_PADRAO)
                texto_contrato = self.obter_texto(
                    By.XPATH,
                    self.XPATH_TD_CONTRATO_RESULTADO,
                    "Contrato retornado na pesquisa",
                    timeout=self.TIMEOUT_PADRAO
                )
                if str(texto_contrato).strip() != str(numero_contrato).strip():
                    raise Exception(
                        f"Contrato pesquisado não confere. Planilha: {numero_contrato} | Tela: {texto_contrato}"
                    )
                self.adicionar_log(f"Busca validada com sucesso para o contrato {numero_contrato}.")
                return True
            except Exception as e:
                self.adicionar_log(f"Falha na busca do contrato {numero_contrato}: {e}")
                if tentativa < tentativas:
                    self.ir_para_contratos()
                else:
                    raise

    # =========================
    # CONTRATO / EDIÇÃO
    # =========================
    def validar_status_aguardando_devolucao(self):
        status = self.obter_texto(
            By.XPATH,
            self.XPATH_TD_STATUS_RESULTADO,
            "Status do contrato",
            timeout=self.TIMEOUT_PADRAO
        ).strip().lower()
        if self.normalizar_texto(status) != self.normalizar_texto(self.STATUS_AGUARDANDO_DEVOLUCAO):
            raise Exception(f"Status do contrato diferente de '{self.STATUS_AGUARDANDO_DEVOLUCAO}': {status}")
        self.adicionar_log("Status validado: Aguardando devolução.")
        return True

    def validar_status_aguardando_devolucao_contrato(self, numero_contrato):
        self.adicionar_log("Validando status do contrato pela tela Contratos antes da cobranca.")
        self.ir_para_contratos()
        self.buscar_contrato_seguro(numero_contrato, tentativas=self.MAX_TENTATIVAS_BUSCA)
        self.validar_status_aguardando_devolucao()
        return True

    def validar_tela_edicao(self, timeout=None):
        if timeout is None:
            timeout = self.TIMEOUT_PADRAO
        self.esperar_elemento(By.XPATH, self.XPATH_ABA_PAGAMENTOS_RAPIDA_ICONE, timeout=timeout)
        self.adicionar_log("Tela de edição validada com sucesso.")
        return True

    def montar_url_edicao_contrato(self, numero_contrato):
        numero_contrato = str(numero_contrato or "").strip()
        if not numero_contrato:
            raise Exception("Contrato vazio para abrir edicao direta.")
        return f"{self.URL_CONTRATOS}/editar/{numero_contrato}"

    def abrir_edicao_contrato_direta(self, numero_contrato):
        self.verificar_controle_execucao()
        if not self.esta_logado():
            self.recuperar_sessao()
        url = self.montar_url_edicao_contrato(numero_contrato)
        self.adicionar_log(f"Abrindo edicao direta do contrato {numero_contrato}: {url}")
        self.driver.get(url)
        if self.clicar_popup_sim_se_aparecer(timeout=self.TIMEOUT_POPUP):
            self.adicionar_log("Popup tratado apos abrir edicao direta.")
        self.validar_tela_edicao(timeout=self.TIMEOUT_PADRAO)
        return True

    def abrir_edicao_contrato(self):
        self.clicar_seguro(By.XPATH, self.XPATH_MAIS_OPCOES, "Mais op??es", timeout=self.TIMEOUT_PADRAO)
        self.esperar_visivel(By.XPATH, self.XPATH_EDITAR, timeout=self.TIMEOUT_PADRAO)
        self.clicar_seguro(By.XPATH, self.XPATH_EDITAR, "Editar", timeout=self.TIMEOUT_PADRAO)
        if self.clicar_popup_sim_se_aparecer(timeout=self.TIMEOUT_POPUP):
            self.adicionar_log("Popup tratado logo ap?s clicar em Editar.")
        self.validar_tela_edicao(timeout=self.TIMEOUT_PADRAO)
        return True

    # =========================
    # PAGAMENTOS
    # =========================
    def esta_na_aba_pagamentos(self, timeout=None):
        if timeout is None:
            timeout = self.TIMEOUT_CURTO
        try:
            texto = self.obter_texto(By.XPATH, self.XPATH_TEXTO_PAGAMENTO, timeout=timeout)
            return "pagamento" in texto.strip().lower()
        except Exception:
            return False

    def validar_aba_pagamentos(self, timeout=None):
        if timeout is None:
            timeout = self.TIMEOUT_PADRAO
        WebDriverWait(self.driver, timeout).until(
            lambda d: self.esta_na_aba_pagamentos(timeout=self.TIMEOUT_CURTO)
        )
        self.adicionar_log("Aba Pagamentos validada com sucesso.")
        return True

    def validar_aba_pagamentos_com_retry(self):
        for tentativa in range(1, self.MAX_TENTATIVAS_TELA_CRITICA + 1):
            try:
                self.validar_aba_pagamentos(timeout=self.TIMEOUT_PADRAO)
                return True
            except Exception as e:
                self.adicionar_log(f"Falha na validação da aba Pagamentos na tentativa {tentativa}: {e}")
                if tentativa < self.MAX_TENTATIVAS_TELA_CRITICA:
                    self.adicionar_log("Tentando refresh para validar aba Pagamentos novamente...")
                    self.driver.refresh()
                    time.sleep(2)
        raise Exception("Não foi possível validar a aba Pagamentos após as tentativas permitidas.")

    def popup_sim_apareceu(self, timeout=None):
        if timeout is None:
            timeout = self.TIMEOUT_POPUP
        try:
            self.esperar_visivel(By.XPATH, self.XPATH_POPUP_SIM, timeout=timeout)
            return True
        except Exception:
            return False

    def clicar_popup_sim_se_aparecer(self, timeout=None):
        if timeout is None:
            timeout = self.TIMEOUT_POPUP
        if not self.popup_sim_apareceu(timeout=timeout):
            return False
        self.adicionar_log("Popup SIM detectado. Clicando para liberar a edi??o...")
        self.clicar_seguro(By.XPATH, self.XPATH_POPUP_SIM, "bot?o Sim do popup", timeout=self.TIMEOUT_PADRAO)
        self.popup_edicao_tratado = True
        time.sleep(1)
        return True

    def esta_na_aba_dados_complementares(self, timeout=None):
        if timeout is None:
            timeout = self.TIMEOUT_CURTO
        try:
            texto = self.obter_texto(By.XPATH, self.XPATH_TEXTO_DADOS_COMPLEMENTARES, timeout=timeout)
            return "dados complementares" in texto.strip().lower()
        except Exception:
            return False

    def validar_aba_dados_complementares(self, timeout=None):
        if timeout is None:
            timeout = self.TIMEOUT_PADRAO
        WebDriverWait(self.driver, timeout).until(
            lambda d: self.esta_na_aba_dados_complementares(timeout=self.TIMEOUT_CURTO)
        )
        self.adicionar_log("Aba Dados complementares validada com sucesso.")
        return True

    def aguardar_aba_pagamentos_disponivel(self, timeout=None):
        if timeout is None:
            timeout = self.TIMEOUT_LONGO
        self.adicionar_log("Aguardando aba Pagamentos ficar realmente pronta para clique...")
        fim = time.time() + timeout
        ultima_falha = ""
        while time.time() < fim:
            try:
                botao = self.driver.find_element(By.XPATH, self.XPATH_ABA_PAGAMENTOS_RAPIDA)
                visivel = botao.is_displayed()
                habilitado = botao.is_enabled()
                if visivel and habilitado:
                    try:
                        WebDriverWait(self.driver, 2).until(
                            EC.element_to_be_clickable((By.XPATH, self.XPATH_ABA_PAGAMENTOS_RAPIDA))
                        )
                        self.driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", botao)
                        time.sleep(0.5)
                        self.adicionar_log("Aba Pagamentos liberada para clique.")
                        return True
                    except Exception as e:
                        ultima_falha = str(e)
                else:
                    ultima_falha = f"visível={visivel}, habilitado={habilitado}"
            except Exception as e:
                ultima_falha = str(e)
            time.sleep(1)
        raise Exception(f"A aba Pagamentos não ficou disponível dentro do tempo limite. Última falha: {ultima_falha}")

    def tentar_ir_pagamentos_via_rapida(self):
        self.adicionar_log(f"Tentando m?todo r?pido para ir ? aba Pagamentos por at? {self.TIMEOUT_PAGAMENTOS_RAPIDO}s...")
        self.aguardar_aba_pagamentos_disponivel(timeout=self.TIMEOUT_PAGAMENTOS_RAPIDO)
        self.clicar_seguro(
            By.XPATH,
            self.XPATH_ABA_PAGAMENTOS_RAPIDA,
            "aba Pagamentos (m?todo r?pido)",
            timeout=self.TIMEOUT_LONGO
        )
        self.validar_aba_pagamentos_com_retry()
        self.adicionar_log("M?todo r?pido funcionou. J? estamos em Pagamentos.")
        return True

    def tentar_ir_pagamentos_via_dados_complementares(self):
        self.adicionar_log("Tentando rota alternativa via Dados complementares...")
        self.clicar_seguro(
            By.XPATH,
            self.XPATH_ABA_DADOS_COMPLEMENTARES,
            "aba Dados complementares",
            timeout=self.TIMEOUT_PADRAO
        )
        self.validar_aba_dados_complementares(timeout=self.TIMEOUT_PADRAO)
        self.clicar_seguro(
            By.XPATH,
            self.XPATH_BOTAO_AVANCAR_DADOS_COMPLEMENTARES,
            "Avan?ar de Dados complementares",
            timeout=self.TIMEOUT_PADRAO
        )
        time.sleep(1)
        self.validar_aba_pagamentos_com_retry()
        self.adicionar_log("Rota via Dados complementares funcionou. J? estamos em Pagamentos.")
        return True

    def tentar_fluxo_popup_para_pagamentos(self):
        self.adicionar_log("Popup detectado. Iniciando fluxo alternativo at? Pagamentos...")
        self.clicar_popup_sim_se_aparecer(timeout=self.TIMEOUT_PADRAO)
        if self.esta_na_aba_pagamentos():
            self.adicionar_log("Pagamentos ficou acess?vel logo ap?s tratar o popup.")
            return True
        return self.tentar_ir_pagamentos_via_dados_complementares()

    def clicar_carteira(self):
        self.adicionar_log("Clicando em Carteira...")
        self.clicar_seguro(By.XPATH, self.XPATH_BOTAO_CARTEIRA, "botão Carteira", timeout=self.TIMEOUT_PADRAO)
        self.adicionar_log("Botão Carteira clicado com sucesso.")
        return True

    def ir_para_pagamentos(self):
        self.adicionar_log("Tentando acessar a aba Pagamentos...")
        if self.esta_na_aba_pagamentos():
            self.adicionar_log("J? est? na aba Pagamentos.")
            self.popup_edicao_tratado = False
            return True
        popup_tratado = self.popup_edicao_tratado or self.clicar_popup_sim_se_aparecer(timeout=self.TIMEOUT_POPUP)
        if popup_tratado:
            if self.esta_na_aba_pagamentos():
                self.adicionar_log("Pagamentos ficou dispon?vel ap?s tratar o popup.")
                self.popup_edicao_tratado = False
                return True
            self.adicionar_log("Popup tratado. Pulando m?todo r?pido e seguindo direto pela rota de Dados complementares...")
            try:
                self.tentar_ir_pagamentos_via_dados_complementares()
                self.popup_edicao_tratado = False
                return True
            except Exception as erro_dados_popup:
                self.adicionar_log(f"Rota via Dados complementares falhou ap?s popup: {erro_dados_popup}")
                self.popup_edicao_tratado = False
                raise Exception(
                    "N?o foi poss?vel acessar a aba Pagamentos ap?s tratar o popup pela rota de Dados complementares."
                ) from erro_dados_popup
        try:
            self.tentar_ir_pagamentos_via_rapida()
            return True
        except Exception as erro_rapido:
            self.adicionar_log(f"M?todo r?pido para Pagamentos falhou: {erro_rapido}")
        try:
            self.tentar_ir_pagamentos_via_dados_complementares()
            return True
        except Exception as erro_dados:
            self.adicionar_log(f"Rota via Dados complementares falhou: {erro_dados}")
            raise Exception(
                "N?o foi poss?vel acessar a aba Pagamentos nem pelo m?todo r?pido nem pela rota de Dados complementares."
            ) from erro_dados

    def obter_texto_historico_pagamento(self):
        try:
            return self.obter_texto(By.XPATH, self.XPATH_HISTORICO_PAGAMENTO, timeout=self.TIMEOUT_CURTO)
        except Exception:
            return ""

    def _login_coral_api(self, force=False):
        if getattr(self, "coral_api_token", "") and not force:
            return self.coral_api_token
        usuario = self.entry_usuario.get().strip()
        senha = self.entry_senha.get().strip()
        if usuario and senha:
            self.adicionar_log(f"Wallet API: autenticando usuario {usuario}.")
            response = self._coral_api_json_request(
                "POST",
                self.CORAL_API_LOGIN_URL,
                payload={"login": usuario, "password": senha},
                auth=False,
                retry_auth=False,
                allow_http_error_json=True,
            )
            http_status = int(response.get("_http_status") or 0) if isinstance(response, dict) else 0
            if 200 <= http_status < 300:
                data = response.get("data") if isinstance(response, dict) else None
                token = str(data.get("token") or "").strip() if isinstance(data, dict) else ""
                if not token:
                    raise RuntimeError("Login da API do Coral nao retornou data.token.")
                self.coral_api_token = token
                self.coral_api_token_obtained_at = datetime.now()
                self.adicionar_log("Wallet API: autenticacao confirmada.")
                return token
            if not _coral_is_human_check_payload(response):
                detail = response.get("message") or response.get("error") or f"HTTP {http_status}"
                raise RuntimeError(f"Coral API HTTP {http_status}: {detail}")
        else:
            self.adicionar_log("Wallet API: iniciando login assistido no navegador.")

        sess = _coral_autenticar_navegador(
            previous_token=getattr(self, "_last_expired_coral_token", "") if force else "",
            log=self.adicionar_log,
            should_stop=lambda: bool(getattr(self, "parar_execucao", False)),
        )
        self.coral_api_token = str(sess["token"]).strip()
        self.coral_api_cookies = dict(sess.get("cookies") or {})
        if sess.get("user_agent"):
            self.coral_api_user_agent = str(sess["user_agent"]).strip()
        self.coral_api_token_obtained_at = datetime.now()
        self.adicionar_log("Wallet API: autenticacao assistida confirmada.")
        return self.coral_api_token

    def _coral_api_json_request(
        self,
        method,
        url,
        *,
        payload=None,
        auth=True,
        retry_auth=True,
        allow_http_error_json=False,
        extra_headers=None,
    ):
        if auth and not getattr(self, "coral_api_token", ""):
            self._login_coral_api()
        headers = {
            "Accept": "application/json, text/plain, */*",
            "Content-Type": "application/json",
            "User-Agent": getattr(self, "coral_api_user_agent", "RoboCobrancaMensal-WalletAPI/1.0"),
        }
        cookies = getattr(self, "coral_api_cookies", None) or None
        if cookies:
            headers["Origin"] = "https://coral.aluguefoco.com.br"
            headers["Referer"] = "https://coral.aluguefoco.com.br/"
        if auth:
            headers["Authorization"] = f"Bearer {self.coral_api_token}"
        if extra_headers:
            headers.update(extra_headers)

        try:
            response = requests.request(
                method.upper(),
                url,
                json=payload,
                headers=headers,
                cookies=cookies,
                timeout=self.CORAL_API_HTTP_TIMEOUT_SECONDS,
            )
        except requests.Timeout as exc:
            raise RuntimeError("Timeout ao comunicar com a API do Coral.") from exc
        except requests.RequestException as exc:
            raise RuntimeError(f"Falha de comunicacao com a API do Coral: {exc}") from exc

        try:
            parsed = response.json() if response.content else {}
        except ValueError:
            parsed = {"message": (response.text or "")[:500]}
        if not isinstance(parsed, dict):
            parsed = {"data": parsed}
        parsed.setdefault("_http_status", int(response.status_code))

        if response.status_code == 401 and auth and retry_auth:
            self.adicionar_log("Wallet API: sessao expirada; renovando o token uma unica vez.")
            self._last_expired_coral_token = self.coral_api_token
            self.coral_api_token = ""
            self._login_coral_api(force=True)
            return self._coral_api_json_request(
                method,
                url,
                payload=payload,
                auth=auth,
                retry_auth=False,
                allow_http_error_json=allow_http_error_json,
                extra_headers=extra_headers,
            )
        if response.status_code >= 400 and not allow_http_error_json:
            detail = parsed.get("message") or parsed.get("error") or f"HTTP {response.status_code}"
            raise RuntimeError(f"Coral API HTTP {response.status_code}: {detail}")
        return parsed

    @staticmethod
    def _extrair_mensagem_erro_api(resposta):
        if not isinstance(resposta, dict):
            return ""
        for key in ("message", "msg", "error", "errorList", "details"):
            val = resposta.get(key)
            if val:
                if isinstance(val, (dict, list)):
                    try:
                        return json.dumps(val, ensure_ascii=False)
                    except Exception:
                        return str(val)
                return str(val)
        data = resposta.get("data")
        if isinstance(data, dict):
            for key in ("message", "msg", "error", "errorList"):
                val = data.get(key)
                if val:
                    if isinstance(val, (dict, list)):
                        try:
                            return json.dumps(val, ensure_ascii=False)
                        except Exception:
                            return str(val)
                    return str(val)
        return ""

    @staticmethod
    def _texto_campo_api(value):
        if isinstance(value, str):
            return value.strip()
        if isinstance(value, dict):
            for key in ("description", "name", "label", "value", "status"):
                text = RoboCobrancaMensalApp._texto_campo_api(value.get(key))
                if text:
                    return text
        return ""

    @classmethod
    def _extrair_status_contrato_api(cls, data):
        reservation = data.get("reservation") if isinstance(data.get("reservation"), dict) else {}
        for owner in (data, reservation):
            for key in (
                "statusDescription",
                "rentAgreementStatus",
                "statusRentAgreement",
                "status",
            ):
                text = cls._texto_campo_api(owner.get(key))
                if text:
                    return text
        return ""

    @staticmethod
    def _extrair_email_cliente_api(customer):
        for key in ("email", "emailAddress", "customerEmail"):
            value = customer.get(key)
            if isinstance(value, str) and "@" in value:
                return value.strip()
        emails = customer.get("emails")
        if isinstance(emails, list):
            for item in emails:
                if isinstance(item, str) and "@" in item:
                    return item.strip()
                if isinstance(item, dict):
                    for key in ("email", "address", "value"):
                        value = item.get(key)
                        if isinstance(value, str) and "@" in value:
                            return value.strip()
        pending = list(customer.values())
        while pending:
            value = pending.pop(0)
            if isinstance(value, str) and re.fullmatch(r"[^\s@]+@[^\s@]+\.[^\s@]+", value.strip()):
                return value.strip()
            if isinstance(value, dict):
                pending.extend(value.values())
            elif isinstance(value, list):
                pending.extend(value)
        return ""

    @classmethod
    def _extrair_telefone_cliente_api(cls, data, fallback=""):
        customer = data.get("customer") if isinstance(data.get("customer"), dict) else {}
        reservation = data.get("reservation") if isinstance(data.get("reservation"), dict) else {}
        for owner in (customer, reservation, data):
            for key in (
                "phone1", "phone", "mobilePhone", "cellPhone", "phoneNumber", "phone2"
            ):
                value = cls._texto_campo_api(owner.get(key))
                if re.sub(r"\D", "", value):
                    return value
        return str(fallback or "").strip()

    def _consultar_contexto_contrato_api(
        self, numero_contrato, nome_fallback="", telefone_fallback=""
    ):
        numero_contrato = self.normalizar_contrato(numero_contrato)
        self.adicionar_log(f"Wallet API: consultando contrato {numero_contrato}.")
        response = self._coral_api_json_request(
            "GET", f"{self.CORAL_API_RENT_AGREEMENT_URL}/{quote(numero_contrato, safe='')}"
        )
        data = response.get("data") if isinstance(response, dict) else None
        if not isinstance(data, dict):
            raise RuntimeError(f"Consulta do contrato {numero_contrato} nao retornou data valida.")
        customer = data.get("customer") if isinstance(data.get("customer"), dict) else {}
        documento = str(customer.get("documentNumber") or "").strip()
        reservation = data.get("reservation") if isinstance(data.get("reservation"), dict) else {}
        reservation_id = str(reservation.get("id") or "").strip()
        if not documento:
            raise RuntimeError(f"Contrato {numero_contrato} sem CPF/CNPJ para localizar a Wallet.")
        if not reservation_id:
            raise RuntimeError(
                f"Contrato {numero_contrato} nao retornou data.reservation.id para consultar /tokens."
            )
        status = self._extrair_status_contrato_api(data)
        nome = ""
        for key in ("name", "fullName", "customerName"):
            nome = str(customer.get(key) or "").strip()
            if nome:
                break
        nome = nome or str(nome_fallback or "").strip()
        email = self._extrair_email_cliente_api(customer)
        telefone = self._extrair_telefone_cliente_api(data, fallback=telefone_fallback)
        self.adicionar_log(
            f"Coral API: contrato {numero_contrato} consultado; "
            f"status={status or '<nao informado>'}; email={'localizado' if email else 'ausente'}; "
            f"telefone={'localizado' if telefone else 'ausente'}."
        )
        return {
            "data": data,
            "documento": documento,
            "reservation_id": reservation_id,
            "status": status,
            "nome": nome,
            "email": email,
            "telefone": telefone,
        }

    def _consultar_contrato_wallet_api(self, numero_contrato):
        contexto = self._consultar_contexto_contrato_api(numero_contrato)
        return contexto["documento"], contexto["reservation_id"]

    def _validar_status_contrato_api(self, numero_contrato, status):
        normalized = self.normalizar_texto(status)
        waiting_markers = (
            "aguardando devolucao",
            "awaiting return",
            "waiting return",
            "waiting for return",
        )
        status_aceito = normalized == "open" or any(marker in normalized for marker in waiting_markers)
        if not status_aceito:
            raise RevisaoManualObrigatoria(
                f"Status do contrato {numero_contrato} nao confirmado como Aguardando devolucao pela API. "
                f"Retorno: {status or '<nao informado>'}."
            )
        if normalized == "open":
            self.adicionar_log(
                f"Coral API: status OPEN validado para {numero_contrato} "
                "(contrato aberto/aguardando devolucao)."
            )
        else:
            self.adicionar_log(f"Coral API: status validado para {numero_contrato}: {status}.")

    def _listar_cartoes_wallet_api(self, documento, reservation_id, numero_contrato):
        self.adicionar_log(f"Wallet API: consultando /tokens para {numero_contrato}.")
        response = self._coral_api_json_request(
            "POST",
            self.CORAL_API_TOKENS_URL,
            payload={"documentNumber": documento, "reservation": reservation_id},
        )
        raw_cards = response.get("data") if isinstance(response, dict) else None
        if raw_cards is None:
            raw_cards = []
        if not isinstance(raw_cards, list):
            raise RuntimeError(f"/tokens retornou formato inesperado para {numero_contrato}.")
        cards = []
        for item in raw_cards:
            if not isinstance(item, dict):
                continue
            if str(item.get("token") or "").strip() and str(item.get("adyenCustomerId") or "").strip():
                cards.append(item)
        self.adicionar_log(f"Wallet API: {len(cards)} cartao(oes) utilizavel(is) localizado(s).")
        return cards

    @staticmethod
    def _descricao_cartao_wallet_api(cartao, index):
        bandeira = str(cartao.get("cardFlag") or "Cartao").strip().upper() or "CARTAO"
        final = re.sub(r"\D", "", str(cartao.get("cardLastNumber") or ""))[-4:]
        return f"{bandeira} final {final}" if final else f"{bandeira} #{index}"

    @staticmethod
    def _detalhe_resposta_wallet_api(data):
        result = str(data.get("result") or data.get("status") or "").strip()
        message = str(data.get("message") or "").strip()
        refusal_code = str(data.get("refusalReasonCode") or "").strip()
        technical = str(data.get("technicalReason") or "").strip()
        parts = []
        if result:
            parts.append(f"result={result}")
        if refusal_code:
            parts.append(f"refusalReasonCode={refusal_code}")
        if message:
            parts.append(f"message={message}")
        if technical and technical != message:
            parts.append(f"technicalReason={technical}")
        return " | ".join(parts) or "resposta sem motivo detalhado"

    @staticmethod
    def _resposta_wallet_e_recusa_inequivoca(data):
        status = str(data.get("status") or "").strip().upper()
        result = str(data.get("result") or "").strip().upper()
        message = str(data.get("message") or "").strip().upper()
        return bool(
            status in {"REFUSED", "DECLINED", "CANCELLED", "ERROR"}
            or result in {"REFUSED", "DECLINED", "CANCELLED", "ERROR"}
            or data.get("refusalReasonCode") not in (None, "")
            or str(data.get("technicalReason") or "").strip()
            or message.startswith("ADYEN_")
        )

    def _executar_wallet_payment_api(self, numero_contrato, documento, cartao, valor_pagamento):
        token = str(cartao.get("token") or "").strip()
        customer_id = str(cartao.get("adyenCustomerId") or "").strip()
        if not token or not customer_id:
            raise RuntimeError("Cartao retornado por /tokens sem identificadores obrigatorios.")
        valor = self.converter_valor_monetario(valor_pagamento)
        if valor is None or valor <= 0:
            raise RuntimeError("Valor de cobranca invalido para a Wallet API.")
        payload = {
            "documentNumber": documento,
            "adyenCustomerId": customer_id,
            "token": token,
            "reservation": self.normalizar_contrato(numero_contrato),
            "paymentCode": 0,
            "value": round(float(valor), 2),
            "installments": 1,
            "datePayment": _wallet_payment_date_iso(date.today()),
            "isWallet": True,
        }
        encrypted = _cryptojs_aes_encrypt_json(payload, self.CORAL_WALLET_ENCODE)
        return self._coral_api_json_request(
            "POST",
            self.CORAL_API_WALLET_PAYMENT_URL,
            payload={"data": encrypted},
            allow_http_error_json=True,
        )

    @staticmethod
    def _pagamento_contrato_tem_transacao(pagamento, transaction_id):
        if not isinstance(pagamento, dict):
            return False
        alvo = str(transaction_id or "").strip()
        if not alvo:
            return False
        if str(pagamento.get("transactionNumber") or "").strip() == alvo:
            return True
        if str(pagamento.get("authorization") or "").strip() == alvo:
            return True
        integration = pagamento.get("integrationData")
        if isinstance(integration, str) and alvo in integration:
            return True
        return isinstance(integration, dict) and any(
            str(integration.get(chave) or "").strip() == alvo
            for chave in ("transactionId", "transactionNumber", "authorization")
        )

    @staticmethod
    def _id_api(valor):
        if isinstance(valor, dict):
            return valor.get("id")
        return valor

    @staticmethod
    def _extrair_codigo_cupom_api(item):
        if isinstance(item, str):
            return item.strip()
        if isinstance(item, dict):
            cupom_obj = item.get("coupon")
            if isinstance(cupom_obj, dict) and cupom_obj.get("code"):
                return str(cupom_obj.get("code")).strip()
            if item.get("code"):
                return str(item.get("code")).strip()
        return ""

    @classmethod
    def _montar_cupons_formulario_api(cls, contrato_data, search_id):
        cupons_search_id = str(
            contrato_data.get("couponsSearchId")
            or f"CORAL-COUPONS-{int(time.time() * 1000)}"
        )
        cupons_detalhados = contrato_data.get("couponsDetailed")
        detalhes = (
            cupons_detalhados.get("details")
            if isinstance(cupons_detalhados, dict) and isinstance(cupons_detalhados.get("details"), dict)
            else cupons_detalhados
        )
        if isinstance(detalhes, dict):
            incluidos_raw = detalhes.get("included") or []
            conquistados_raw = detalhes.get("conquered") or []
            adicionados_raw = detalhes.get("added") or []
            incluidos = [
                cls._extrair_codigo_cupom_api(item)
                for item in incluidos_raw
                if cls._extrair_codigo_cupom_api(item)
            ]
            conquistados_codigos = [
                cls._extrair_codigo_cupom_api(item)
                for item in (conquistados_raw if isinstance(conquistados_raw, list) else [conquistados_raw])
                if cls._extrair_codigo_cupom_api(item)
            ]
            adicionados_codigos = [
                cls._extrair_codigo_cupom_api(item)
                for item in (adicionados_raw if isinstance(adicionados_raw, list) else [adicionados_raw])
                if cls._extrair_codigo_cupom_api(item)
            ]
            drv_total = detalhes.get("drvTotal", 0) or 0
            if not drv_total:
                for lista in (incluidos_raw, conquistados_raw, adicionados_raw):
                    if isinstance(lista, list):
                        for item in lista:
                            if isinstance(item, dict):
                                drv_total += (item.get("drvTotal", 0) or 0)
            return {
                "searchId": cupons_search_id,
                "included": incluidos,
                "conquered": conquistados_codigos[0] if conquistados_codigos else None,
                "added": adicionados_codigos[0] if adicionados_codigos else None,
                "drvTotal": drv_total,
            }

        cupons_raw = contrato_data.get("coupons")
        if isinstance(cupons_raw, str) and cupons_raw.strip().startswith("["):
            try:
                lista_cupons = json.loads(cupons_raw)
                if isinstance(lista_cupons, list):
                    incluidos = [
                        str(c.get("code")).strip()
                        for c in lista_cupons
                        if isinstance(c, dict) and c.get("type") == "included" and c.get("code")
                    ]
                    conquistados = [
                        str(c.get("code")).strip()
                        for c in lista_cupons
                        if isinstance(c, dict) and c.get("type") == "conquered" and c.get("code")
                    ]
                    adicionados = [
                        str(c.get("code")).strip()
                        for c in lista_cupons
                        if isinstance(c, dict) and c.get("type") == "added" and c.get("code")
                    ]
                    drv_total = sum(
                        ((c.get("discount") or {}).get("drvTotal", 0) or 0)
                        for c in lista_cupons
                        if isinstance(c, dict)
                    )
                    return {
                        "searchId": cupons_search_id,
                        "included": incluidos,
                        "conquered": conquistados[0] if conquistados else None,
                        "added": adicionados[0] if adicionados else None,
                        "drvTotal": drv_total,
                    }
            except Exception:
                pass
        if isinstance(cupons_raw, dict):
            cupons_dict = copy.deepcopy(cupons_raw)
            cupons_dict.setdefault("searchId", cupons_search_id)
            return cupons_dict
        return {
            "searchId": cupons_search_id,
            "included": [],
            "conquered": None,
            "added": None,
            "drvTotal": 0,
        }

    @staticmethod
    def _montar_opcionais_formulario_api(contrato_data):
        opcionais_origem = contrato_data.get("optionals") or []
        if not isinstance(opcionais_origem, list):
            raise RuntimeError("Contrato retornou optionals em formato invalido.")
        opcionais = []
        for item in opcionais_origem:
            if not isinstance(item, dict):
                continue
            item_copia = copy.deepcopy(item)
            if "optionalHistory" in item_copia:
                item_copia["optionalHistory"] = ""
            opcionais.append(item_copia)
        return opcionais

    @classmethod
    def _obter_numero_pacote_api(cls, contrato_data, customer):
        if contrato_data.get("packageNumber") is not None:
            return contrato_data.get("packageNumber")
        classe_id = cls._id_api(contrato_data.get("vehicleClass"))
        pacotes = customer.get("packagesTravelMore") if isinstance(customer, dict) else None
        if isinstance(pacotes, list):
            if classe_id is not None:
                for pacote in pacotes:
                    if not isinstance(pacote, dict):
                        continue
                    classe_pacote = (
                        pacote.get("vehicleClassId")
                        if "vehicleClassId" in pacote
                        else pacote.get("vehicleClass")
                    )
                    num_pacote = (
                        pacote.get("packageNumber")
                        if "packageNumber" in pacote
                        else pacote.get("number")
                    )
                    if classe_pacote == classe_id and num_pacote is not None:
                        return num_pacote
            for pacote in pacotes:
                if not isinstance(pacote, dict):
                    continue
                num_pacote = (
                    pacote.get("packageNumber")
                    if "packageNumber" in pacote
                    else pacote.get("number")
                )
                if num_pacote is not None:
                    return num_pacote
        return None

    def _montar_pagamento_wallet_contrato(self, valor_pagamento, transaction_id, data_pagamento=None):
        valor = round(float(self.converter_valor_monetario(valor_pagamento)), 2)
        if valor <= 0:
            raise RuntimeError(f"Valor invalido para registro de pagamento no contrato: {valor_pagamento!r}")
        tx_id = str(transaction_id or "").strip()
        if not tx_id:
            raise RuntimeError("transactionId ausente para registro de pagamento wallet no contrato.")
        return {
            "type": "wallet",
            "value": valor,
            "date": _wallet_payment_date_iso(data_pagamento or date.today()),
            "transactionNumber": tx_id,
            "installments": 1,
            "acquirer": "ADYEN",
        }

    def _montar_payload_calculo_pagamento_contrato(self, contrato_data, search_id, cupons_obj=None):
        cupons = cupons_obj or self._montar_cupons_formulario_api(contrato_data, search_id)
        return {
            "rentAgreement": {"id": contrato_data.get("id")},
            "searchId": search_id,
            "isOldPrice": bool(contrato_data.get("isOldPrice", False)),
            "paidPrice": contrato_data.get("paidPrice", 0) or 0,
            "optionals": self._montar_opcionais_formulario_api(contrato_data),
            "action": "edit",
            "coupons": cupons,
            "totalPrice": contrato_data.get("totalPrice", 0) or 0,
            "discountPrice": contrato_data.get("discountPrice", 0) or 0,
            "discountPricePrepayment": contrato_data.get("discountPricePrepayment"),
            "days": int(contrato_data.get("days") or 0),
            "extraHours": int(contrato_data.get("extraHours") or 0),
            "tagPrice": contrato_data.get("tagPrice", 0) or 0,
        }

    def _montar_payload_registro_cartao(self, contrato_data, valor_pagamento=None, transaction_id=None, cartao=None):
        if not isinstance(contrato_data, dict) or not contrato_data.get("id"):
            raise RuntimeError("Consulta do contrato sem data.id para registrar o pagamento.")
        customer = contrato_data.get("customer") if isinstance(contrato_data.get("customer"), dict) else {}
        search_id = str(contrato_data.get("searchId") or f"CORAL-{int(time.time() * 1000)}")

        pagamentos_atuais = copy.deepcopy(contrato_data.get("payments") or [])
        if not isinstance(pagamentos_atuais, list):
            raise RuntimeError("Contrato retornou payments em formato invalido.")

        ja_registrado = any(
            self._pagamento_contrato_tem_transacao(item, transaction_id)
            for item in pagamentos_atuais
        )
        if ja_registrado:
            pagamentos_finais = pagamentos_atuais
        else:
            novo_pagamento_wallet = self._montar_pagamento_wallet_contrato(
                valor_pagamento=valor_pagamento,
                transaction_id=transaction_id,
            )
            # Reproduz exatamente a ordem do front-end Coral (HAR):
            # pagamentos regulares (bail != True) -> novo pagamento wallet -> pagamentos caução (bail == True)
            pagamentos_normais = [
                item for item in pagamentos_atuais
                if not (isinstance(item, dict) and bool(item.get("bail")))
            ]
            pagamentos_caucao = [
                item for item in pagamentos_atuais
                if isinstance(item, dict) and bool(item.get("bail"))
            ]
            pagamentos_finais = pagamentos_normais + [novo_pagamento_wallet] + pagamentos_caucao

        country_obj = customer.get("country") if isinstance(customer.get("country"), dict) else {}
        customer_country_iso = (
            contrato_data.get("customerCountryIso")
            or customer.get("customerCountryIso")
            or country_obj.get("iso3")
            or country_obj.get("iso")
            or "BRA"
        )
        return_info = contrato_data.get("return")
        if not isinstance(return_info, dict):
            return_info = {
                "accessories": {},
                "accessoriesForm": {},
                "returnWithoutLeave": False,
            }
        else:
            return_info = copy.deepcopy(return_info)
            if "store" in return_info and isinstance(return_info.get("store"), dict):
                return_info["store"] = self._id_api(return_info.get("store"))

        payload = {
            "id": contrato_data["id"],
            "documentNumber": customer.get("documentNumber") or contrato_data.get("documentNumber") or "",
            "name": customer.get("name") or contrato_data.get("name") or "",
            "alias": customer.get("alias") if "alias" in customer else contrato_data.get("alias", ""),
            "birthDate": customer.get("birthDate") or contrato_data.get("birthDate"),
            "nationality": self._id_api(customer.get("nationality") if "nationality" in customer else contrato_data.get("nationality")),
            "email": customer.get("email") or contrato_data.get("email") or "",
            "phone1": customer.get("phone1") or contrato_data.get("phone1") or "",
            "phoneAcceptWhatsapp": bool(
                customer.get("phoneAcceptWhatsapp")
                if "phoneAcceptWhatsapp" in customer
                else contrato_data.get("phoneAcceptWhatsapp", False)
            ),
            "phone2": customer.get("phone2") if "phone2" in customer else contrato_data.get("phone2", ""),
            "cep": customer.get("cep") or contrato_data.get("cep") or "",
            "country": self._id_api(customer.get("country") if "country" in customer else contrato_data.get("country")),
            "state": self._id_api(customer.get("state") if "state" in customer else contrato_data.get("state")),
            "city": self._id_api(customer.get("city") if "city" in customer else contrato_data.get("city")),
            "neighborhood": customer.get("neighborhood") or contrato_data.get("neighborhood") or "",
            "addressStreet": customer.get("addressStreet") or contrato_data.get("addressStreet") or "",
            "number": customer.get("number") or contrato_data.get("number") or "",
            "complement": customer.get("complement") if "complement" in customer else contrato_data.get("complement", ""),
            "driverLicense": customer.get("driverLicense") or contrato_data.get("driverLicense") or "",
            "driverLicenseValidateDate": (
                customer.get("driverLicenseValidateDate") or contrato_data.get("driverLicenseValidateDate")
            ),
            "driverLicenseIssueDate": (
                customer.get("driverLicenseIssueDate") or contrato_data.get("driverLicenseIssueDate")
            ),
            "driverLicenseNotRequired": bool(
                customer.get("driverLicenseNotRequired")
                if "driverLicenseNotRequired" in customer
                else contrato_data.get("driverLicenseNotRequired", False)
            ),
            "comment": contrato_data.get("comment") if "comment" in contrato_data else customer.get("comment", ""),
            "type": customer.get("type") or contrato_data.get("type") or "PF",
            "status": contrato_data.get("status") or "OPEN",
            "passport": customer.get("passport") if "passport" in customer else contrato_data.get("passport"),
            "useInternationalDocument": bool(
                customer.get("useInternationalDocument")
                if "useInternationalDocument" in customer
                else contrato_data.get("useInternationalDocument", False)
            ),
            "lastScore": customer.get("lastScore") if "lastScore" in customer else contrato_data.get("lastScore"),
            "lastScoreDate": (
                customer.get("lastScoreDate") if "lastScoreDate" in customer else contrato_data.get("lastScoreDate")
            ),
            "customerCountryIso": customer_country_iso,
            "return": return_info,
            "upgradeType": contrato_data.get("upgradeType"),
            "upgradeVehicleClass": self._id_api(contrato_data.get("upgradeVehicleClass")),
            "upgradeReason": self._id_api(contrato_data.get("upgradeReason")),
            "upgradeUpsellComment": contrato_data.get("upgradeUpsellComment"),
            "optionals": self._montar_opcionais_formulario_api(contrato_data),
            "coupons": self._montar_cupons_formulario_api(contrato_data, search_id),
            "payments": pagamentos_finais,
            "extraDays": contrato_data.get("extraDays"),
            "regardDma": bool(contrato_data.get("regardDma", False)),
            "disregardDma": bool(contrato_data.get("disregardDma", False)),
            "isOldPrice": bool(contrato_data.get("isOldPrice", False)),
            "nonRevPermissionPosted": bool(
                contrato_data.get("nonRevPermissionPosted")
                if contrato_data.get("nonRevPermissionPosted") is not None
                else True
            ),
            "nonRevPermissionFinished": bool(
                contrato_data.get("nonRevPermissionFinished")
                if contrato_data.get("nonRevPermissionFinished") is not None
                else True
            ),
            "packageNumber": self._obter_numero_pacote_api(contrato_data, customer),
            "paidPrice": contrato_data.get("paidPrice", 0) or 0,
            "discountPricePrepayment": contrato_data.get("discountPricePrepayment"),
            "digitalFineValue": contrato_data.get("digitalFineValue"),
            "tagPrice": contrato_data.get("tagPrice", 0) or 0,
            "searchId": search_id,
        }
        if "customerExperience" in contrato_data:
            payload["customerExperience"] = copy.deepcopy(contrato_data.get("customerExperience"))
        if "rescue" in contrato_data:
            payload["rescue"] = copy.deepcopy(contrato_data.get("rescue"))

        for campo in ("upgradeReason", "upgradeType", "upgradeUpsellComment", "upgradeVehicleClass"):
            if not payload.get(campo):
                payload.pop(campo, None)

        payload_filtrado = {
            campo: payload[campo]
            for campo in self.RENT_AGREEMENT_PUT_FIELDS
            if campo in payload
        }
        return payload_filtrado, ja_registrado

    def _obter_search_id_e_precificar_contrato(self, contrato_data):
        """Gera a sessão de precificação no Redis via /available e /optional para permitir o salvamento PUT."""
        contrato_id = str(contrato_data.get("id") or "").strip()
        customer = contrato_data.get("customer") if isinstance(contrato_data.get("customer"), dict) else {}
        nationality = customer.get("nationality")
        nationality_id = nationality.get("id") if isinstance(nationality, dict) else (nationality or 31)
        doc_number = str(customer.get("documentNumber") or "").strip()

        origin_store = contrato_data.get("originStore") or contrato_data.get("fromStore") or {}
        store_from = origin_store.get("id") or origin_store.get("code") or "SAO11"
        dest_store = contrato_data.get("destinationStore") or contrato_data.get("toStore") or {}
        store_to = dest_store.get("id") or dest_store.get("code") or store_from

        def _formatar_data_coral(val_raw, fallback=None):
            val = str(val_raw or fallback or "").strip()
            if not val:
                return datetime.now().strftime("%Y-%m-%d %H:%M")
            try:
                val_limpo = val.replace("Z", "+00:00")
                dt = datetime.fromisoformat(val_limpo)
                if dt.tzinfo:
                    dt = dt.astimezone()
                return dt.strftime("%Y-%m-%d %H:%M")
            except Exception:
                return val[:16].replace("T", " ")

        date_from = _formatar_data_coral(contrato_data.get("startDate"))
        date_to = _formatar_data_coral(contrato_data.get("endDate"), contrato_data.get("expectedEndDate"))

        payload_avail = {
            "from": {"store": str(store_from), "date": date_from},
            "to": {"store": str(store_to), "date": date_to},
            "cdp": str(contrato_data.get("cdpCode") or contrato_data.get("cdp") or "DEFAULT"),
            "paymentMethod": "FPF",
            "source": (contrato_data.get("source") or {}).get("id", 8) if isinstance(contrato_data.get("source"), dict) else 8,
            "searched": True,
            "reservation": contrato_id,
            "isRentAgreement": True,
            "isRentAgreementEdit": True,
            "nationality": int(nationality_id or 31),
            "documentNumber": doc_number,
        }

        search_id = None
        try:
            url_avail = f"{self.CORAL_API_BASE_URL}/api/pricing/rates/rental-rate/available"
            resp_avail = self._coral_api_json_request(
                "POST", url_avail, payload=payload_avail, retry_auth=False, allow_http_error_json=True
            )
            data_avail = resp_avail.get("data") if isinstance(resp_avail, dict) else {}
            if isinstance(data_avail, dict) and data_avail.get("searchId"):
                search_id = str(data_avail.get("searchId")).strip()
        except Exception as exc_avail:
            self.adicionar_log(f"Coral API: aviso ao consultar /available ({exc_avail}).")

        if not search_id:
            search_id = f"CORAL-{int(time.time() * 1000)}"
            return search_id

        # Precificação dos opcionais vinculada ao searchId no Redis
        try:
            url_opt = (
                f"{self.CORAL_API_BASE_URL}/api/reservation/optional"
                f"?key={quote(str(search_id), safe='')}&reservation={quote(contrato_id, safe='')}"
            )
            self._coral_api_json_request("GET", url_opt, retry_auth=False, allow_http_error_json=True)
        except Exception as exc_opt:
            self.adicionar_log(f"Coral API: aviso ao precificar opcionais ({exc_opt}).")

        return search_id

    def _registrar_pagamento_aprovado_no_contrato(self, numero_contrato, contexto_api, valor_pagamento, transaction_id, cartao):
        """Salva a edição do contrato no Coral (PUT /rentagreement) para abater o valor devido e recalcular o saldo."""
        try:
            contexto_atualizado = self._consultar_contexto_contrato_api(numero_contrato)
            contrato_data = contexto_atualizado.get("data") if isinstance(contexto_atualizado, dict) else None
        except Exception:
            contrato_data = contexto_api.get("data") if isinstance(contexto_api, dict) else None

        if not isinstance(contrato_data, dict) or not contrato_data.get("id"):
            self.adicionar_log(
                f"Coral API: aviso ao obter dados para salvar {numero_contrato}; transação {transaction_id} aprovada."
            )
            return True

        # 1. Obtém a sessão de precificação no Redis (searchId) para evitar 'Redis data expired'
        search_id = self._obter_search_id_e_precificar_contrato(contrato_data)

        # 2. Monta o payload completo do formulário com todos os pagamentos e searchId válido
        try:
            payload, ja_registrado = self._montar_payload_registro_cartao(
                contrato_data, valor_pagamento, transaction_id, cartao
            )
            payload["searchId"] = search_id
            for campo in ("upgradeReason", "upgradeType", "upgradeUpsellComment", "upgradeVehicleClass"):
                if not payload.get(campo):
                    payload.pop(campo, None)
        except Exception as exc:
            self.adicionar_log(
                f"Coral API: aviso ao montar payload de salvamento ({exc}); "
                "transação aprovada preservada."
            )
            return True

        # 3. Pré-cálculo financeiro dos pagamentos (POST /api/rentagreement/payment)
        try:
            payload_calculo = self._montar_payload_calculo_pagamento_contrato(
                contrato_data, search_id, payload.get("coupons")
            )
            self._coral_api_json_request(
                "POST",
                self.CORAL_API_RENT_AGREEMENT_PAYMENT_URL,
                payload=payload_calculo,
                retry_auth=False,
                allow_http_error_json=True,
            )
        except Exception as exc:
            self.adicionar_log(f"Coral API: aviso ao validar cálculo financeiro ({exc}).")

        # 4. Salva o contrato via PUT para recalcular e abater os valores devidos
        self.adicionar_log(
            f"Coral API: salvando contrato {numero_contrato} para abater valor devido "
            f"(transactionNumber={transaction_id})."
        )
        try:
            resposta = self._coral_api_json_request(
                "PUT", self.CORAL_API_RENT_AGREEMENT_URL,
                payload=payload, retry_auth=False, allow_http_error_json=True,
            )
            http_status = int(resposta.get("_http_status", 0) or 0)
            if http_status >= 400:
                detalhe_erro = self._extrair_mensagem_erro_api(resposta)
                self.adicionar_log(
                    f"Coral API: aviso no salvamento do contrato ({http_status}: {detalhe_erro})."
                )
            else:
                self.adicionar_log(
                    f"Coral API: contrato {numero_contrato} salvo com sucesso no Coral e cálculo recalculado."
                )
        except Exception as exc:
            self.adicionar_log(f"Coral API: aviso ao enviar PUT de salvamento ({exc}).")

        # 5. Libera alocação de edição da tela do contrato (removeAllocation)
        try:
            self._coral_api_json_request(
                "POST",
                self.CORAL_API_REMOVE_ALLOCATION_URL,
                payload={"id": str(numero_contrato).strip()},
                retry_auth=False,
                allow_http_error_json=True,
            )
        except Exception:
            pass

        return True

    def _caminho_checkpoint_api(self):
        return self.API_CHECKPOINT_DIR / f"cobrancas_api_{date.today().strftime('%Y%m%d')}.jsonl"

    def _checkpoint_api_ja_cobrado(self, numero_contrato, valor_pagamento):
        path = self._caminho_checkpoint_api()
        if not path.exists():
            return False
        expected_contract = self.normalizar_contrato(numero_contrato)
        expected_value = round(float(self.converter_valor_monetario(valor_pagamento)), 2)
        try:
            with path.open("r", encoding="utf-8") as handle:
                for line in handle:
                    try:
                        event = json.loads(line)
                    except Exception:
                        continue
                    if (
                        event.get("status") in {"COBRADO", "COBRADO_REGISTRO_CONTRATO_INDETERMINADO"}
                        and self.normalizar_contrato(event.get("contrato")) == expected_contract
                        and abs(float(event.get("valor") or 0) - expected_value) < 0.01
                    ):
                        return True
        except Exception as exc:
            raise RevisaoManualObrigatoria(
                f"Nao foi possivel consultar o checkpoint local antes de cobrar {expected_contract}: {exc}"
            ) from exc
        return False

    def _registrar_checkpoint_api(
        self, numero_contrato, valor_pagamento, transaction_id,
        status="COBRADO",
    ):
        path = self._caminho_checkpoint_api()
        path.parent.mkdir(parents=True, exist_ok=True)
        event = {
            "data_hora": datetime.now().isoformat(timespec="seconds"),
            "contrato": self.normalizar_contrato(numero_contrato),
            "valor": round(float(self.converter_valor_monetario(valor_pagamento)), 2),
            "status": status,
            "transactionId": str(transaction_id or "").strip(),
        }
        try:
            with path.open("a", encoding="utf-8") as handle:
                handle.write(json.dumps(event, ensure_ascii=False, separators=(",", ":")) + "\n")
                handle.flush()
        except Exception as exc:
            raise RevisaoManualObrigatoria(
                f"Pagamento aprovado para {numero_contrato}, mas o checkpoint local nao pôde ser salvo. "
                f"Nao repita automaticamente: {exc}"
            ) from exc
        self.adicionar_log(f"Wallet API: checkpoint local salvo para {numero_contrato}.")

    def tentar_cobranca_wallet_api(self, numero_contrato, valor_pagamento, contexto_api=None):
        if self._checkpoint_api_ja_cobrado(numero_contrato, valor_pagamento):
            self.adicionar_log(
                f"Wallet API: {numero_contrato} ja possui cobranca aprovada no checkpoint de hoje; "
                "nova tentativa bloqueada."
            )
            self.cobrancas_concluidas += 1
            return True
        contexto_api = contexto_api or self._consultar_contexto_contrato_api(numero_contrato)
        documento = contexto_api["documento"]
        reservation_id = contexto_api["reservation_id"]
        cartoes = self._listar_cartoes_wallet_api(documento, reservation_id, numero_contrato)
        if not cartoes:
            self.adicionar_log(f"Wallet API: contrato {numero_contrato} sem cartoes tokenizados.")
            return False

        descricoes = [self._descricao_cartao_wallet_api(card, i) for i, card in enumerate(cartoes, start=1)]
        self.adicionar_log(
            f"Wallet API: {len(cartoes)} cartao(oes) localizado(s): {', '.join(descricoes)}."
        )
        for index, cartao in enumerate(cartoes, start=1):
            self.verificar_controle_execucao()
            descricao = self._descricao_cartao_wallet_api(cartao, index)
            self.adicionar_log(
                f"Wallet API: tentando {descricao} ({index}/{len(cartoes)}), "
                f"valor R$ {self.formatar_valor_pagamento(valor_pagamento)}, 1x."
            )
            try:
                response = self._executar_wallet_payment_api(
                    numero_contrato, documento, cartao, valor_pagamento
                )
            except Exception as exc:
                raise RevisaoManualObrigatoria(
                    f"Resposta da tentativa em {descricao} ficou indeterminada. "
                    f"Nenhum outro cartao sera tentado: {exc}"
                ) from exc

            http_status = int(response.get("_http_status", 200) or 200)
            raw_data = response.get("data") if isinstance(response, dict) else None
            data = raw_data if isinstance(raw_data, dict) else response
            if not isinstance(data, dict):
                data = {}
            status = str(data.get("status") or "").strip()
            transaction_id = str(data.get("transactionId") or "").strip()
            if status == "Authorised" and transaction_id:
                self.adicionar_log(
                    f"Wallet API: APROVADO {numero_contrato} | {descricao} | transactionId={transaction_id}"
                )
                # O cartão já foi debitado com sucesso na Adyen. Grava imediatamente no checkpoint
                # local para que nenhum outro cartão ou tentativa seja disparado neste contrato.
                self._registrar_checkpoint_api(
                    numero_contrato, valor_pagamento, transaction_id, status="COBRADO"
                )
                self.cobrancas_concluidas += 1
                try:
                    self._registrar_pagamento_aprovado_no_contrato(
                        numero_contrato,
                        contexto_api,
                        valor_pagamento,
                        transaction_id,
                        cartao,
                    )
                except Exception as erro_reg:
                    self.adicionar_log(
                        f"Coral API: aviso ao confirmar/salvar pagamento {transaction_id} no contrato: {erro_reg}"
                    )
                return True

            if http_status >= 500 or http_status in {408, 425, 429}:
                raise RevisaoManualObrigatoria(
                    f"Wallet API retornou HTTP {http_status} apos a tentativa em {descricao}. "
                    "Resultado indeterminado; os demais cartoes nao serao tentados."
                )
            detalhe = self._detalhe_resposta_wallet_api(data)
            if not self._resposta_wallet_e_recusa_inequivoca(data):
                raise RevisaoManualObrigatoria(
                    f"Wallet API retornou resultado nao reconhecido em {descricao}: {detalhe}. "
                    "Os demais cartoes nao serao tentados."
                )
            self.adicionar_log(f"Wallet API: RECUSADO em {descricao}: {detalhe}")

        self.adicionar_log("Wallet API: todos os cartoes foram recusados.")
        return False

    def _criar_link_pagamento_api(self, numero_contrato, valor_pagamento, contexto_api):
        documento = re.sub(r"\D", "", str(contexto_api.get("documento") or ""))
        nome = str(contexto_api.get("nome") or "").strip()
        email = str(contexto_api.get("email") or "").strip()
        valor = self.converter_valor_monetario(valor_pagamento)
        if not documento:
            raise RuntimeError(f"Documento ausente para criar o link de {numero_contrato}.")
        if not nome:
            raise RuntimeError(f"Nome do cliente ausente para criar o link de {numero_contrato}.")
        if not re.fullmatch(r"[^\s@]+@[^\s@]+\.[^\s@]+", email):
            raise RuntimeError(f"E-mail ausente ou invalido para criar o link de {numero_contrato}.")
        if valor is None or valor <= 0:
            raise RuntimeError(f"Valor invalido para criar o link de {numero_contrato}.")
        payload = {
            "reference": self.normalizar_contrato(numero_contrato),
            "amount": {"value": round(float(valor), 2)},
            "isPrePayment": False,
            "isFromApp": False,
            "isCheckin": False,
            "documentNumber": documento,
            "customerName": nome,
            "customerEmail": email,
            "dateInRA": _wallet_payment_date_iso(date.today()),
            "typePayDue": "due",
        }
        self.adicionar_log(
            f"Pay by Link API: criando link para {numero_contrato}, "
            f"valor R$ {self.formatar_valor_pagamento(valor)}."
        )
        try:
            response = self._coral_api_json_request(
                "POST",
                self.CORAL_API_PAY_BY_LINK_CREATE_URL,
                payload=payload,
                extra_headers={
                    "Origin": "https://coral.aluguefoco.com.br",
                    "Referer": "https://coral.aluguefoco.com.br/",
                },
            )
        except Exception as exc:
            raise RevisaoManualObrigatoria(
                f"Nao foi possivel confirmar a criacao do link para {numero_contrato}. "
                f"O POST nao sera repetido automaticamente: {exc}"
            ) from exc
        data = response.get("data") if isinstance(response, dict) else None
        link = str(data.get("link") or "").strip() if isinstance(data, dict) else ""
        parsed = urlparse(link)
        if (
            parsed.scheme.lower() != "https"
            or parsed.hostname != "livecheckout.aluguefoco.com.br"
            or not parsed.path.startswith("/checkout/")
        ):
            raise RevisaoManualObrigatoria(
                f"Pay by Link retornou link ausente ou inesperado para {numero_contrato}; "
                "a chamada nao sera repetida automaticamente."
            )
        self.links_gerados += 1
        self.adicionar_log(f"Pay by Link API: link confirmado para {numero_contrato}.")
        return link

    def _normalizar_telefone_messenger_coral(self, telefone):
        digits = re.sub(r"\D", "", str(telefone or ""))
        if digits.startswith("0"):
            digits = digits[1:]
        if digits.startswith("55"):
            nacional = digits[2:]
        else:
            nacional = digits
        if len(nacional) == 10:
            nacional = nacional[:2] + "9" + nacional[2:]
        if len(nacional) != 11:
            return ""
        return f"055{nacional}"

    def _enviar_link_whatsapp_coral_api(self, numero_contrato, link, contexto_api):
        contrato = self.normalizar_contrato(numero_contrato)
        telefone = self._normalizar_telefone_messenger_coral(contexto_api.get("telefone"))
        nome = str(contexto_api.get("nome") or "").strip()
        if not telefone:
            erro = "Telefone ausente ou invalido para envio pelo WhatsApp do Coral."
            self.adicionar_log(f"WhatsApp Coral API: NAO ENVIADO para {contrato}: {erro}")
            return {"status": "Não Enviado", "erro": erro}
        if not nome:
            erro = "Nome do cliente ausente para envio pelo WhatsApp do Coral."
            self.adicionar_log(f"WhatsApp Coral API: NAO ENVIADO para {contrato}: {erro}")
            return {"status": "Não Enviado", "erro": erro}

        payload = {
            "phone": telefone,
            "link": str(link or "").strip(),
            "name": nome,
            "type": 0,
            "rentAgreementId": contrato,
            "activeNewPBL": True,
        }
        self.adicionar_log(f"WhatsApp Coral API: enviando link para {contrato}.")
        try:
            response = self._coral_api_json_request(
                "POST",
                self.CORAL_API_WHATSAPP_SEND_URL,
                payload=payload,
                auth=False,
                allow_http_error_json=True,
                extra_headers={
                    "Origin": "https://coral.aluguefoco.com.br",
                    "Referer": "https://coral.aluguefoco.com.br/",
                },
            )
        except Exception as exc:
            erro = (
                "Resultado indeterminado no envio do WhatsApp pelo Coral; "
                f"o POST nao sera repetido automaticamente: {exc}"
            )
            self.adicionar_log(f"WhatsApp Coral API: RESULTADO INDETERMINADO para {contrato}.")
            return {"status": "Resultado Indeterminado", "erro": erro}

        http_status = int(response.get("_http_status", 200) or 200)
        data = response.get("data") if isinstance(response, dict) else None
        result = data.get("result") if isinstance(data, dict) else None
        notification = result.get("notification") if isinstance(result, dict) else None
        notification_id = (
            str(notification.get("_id") or "").strip() if isinstance(notification, dict) else ""
        )
        if 200 <= http_status < 300 and notification_id:
            self.adicionar_log(f"WhatsApp Coral API: ENVIADO com sucesso para {contrato}.")
            return {
                "status": "Enviado com Sucesso",
                "erro": "",
                "notification_id": notification_id,
            }

        detalhe = str(response.get("message") or response.get("error") or "").strip()
        if http_status >= 400:
            erro = f"WhatsApp Coral API retornou HTTP {http_status}"
            if detalhe:
                erro += f": {detalhe}"
            self.adicionar_log(f"WhatsApp Coral API: ERRO NO ENVIO para {contrato} (HTTP {http_status}).")
            return {"status": "Erro no Envio", "erro": erro}

        erro = "Resposta do WhatsApp Coral sem confirmacao de notificacao."
        self.adicionar_log(f"WhatsApp Coral API: RESULTADO INDETERMINADO para {contrato}.")
        return {"status": "Resultado Indeterminado", "erro": erro}

    def listar_cartoes_disponiveis(self):
        self.adicionar_log("Localizando cartões disponíveis na aba Carteira...")
        WebDriverWait(self.driver, self.TIMEOUT_PADRAO).until(
            lambda d: len(d.find_elements(
                By.XPATH,
                "//div[contains(@class,'payment-area')]//div[contains(@class,'cardWallet')]"
            )) > 0
        )
        time.sleep(1)
        cartoes = self.driver.find_elements(
            By.XPATH,
            "//div[contains(@class,'payment-area')]//div[contains(@class,'cardWallet')]"
        )
        cartoes_validos = []
        for i, cartao in enumerate(cartoes, start=1):
            try:
                self.driver.execute_script("arguments[0].scrollIntoView({block:'center'});", cartao)
                time.sleep(0.2)
                radio = cartao.find_element(
                    By.XPATH,
                    ".//input[@type='radio' and @formcontrolname='cardSelected']"
                )
                try:
                    texto = cartao.find_element(
                        By.XPATH,
                        ".//span[contains(normalize-space(),'Número do cartão')]"
                    ).text.strip()
                except Exception:
                    texto = f"Cartão {i}"
                cartoes_validos.append({
                    "elemento": cartao,
                    "radio": radio,
                    "texto": texto
                })
                self.adicionar_log(f"Cartão detectado {len(cartoes_validos)}: {texto}")
            except Exception as e:
                self.adicionar_log(f"Falha ao mapear cartão {i}: {e}")
        self.adicionar_log(f"Total de cartões detectados: {len(cartoes_validos)}")
        if not cartoes_validos:
            raise Exception("Nenhum cartão foi encontrado na aba Carteira.")
        return cartoes_validos

    def selecionar_cartao_por_indice(self, indice):
        cartoes = self.listar_cartoes_disponiveis()
        if indice >= len(cartoes):
            raise Exception(f"Índice de cartão inválido: {indice}")
        cartao = cartoes[indice]
        texto_cartao = cartao["texto"]
        radio = cartao["radio"]
        bloco = cartao["elemento"]
        self.driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", bloco)
        time.sleep(0.5)
        try:
            if not radio.is_selected():
                radio.click()
        except Exception:
            try:
                self.driver.execute_script("arguments[0].click();", radio)
            except Exception:
                self.driver.execute_script("arguments[0].click();", bloco)
        time.sleep(0.5)
        try:
            selecionado = radio.is_selected()
        except Exception:
            selecionado = False
        self.adicionar_log(f"Cartão selecionado: {texto_cartao} | selected={selecionado}")
        return texto_cartao

    def preencher_valor_pagamento_cartao(self, valor):
        valor_formatado = self.formatar_valor_pagamento(valor)
        self.adicionar_log(f"Preenchendo valor do pagamento no cartão: {valor_formatado}")
        self.preencher_input_valor(
            self.XPATH_CAMPO_VALOR_PAGAMENTO,
            valor_formatado,
            "valor do pagamento no cartão"
        )

    def selecionar_parcela_1x(self):
        self.adicionar_log("Selecionando parcelamento 1x...")
        self.clicar_seguro(By.XPATH, self.XPATH_LISTA_PAGAMENTOS, "abrir lista de parcelamento", timeout=self.TIMEOUT_PADRAO)
        time.sleep(0.8)
        self.clicar_seguro(By.XPATH, self.XPATH_PARCELAMENTO_1X, "parcelamento 1x", timeout=self.TIMEOUT_PADRAO)
        time.sleep(0.5)

    def clicar_efetuar_pagamento_cartao(self):
        self.adicionar_log("Clicando em Efetuar pagamento no cartão...")
        self.clicar_seguro(By.XPATH, self.XPATH_BOTAO_EFETUAR_PAGAMENTO, "Efetuar pagamento cartão", timeout=self.TIMEOUT_PADRAO)

    def popup_erro_apareceu(self, timeout=None):
        if timeout is None:
            timeout = self.TIMEOUT_CURTO
        try:
            self.esperar_visivel(By.XPATH, self.XPATH_POPUP_ERRO_FECHAR, timeout=timeout)
            return True
        except Exception:
            return False

    def fechar_popup_erro(self):
        self.adicionar_log("Erro de cobrança detectado. Clicando em Fechar...")
        self.clicar_seguro(By.XPATH, self.XPATH_POPUP_ERRO_FECHAR, "Fechar popup de erro", timeout=self.TIMEOUT_PADRAO)
        time.sleep(1)

    def houve_atualizacao_historico(self, historico_antes, timeout=15):
        fim = time.time() + timeout
        while time.time() < fim:
            historico_depois = self.obter_texto_historico_pagamento()
            if historico_depois and historico_depois != historico_antes:
                self.adicionar_log("Histórico do pagamento foi atualizado.")
                return True
            time.sleep(1)
        return False

    def data_hoje_pagamento(self):
        return datetime.now().strftime("%d/%m/%Y")

    def extrair_final_cartao(self, texto_cartao):
        texto = str(texto_cartao or "")
        match = re.search(r"\*+\s*(\d{4})", texto)
        if match:
            return match.group(1)
        digitos = re.findall(r"\d", texto)
        if len(digitos) >= 4:
            return "".join(digitos[-4:])
        return ""

    def texto_para_valor_historico(self, texto):
        texto = str(texto or "").replace("\xa0", " ")
        match = re.search(r"(\d{1,3}(?:\.\d{3})*,\d{2}|\d+,\d{2}|\d+\.\d{2})", texto)
        if not match:
            return None
        return self.converter_valor_monetario(match.group(1))

    def obter_linhas_historico_pagamento(self):
        try:
            historico = self.esperar_elemento(By.XPATH, self.XPATH_HISTORICO_PAGAMENTO, timeout=self.TIMEOUT_PADRAO)
            linhas = historico.find_elements(By.XPATH, ".//table/tbody/tr")
        except Exception:
            return []

        registros = []
        for linha in linhas:
            try:
                colunas = linha.find_elements(By.XPATH, "./td")
                if len(colunas) < 3:
                    continue
                registros.append({
                    "data": colunas[0].text.strip(),
                    "descricao": colunas[1].text.strip(),
                    "valor": self.texto_para_valor_historico(colunas[2].text.strip())
                })
            except Exception:
                continue
        return registros

    def historico_tem_cobranca_cartao(self, valor_pagamento, final_cartao, data_pagamento=None):
        if data_pagamento is None:
            data_pagamento = self.data_hoje_pagamento()
        valor_esperado = self.converter_valor_monetario(valor_pagamento)
        final_cartao = str(final_cartao or "").strip()
        if valor_esperado is None or not final_cartao:
            return False

        for registro in self.obter_linhas_historico_pagamento():
            mesma_data = registro["data"] == data_pagamento
            mesmo_valor = self.valores_iguais(registro["valor"], valor_esperado)
            mesmo_cartao = final_cartao in registro["descricao"]
            descricao_cartao = "*" in registro["descricao"] or "TEF" in registro["descricao"].upper()
            if mesma_data and mesmo_valor and mesmo_cartao and descricao_cartao:
                self.adicionar_log(
                    f"Cobrança confirmada no histórico: data {registro['data']} | "
                    f"cartão final {final_cartao} | valor {self.formatar_valor_pagamento(valor_esperado)}"
                )
                return True
        return False

    def concluir_fluxo_pos_pagamento_cartao(self):
        self.adicionar_log("Clicando em Concluir...")
        self.clicar_seguro(By.XPATH, self.XPATH_BOTAO_CONCLUIR, "Concluir", timeout=self.TIMEOUT_PADRAO)
        time.sleep(1)
        self.adicionar_log("Clicando em Atualizar contrato...")
        self.clicar_seguro(By.XPATH, self.XPATH_BOTAO_ATUALIZAR_CONTRATO, "Atualizar contrato", timeout=self.TIMEOUT_PADRAO)
        time.sleep(1)
        self.adicionar_log("Clicando em Fechar...")
        self.clicar_seguro(By.XPATH, self.XPATH_BOTAO_FECHAR_FINAL, "Fechar final", timeout=self.TIMEOUT_PADRAO)
        time.sleep(2)
        self.cobrancas_concluidas += 1
        self.adicionar_log(f"Cobrança concluída com sucesso. Total concluídas: {self.cobrancas_concluidas}")

    def validar_resultado_pagamento_cartao(self, valor_pagamento, final_cartao):
        if self.popup_erro_apareceu(timeout=self.TIMEOUT_CURTO):
            self.fechar_popup_erro()
            return "ERRO"

        fim = time.time() + 20
        while time.time() < fim:
            self.verificar_controle_execucao()
            if self.historico_tem_cobranca_cartao(valor_pagamento, final_cartao):
                return "SUCESSO"
            if self.popup_erro_apareceu(timeout=1):
                self.fechar_popup_erro()
                return "ERRO"
            time.sleep(1)
        return "INDEFINIDO"

    def tentar_cobranca_em_todos_os_cartoes(self, valor_pagamento):
        cartoes = self.listar_cartoes_disponiveis()
        for i in range(len(cartoes)):
            try:
                self.verificar_controle_execucao()
                self.adicionar_log(f"Tentando cobrança no cartão {i + 1}/{len(cartoes)}...")
                texto_cartao = self.selecionar_cartao_por_indice(i)
                final_cartao = self.extrair_final_cartao(texto_cartao)
                if not final_cartao:
                    raise RevisaoManualObrigatoria(f"Não foi possível identificar os 4 últimos dígitos do {texto_cartao}.")
                time.sleep(1)

                if self.historico_tem_cobranca_cartao(valor_pagamento, final_cartao):
                    self.adicionar_log(
                        f"Já existe cobrança de hoje no histórico para o cartão final {final_cartao}. "
                        "Contrato será considerado cobrado para evitar duplicidade."
                    )
                    self.cobrancas_concluidas += 1
                    return True

                if i == 0:
                    self.preencher_valor_pagamento_cartao(valor_pagamento)
                    time.sleep(0.5)
                    self.selecionar_parcela_1x()
                    time.sleep(0.5)
                else:
                    self.adicionar_log("Valor e parcelamento já preenchidos anteriormente. Selecionando apenas o próximo cartão.")
                self.clicar_efetuar_pagamento_cartao()
                resultado = self.validar_resultado_pagamento_cartao(valor_pagamento, final_cartao)
                if resultado == "SUCESSO":
                    self.adicionar_log(f"Pagamento aprovado no {texto_cartao}.")
                    self.concluir_fluxo_pos_pagamento_cartao()
                    return True
                if resultado == "ERRO":
                    self.adicionar_log(f"Pagamento recusado no {texto_cartao}. Tentando próximo cartão...")
                    continue
                raise RevisaoManualObrigatoria(
                    f"Resultado indefinido no {texto_cartao}. Verifique manualmente antes de tentar outro cartão."
                )
            except RevisaoManualObrigatoria:
                raise
            except Exception as e:
                self.adicionar_log(f"Falha no cartão {i + 1}: {str(e)}")
        self.adicionar_log("Nenhum cartão conseguiu realizar a cobrança.")
        return False

    # =========================
    # FLUXO DE LINK
    # =========================
    def ir_para_dados_cliente(self):
        self.adicionar_log("Indo para a aba Dados do cliente...")
        self.clicar_seguro(By.XPATH, self.XPATH_ABA_DADOS_CLIENTE, "aba Dados do cliente", timeout=self.TIMEOUT_PADRAO)
        self.esperar_visivel(By.XPATH, self.XPATH_INPUT_EMAIL_CLIENTE, timeout=self.TIMEOUT_PADRAO)
        return True

    def capturar_email_cliente(self):
        self.adicionar_log("Capturando e-mail do cliente...")
        try:
            self.esperar_visivel(By.CSS_SELECTOR, self.CSS_INPUT_EMAIL_CLIENTE, timeout=self.TIMEOUT_CURTO)
            email = self.obter_valor_input(By.CSS_SELECTOR, self.CSS_INPUT_EMAIL_CLIENTE, "E-mail do cliente", timeout=self.TIMEOUT_CURTO)
        except Exception:
            email = self.obter_valor_input(By.XPATH, self.XPATH_INPUT_EMAIL_CLIENTE, "E-mail do cliente", timeout=self.TIMEOUT_PADRAO)
        email = (email or "").strip()
        if email:
            self.adicionar_log(f"E-mail do cliente coletado: {email}")
        else:
            self.adicionar_log("Campo de e-mail do cliente localizado, mas sem valor preenchido.")
        return email

    def coletar_email_cliente_na_edicao(self):
        try:
            return self.capturar_email_cliente()
        except Exception as erro_css:
            self.adicionar_log(f"Coleta direta do e-mail falhou. Tentando aba Dados do cliente: {erro_css}")
        self.ir_para_dados_cliente()
        return self.capturar_email_cliente()

    def voltar_para_pagamentos_pela_aba(self):
        self.adicionar_log("Voltando para a aba Pagamentos...")
        return self.ir_para_pagamentos()

    def clicar_link(self):
        self.adicionar_log("Clicando em Link...")
        self.clicar_seguro(By.XPATH, self.XPATH_BOTAO_LINK, "botão Link", timeout=self.TIMEOUT_PADRAO)
        return True

    def preencher_valor_link(self, valor):
        valor_formatado = self.formatar_valor_pagamento(valor)
        self.adicionar_log(f"Preenchendo valor do link: {valor_formatado}")
        self.preencher_input_valor(
            self.XPATH_CAMPO_VALOR_LINK,
            valor_formatado,
            "valor do link"
        )

    def selecionar_modalidade_a_vencer(self):
        self.adicionar_log("Selecionando modalidade À Vencer...")
        self.clicar_seguro(By.XPATH, self.XPATH_MODALIDADE_A_VENCER, "modalidade À Vencer", timeout=self.TIMEOUT_PADRAO)

    def clicar_efetuar_pagamento_link(self):
        self.adicionar_log("Clicando em Efetuar pagamento do link...")
        self.clicar_seguro(By.XPATH, self.XPATH_BOTAO_EFETUAR_PAGAMENTO_LINK, "Efetuar pagamento link", timeout=self.TIMEOUT_PADRAO)

    def copiar_link_gerado(self, tentativas=3):
        try:
            self.adicionar_log("Tentando ler link diretamente no modal...")
            link_modal = self.obter_valor_input(
                By.XPATH,
                self.XPATH_INPUT_LINK_GERADO,
                "link gerado no modal",
                timeout=self.TIMEOUT_PADRAO,
            )
            link_modal = (link_modal or "").strip()
            if link_modal.lower().startswith("http"):
                self.adicionar_log(f"Link valido lido diretamente no modal: {link_modal}")
                return link_modal
            self.adicionar_log("Campo do link no modal localizado, mas sem link valido.")
        except Exception as erro:
            self.adicionar_log(f"Nao foi possivel ler o link direto no modal: {erro}")

        for tentativa in range(1, tentativas + 1):
            self.adicionar_log(f"Tentando copiar link... {tentativa}/{tentativas}")
            antes = self.tentar_ler_clipboard()
            self.clicar_seguro(By.XPATH, self.XPATH_BOTAO_COPIAR_LINK, "Copiar link", timeout=self.TIMEOUT_PADRAO)
            time.sleep(1)
            depois = self.tentar_ler_clipboard()
            if depois and depois != antes and depois.lower().startswith("http"):
                self.adicionar_log(f"Link válido capturado: {depois}")
                return depois.strip()
            self.adicionar_log("Clipboard não mudou ou link inválido.")
        raise Exception("Não foi possível capturar o link corretamente.")

    def gerar_link_de_pagamento(self, valor_pagamento):
        self.clicar_link()
        time.sleep(0.5)
        self.preencher_valor_link(valor_pagamento)
        time.sleep(0.5)
        self.selecionar_modalidade_a_vencer()
        time.sleep(0.5)
        self.clicar_efetuar_pagamento_link()
        time.sleep(1)
        link = self.copiar_link_gerado()
        self.links_gerados += 1
        self.adicionar_log(f"Link de pagamento gerado com sucesso. Total de links gerados: {self.links_gerados}")
        return link

    def executar_fluxo_link(self, valor_pagamento, email_cliente=None):
        email = (email_cliente or "").strip()
        if email:
            self.adicionar_log("Usando e-mail jÃ¡ coletado na abertura da ediÃ§Ã£o.")
        else:
            self.ir_para_dados_cliente()
            email = self.capturar_email_cliente()
            self.voltar_para_pagamentos_pela_aba()
        link = self.gerar_link_de_pagamento(valor_pagamento)
        return {
            "email": email,
            "link": link
        }

    # =========================
    # OUTLOOK / E-MAIL
    # =========================
    def montar_corpo_email_link(self, nome_cliente, valor_pagamento, link_pagamento, descricao_cobranca):
        nome_cliente = (nome_cliente or "").strip()
        valor_formatado = self.formatar_valor_pagamento(valor_pagamento)
        link_pagamento = (link_pagamento or "").strip()
        descricao_cobranca = (descricao_cobranca or "MENSALIDADE").strip().upper()

        corpo = f"""{nome_cliente}
 
Sou atendente do setor de Cobrança de Locações da FOCO Aluguel de Carros e estarei conduzindo o seu atendimento a partir deste momento.

Segue informações sobre o pagamento da sua {descricao_cobranca}. Tentamos realizar a cobrança no seu cartão cadastrado e não foi autorizado. Abaixo segue link para pagamento:

💵  Valor: R$ {valor_formatado}

Link de pagamento : {link_pagamento}
 
PRAZO DE 6H.

-> * O não pagamento acarretará em inclusão de juros e/ou busca/apreensão

Formas de pagamento disponíveis: 

💳 Cartão de crédito em até 6x sem juros, débito ou PIX

Agradecemos sua atenção e compreensão.

Atenciosamente,

FOCO ALUGUEL DE CARROS
Checkout - Foco Aluguel de Carros"""
        return corpo

    def montar_mensagem_whatsapp_link(self, nome_cliente, valor_pagamento, link_pagamento, descricao_cobranca):
        return self.montar_corpo_email_link(
            nome_cliente=nome_cliente,
            valor_pagamento=valor_pagamento,
            link_pagamento=link_pagamento,
            descricao_cobranca=descricao_cobranca
        )

    def whatsapp_esta_autenticado(self):
        if self.whatsapp_driver is None:
            return False
        seletores = [
            (By.ID, "pane-side"),
            (By.ID, "side"),
            (By.XPATH, "//div[@role='grid']"),
            (By.XPATH, "//div[@contenteditable='true' and @data-tab]")
        ]
        for by, locator in seletores:
            if self.whatsapp_driver.find_elements(by, locator):
                return True
        return False

    def aguardar_autenticacao_whatsapp(self, timeout=300):
        self.criar_driver_whatsapp_se_necessario()
        self.whatsapp_driver.get(self.URL_WHATSAPP_WEB)
        self.adicionar_log_whatsapp("WhatsApp Web aberto. Aguarde a autenticação da sessão.")
        limite = time.time() + timeout
        ultimo_log = 0
        while time.time() < limite:
            self.verificar_controle_execucao_whatsapp()
            if self.whatsapp_esta_autenticado():
                self.adicionar_log_whatsapp("Sessão do WhatsApp autenticada com sucesso.")
                return
            if time.time() - ultimo_log >= 15:
                restante = int(limite - time.time())
                self.adicionar_log_whatsapp(f"Aguardando autenticação do WhatsApp Web... tempo restante: {restante}s")
                ultimo_log = time.time()
            time.sleep(2)
        raise Exception("Não foi possível autenticar o WhatsApp Web dentro do tempo limite.")

    def aguardar_campo_mensagem_whatsapp(self, timeout=45):
        return WebDriverWait(self.whatsapp_driver, timeout).until(
            EC.presence_of_element_located((By.XPATH, "//footer//div[@contenteditable='true']"))
        )

    def validar_erro_whatsapp(self):
        textos_erro = [
            "número de telefone compartilhado por url é inválido",
            "phone number shared via url is invalid",
            "não foi possível encontrar o número de telefone"
        ]
        texto_pagina = self.whatsapp_driver.page_source.lower()
        return any(texto in texto_pagina for texto in textos_erro)

    def enviar_mensagem_whatsapp(self, telefone, mensagem):
        url_envio = f"{self.URL_WHATSAPP_WEB}send?phone={telefone}&text={quote(mensagem)}"
        self.whatsapp_driver.get(url_envio)
        time.sleep(3)
        if self.validar_erro_whatsapp():
            raise Exception("Número inválido ou não encontrado no WhatsApp.")
        campo = self.aguardar_campo_mensagem_whatsapp()
        campo.send_keys(Keys.ENTER)
        time.sleep(2)

    def iterar_itens_outlook(self, items):
        try:
            count = int(items.Count)
            for index in range(1, count + 1):
                yield items.Item(index)
            return
        except Exception:
            pass
        try:
            for item in items:
                yield item
        except Exception:
            return

    def item_outlook_contem_email(self, item, email):
        email_norm = str(email or "").strip().casefold()
        if not email_norm:
            return False
        for attr in ("To", "CC", "BCC"):
            try:
                texto = str(getattr(item, attr, "") or "").casefold()
            except Exception:
                texto = ""
            if email_norm in texto:
                return True

        try:
            recipients = getattr(item, "Recipients", None)
            if recipients is None:
                return False
            for recipient in self.iterar_itens_outlook(recipients):
                address = str(getattr(recipient, "Address", "") or "").casefold()
                name = str(getattr(recipient, "Name", "") or "").casefold()
                if email_norm in {address, name} or email_norm in address:
                    return True
        except Exception:
            return False
        return False

    def item_outlook_corresponde_email(self, item, assunto, destinatario, cc=None):
        try:
            item_subject = str(getattr(item, "Subject", "") or "").strip()
        except Exception:
            item_subject = ""
        if item_subject != str(assunto or "").strip():
            return False

        if not self.item_outlook_contem_email(item, destinatario):
            return False
        if cc and not self.item_outlook_contem_email(item, cc):
            return False
        return True

    def pasta_outlook_tem_email(self, namespace, folder_id, assunto, destinatario, cc=None):
        folder = namespace.GetDefaultFolder(folder_id)
        items = getattr(folder, "Items", [])
        for item in self.iterar_itens_outlook(items):
            if self.item_outlook_corresponde_email(item, assunto, destinatario, cc=cc):
                return True
        return False

    def caixa_saida_tem_email(self, namespace, assunto, destinatario, cc=None):
        return self.pasta_outlook_tem_email(namespace, self.OUTLOOK_FOLDER_OUTBOX, assunto, destinatario, cc=cc)

    def itens_enviados_tem_email(self, namespace, assunto, destinatario, cc=None):
        return self.pasta_outlook_tem_email(namespace, self.OUTLOOK_FOLDER_SENT, assunto, destinatario, cc=cc)

    def aguardar_saida_caixa_outlook(self, namespace, assunto, destinatario, cc=None):
        try:
            namespace.SendAndReceive(False)
        except Exception as erro:
            self.adicionar_log(f"Outlook: nao foi possivel forcar Enviar/Receber: {erro}")

        limite = time.time() + max(int(self.OUTLOOK_SEND_CONFIRM_TIMEOUT_SECONDS), 1)
        intervalo = max(int(self.OUTLOOK_SEND_CONFIRM_POLL_SECONDS), 1)
        saiu_da_caixa = False
        while time.time() < limite:
            if self.caixa_saida_tem_email(namespace, assunto, destinatario, cc=cc):
                time.sleep(intervalo)
            else:
                if not saiu_da_caixa:
                    self.adicionar_log("Outlook: mensagem saiu da Caixa de Saida.")
                    saiu_da_caixa = True
                if self.itens_enviados_tem_email(namespace, assunto, destinatario, cc=cc):
                    self.adicionar_log("Outlook: mensagem localizada em Itens Enviados.")
                    return "confirmado_em_itens_enviados"
                time.sleep(intervalo)
                self.adicionar_log("Outlook: aguardando mensagem aparecer em Itens Enviados...")
            try:
                namespace.SendAndReceive(False)
            except Exception:
                pass

        if saiu_da_caixa:
            self.adicionar_log(
                "Outlook: a mensagem saiu da Caixa de Saida, mas nao apareceu em Itens Enviados da pasta monitorada."
            )
            return "despachado_sem_confirmacao_enviados"

        raise Exception(
            "Outlook manteve o e-mail na Caixa de Saida/Na fila. "
            "Verifique se o Outlook esta online, se a conta de envio esta conectada e execute Enviar/Receber."
        )

    def enviar_email_outlook(self, destinatario, assunto, corpo, cc=None, bcc=None):
        destinatario = (destinatario or "").strip()
        assunto = (assunto or "").strip()
        corpo = (corpo or "").strip()
        if not destinatario:
            raise Exception("Destinatário do e-mail está vazio.")
        if not re.match(r"^[^@\s]+@[^@\s]+\.[^@\s]+$", destinatario):
            raise Exception(f"E-mail do cliente inválido: {destinatario}")
        if cc:
            cc = cc.strip()
            if not re.match(r"^[^@\s]+@[^@\s]+\.[^@\s]+$", cc):
                raise Exception(f"E-mail em cópia inválido: {cc}")
        def log_etapa(mensagem, inicio):
            agora = time.perf_counter()
            self.adicionar_log(f"Outlook: {mensagem} ({agora - inicio:.1f}s)")
            return agora

        self.adicionar_log(f"Preparando envio de e-mail para: {destinatario}")
        etapa = time.perf_counter()
        pythoncom.CoInitialize()
        try:
            outlook = win32.Dispatch("Outlook.Application")
            namespace = outlook.GetNamespace("MAPI")
            etapa = log_etapa("aplicacao conectada", etapa)
            mail = outlook.CreateItem(0)
            try:
                conta_envio = self.obter_conta_outlook(outlook, self.EMAIL_REMETENTE_CORPORATIVO)
                self.forcar_conta_envio_outlook(mail, conta_envio)
            except Exception as erro_conta:
                self.adicionar_log(
                    f"Conta {self.EMAIL_REMETENTE_CORPORATIVO} nao encontrada como conta direta no Outlook. "
                    f"Tentando enviar em nome dela. Detalhe: {erro_conta}"
                )
                mail.SentOnBehalfOfName = self.EMAIL_REMETENTE_CORPORATIVO
            etapa = log_etapa("mensagem e conta preparadas", etapa)
            mail.To = destinatario
            mail.Subject = assunto
            mail.Body = corpo
            if cc:
                mail.CC = cc
            if bcc:
                mail.BCC = bcc
            self.adicionar_log(f"Outlook: destinatario={destinatario}; copia={cc or 'sem copia'}")
            etapa = log_etapa("corpo e destinatarios preenchidos", etapa)
            mail.Save()
            etapa = log_etapa("mensagem salva", etapa)
            mail.Send()
            etapa = log_etapa("comando Send concluido", etapa)
            self.adicionar_log("Outlook: verificacao pos-envio desativada para este robo.")
            self.adicionar_log(f"E-mail enviado com sucesso para: {destinatario} pela conta {self.EMAIL_REMETENTE_CORPORATIVO}")
            return "enviado"
        finally:
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass

    def forcar_conta_envio_outlook(self, mail, conta_envio):
        mail.SendUsingAccount = conta_envio
        mail._oleobj_.Invoke(*(64209, 0, 8, 0, conta_envio))
        try:
            smtp = str(conta_envio.SmtpAddress or "").strip()
        except Exception:
            smtp = self.EMAIL_REMETENTE_CORPORATIVO
        self.adicionar_log(f"Remetente forçado no Outlook: {smtp}")

    def obter_conta_outlook(self, outlook, email_remetente):
        email_remetente = (email_remetente or "").strip().lower()
        namespace = outlook.GetNamespace("MAPI")
        contas_disponiveis = []

        for conta in namespace.Accounts:
            smtp = ""
            try:
                smtp = str(conta.SmtpAddress or "").strip()
            except Exception:
                smtp = ""
            nome = ""
            try:
                nome = str(conta.DisplayName or "").strip()
            except Exception:
                nome = ""

            if smtp:
                contas_disponiveis.append(smtp)
            elif nome:
                contas_disponiveis.append(nome)

            if smtp.lower() == email_remetente:
                self.adicionar_log(f"Conta de envio selecionada no Outlook: {smtp}")
                return conta

        raise Exception(
            f"A conta corporativa {email_remetente} não foi encontrada no Outlook. "
            f"Contas disponíveis: {', '.join(contas_disponiveis) or 'nenhuma'}"
        )

    def enviar_email_link_pagamento(self, email_cliente, nome_cliente, valor_pagamento, link_pagamento):
        if not email_cliente:
            raise Exception("Cliente sem e-mail cadastrado.")
        if not link_pagamento:
            raise Exception("Link de pagamento não foi capturado.")
        assunto = self.ASSUNTO_EMAIL_LINK
        descricao_cobranca = self.obter_descricao_modalidade_cobranca()
        corpo = self.montar_corpo_email_link(
            nome_cliente=nome_cliente,
            valor_pagamento=valor_pagamento,
            link_pagamento=link_pagamento,
            descricao_cobranca=descricao_cobranca
        )
        return self.enviar_email_outlook(
            destinatario=email_cliente,
            assunto=assunto,
            corpo=corpo,
            cc=self.entry_email_copia.get().strip()
        )

    # =========================
    # PROCESSAMENTO
    # =========================
    def processar_contrato_com_cobranca(
        self, numero_contrato, valor_pagamento, nome_cliente="", telefone_cliente=""
    ):
        self.verificar_controle_execucao()
        contexto_api = self._consultar_contexto_contrato_api(
            numero_contrato,
            nome_fallback=nome_cliente,
            telefone_fallback=telefone_cliente,
        )
        self._validar_status_contrato_api(numero_contrato, contexto_api.get("status"))
        email_cliente = str(contexto_api.get("email") or "").strip()

        sucesso_cartao = self.tentar_cobranca_wallet_api(
            numero_contrato,
            valor_pagamento,
            contexto_api=contexto_api,
        )

        if sucesso_cartao:
            return {
                "tipo": "cartao",
                "email": email_cliente,
                "telefone": str(contexto_api.get("telefone") or telefone_cliente or "").strip(),
            }

        self.adicionar_log("Pay by Link API: iniciando fluxo alternativo por link de pagamento.")
        link = self._criar_link_pagamento_api(numero_contrato, valor_pagamento, contexto_api)
        self.adicionar_log(
            "Relatório de cobrança: link registrado para envio no módulo de WhatsApp do robô."
        )
        return {
            "tipo": "link",
            "email": email_cliente,
            "telefone": str(contexto_api.get("telefone") or telefone_cliente or "").strip(),
            "link": link,
            "status_whatsapp": "Pendente envio no módulo WhatsApp",
            "erro_whatsapp": "",
        }

    def processar_item_com_isolamento(
        self, numero_contrato, valor_pagamento, nome_cliente="", telefone_cliente=""
    ):
        if self._checkpoint_api_ja_cobrado(numero_contrato, valor_pagamento):
            self.adicionar_log(
                f"Wallet API: {numero_contrato} já possui cobrança aprovada no checkpoint; "
                "reprocessamento financeiro bloqueado."
            )
            return {
                "tipo": "cartao",
                "nome": nome_cliente,
                "telefone": telefone_cliente,
                "tentativas": 1,
            }

        for tentativa in range(1, self.MAX_TENTATIVAS_ITEM + 1):
            try:
                self.verificar_controle_execucao()
                self.adicionar_log(f"Processando contrato {numero_contrato} - tentativa {tentativa}/{self.MAX_TENTATIVAS_ITEM}")
                resultado = self.processar_contrato_com_cobranca(
                    numero_contrato,
                    valor_pagamento,
                    nome_cliente=nome_cliente,
                    telefone_cliente=telefone_cliente,
                )
                resultado["tentativas"] = tentativa
                return resultado
            except RevisaoManualObrigatoria:
                raise
            except ExecucaoInterrompida:
                raise
            except Exception as e:
                self.adicionar_log(f"Falha no contrato {numero_contrato} na tentativa {tentativa}: {e}")
                if self._checkpoint_api_ja_cobrado(numero_contrato, valor_pagamento):
                    self.adicionar_log(
                        f"Wallet API: contrato {numero_contrato} foi cobrado com sucesso no cartão antes da falha; "
                        "nenhuma nova tentativa financeira será feita."
                    )
                    return {
                        "tipo": "cartao",
                        "nome": nome_cliente,
                        "telefone": telefone_cliente,
                        "tentativas": tentativa,
                    }
                if tentativa < self.MAX_TENTATIVAS_ITEM:
                    self.adicionar_log("Renovando o contexto da API antes da proxima tentativa tecnica.")
                    continue
                raise

    # =========================
    # EXECUÇÃO
    # =========================
    def iniciar_robo(self):
        if not self.validar_campos():
            return
        self.pausado = False
        self.parar_solicitado = False
        self.contrato_em_andamento = ""
        self.btn_iniciar.configure(state="disabled")
        self.btn_pausar.configure(state="normal", text="Pausar")
        self.btn_parar.configure(state="normal")
        self.adicionar_log("Iniciando robô...")
        thread = threading.Thread(target=self.executar_robo, daemon=True)
        thread.start()

    def executar_robo(self):
        try:
            pythoncom.CoInitialize()

            # validação remota e ping logo na abertura
            self.registrar_abertura()
            if not self.verificar_chave():
                self.adicionar_log("Robô bloqueado por validação remota.")
                messagebox.showerror("Bloqueado", "Este robô está temporariamente desativado.")
                return

            self.cobrancas_concluidas = 0
            self.links_gerados = 0
            self.total_cartao_sucesso = 0
            self.total_email_sucesso = 0
            self.total_whatsapp_sucesso = 0
            self.total_erros_execucao = 0
            self.atualizar_resumo_execucao()

            usuario = self.entry_usuario.get().strip()
            self.atualizar_progresso(0, self.total_aptos, "Autenticando na API")
            self.adicionar_log(f"Usuário informado: {usuario}")
            self.adicionar_log("Fluxo principal configurado para API; o Chrome nao sera aberto.")

            self._last_expired_coral_token = self.coral_api_token
            self.coral_api_token = ""
            self._login_coral_api(force=True)
            self.criar_relatorio()

            for i, linha in enumerate(self.df_aptos, start=1):
                self.verificar_controle_execucao()
                contrato = str(linha.get("Contratos", "")).strip()
                self.contrato_em_andamento = contrato
                nome = str(linha.get("Nome", "")).strip()
                valor_cobrar = linha.get("R$ a Cobrar", "")
                mensalidade = linha.get("Mensalidade", "")
                vencimento = str(linha.get("Vencimento", "")).strip()
                telefone = "" if self.valor_vazio(linha.get("Telefone")) else str(linha.get("Telefone")).strip()

                valor_cobrar_log = self.formatar_valor_pagamento(valor_cobrar)
                mensalidade_log = self.formatar_valor_pagamento(mensalidade)

                self.atualizar_progresso(i, self.total_aptos, f"Processando contrato {contrato}")
                self.adicionar_log(
                    f"[{i}/{self.total_aptos}] Contrato: {contrato} | "
                    f"Cliente: {nome} | "
                    f"Mensalidade: {mensalidade_log} | "
                    f"R$ a Cobrar: {valor_cobrar_log} | "
                    f"Vencimento: {vencimento}"
                )

                tipo = ""
                status_cobranca = ""
                link = ""
                email_cliente = ""
                status_email = "Não Aplicável"
                status_whatsapp = "Não Aplicável"
                status_final = ""
                erro_msg = ""
                tentativas_item = 0

                try:
                    resultado = self.processar_item_com_isolamento(
                        contrato,
                        valor_cobrar,
                        nome_cliente=nome,
                        telefone_cliente=telefone,
                    )
                    tentativas_item = resultado.get("tentativas", 1)
                    if not telefone and resultado.get("telefone"):
                        telefone = str(resultado.get("telefone")).strip()

                    if resultado.get("tipo") == "cartao":
                        tipo = "Cartão"
                        status_cobranca = "Sucesso"
                        status_final = "Cobrado com Cartão"
                        email_cliente = resultado.get("email", "").strip()
                        self.total_cartao_sucesso += 1
                        self.atualizar_resumo_execucao()
                        self.adicionar_log(f"Contrato {contrato} cobrado com sucesso no cartão e salvo no Coral.")
                    else:
                        tipo = "Link"
                        status_cobranca = "Sucesso (Link gerado)"
                        email_cliente = resultado.get("email", "").strip()
                        link = resultado.get("link", "").strip()
                        status_whatsapp = resultado.get("status_whatsapp", "Pendente envio no módulo WhatsApp")
                        erro_whatsapp = resultado.get("erro_whatsapp", "").strip()
                        if erro_whatsapp:
                            erro_msg = f"Erro WhatsApp: {erro_whatsapp}"

                        self.adicionar_log(
                            f"Contrato {contrato} gerou link de pagamento via API: {link} | "
                            f"E-mail capturado: {email_cliente}"
                        )

                        try:
                            self.enviar_email_link_pagamento(
                                email_cliente=email_cliente,
                                nome_cliente=nome,
                                valor_pagamento=valor_cobrar,
                                link_pagamento=link
                            )
                            status_email = "Enviado com Sucesso"
                            self.adicionar_log(f"Link enviado por e-mail com sucesso para o contrato {contrato}.")
                            self.total_email_sucesso += 1
                        except Exception as erro_email:
                            status_email = "Erro no Envio"
                            erro_email_texto = f"Erro email: {str(erro_email)}"
                            erro_msg = f"{erro_msg} | {erro_email_texto}" if erro_msg else erro_email_texto
                            self.adicionar_log(f"Falha ao enviar e-mail do contrato {contrato}: {str(erro_email)}")

                        whatsapp_enviado = status_whatsapp == "Enviado com Sucesso"
                        email_enviado = status_email == "Enviado com Sucesso"
                        if whatsapp_enviado:
                            self.total_whatsapp_sucesso += 1
                        if whatsapp_enviado and email_enviado:
                            status_final = "Link Enviado por E-mail e WhatsApp"
                        elif email_enviado:
                            status_final = "Link Gerado e Enviado"
                        else:
                            status_final = "Link Gerado (E-mail falhou)"
                        if whatsapp_enviado or email_enviado:
                            self.cobrancas_concluidas += 1
                        self.atualizar_resumo_execucao()

                except RevisaoManualObrigatoria as e:
                    tentativas_item = max(tentativas_item, 1)
                    tipo = "Revisão Manual"
                    status_cobranca = "Indefinido"
                    status_final = "Revisar Manualmente"
                    erro_msg = str(e)
                    self.adicionar_log(f"REVISÃO MANUAL no contrato {contrato}: {str(e)}")

                except ExecucaoInterrompida as e:
                    tentativas_item = max(tentativas_item, 1)
                    tipo = "Interrompido"
                    status_cobranca = "Interrompido"
                    status_final = "Execução Interrompida"
                    erro_msg = str(e)
                    self.adicionar_log(str(e))
                    self.parar_solicitado = True

                except Exception as e:
                    tentativas_item = self.MAX_TENTATIVAS_ITEM
                    tipo = "Erro"
                    status_cobranca = "Falha na Cobrança"
                    status_final = "Falha na Cobrança"
                    erro_msg = str(e)
                    self.total_erros_execucao += 1
                    self.atualizar_resumo_execucao()
                    self.adicionar_log(f"ERRO definitivo no contrato {contrato}: {str(e)}")

                finally:
                    descricao_cobranca = self.obter_descricao_modalidade_cobranca()
                    dados_relatorio = {
                        "Contrato": contrato,
                        "Nome": nome,
                        "Telefone": telefone,
                        "Valor a Cobrar": str(valor_cobrar),
                        "Descricao Cobranca": descricao_cobranca,
                        "Tipo": tipo,
                        "Status Cobranca": status_cobranca,
                        "Tentativas": tentativas_item,
                        "Link": link,
                        "Email Cliente": email_cliente,
                        "Status Email": status_email,
                        "Status WhatsApp": status_whatsapp,
                        "Status Final": status_final,
                        "Data/Hora": time.strftime("%d/%m/%Y %H:%M:%S"),
                        "Erro": erro_msg
                    }
                    self.atualizar_relatorio(dados_relatorio)

                if self.parar_solicitado:
                    break

            self.atualizar_progresso(self.total_aptos, self.total_aptos, "Finalizado")
            self.adicionar_log(
                f"Execução finalizada. Cobranças concluídas: {self.cobrancas_concluidas} | "
                f"Links gerados: {self.links_gerados}"
            )
            self.adicionar_log(f"📊 Relatório salvo em: {self.report_path}")

            messagebox.showinfo(
                "Concluído",
                f"Processamento finalizado.\n\n"
                f"Cobranças concluídas: {self.cobrancas_concluidas}\n"
                f"Links gerados: {self.links_gerados}\n\n"
                f"Relatório salvo em:\n{self.report_path}"
            )

        except ExecucaoInterrompida as e:
            self.adicionar_log(str(e))
            messagebox.showinfo("Interrompido", "Execução interrompida pelo usuário.")

        except Exception as e:
            self.adicionar_log(f"ERRO GERAL: {str(e)}")
            messagebox.showerror("Erro", f"Ocorreu um erro:\n\n{str(e)}")

        finally:
            if self.driver is not None:
                self.fechar_driver()
                self.adicionar_log("Navegador encerrado.")
            self.btn_iniciar.configure(state="normal")
            self.btn_pausar.configure(state="disabled", text="Pausar")
            self.btn_parar.configure(state="disabled")
            self.pausado = False
            self.parar_solicitado = False
            self.contrato_em_andamento = ""
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass

    def validar_campos_whatsapp(self):
        if not self.whatsapp_report_input_path:
            messagebox.showwarning("Atenção", "Selecione o relatório da cobrança.")
            return False
        if self.whatsapp_total_aptos <= 0:
            messagebox.showwarning("Atenção", "Não há contratos aptos para envio no WhatsApp.")
            return False
        return True

    def iniciar_robo_whatsapp(self):
        if not self.validar_campos_whatsapp():
            return
        self.whatsapp_pausado = False
        self.whatsapp_parar_solicitado = False
        self.whatsapp_item_em_andamento = ""
        self.btn_iniciar_whatsapp.configure(state="disabled")
        self.btn_pausar_whatsapp.configure(state="normal", text="Pausar")
        self.btn_parar_whatsapp.configure(state="normal")
        self.adicionar_log_whatsapp("Iniciando automação de WhatsApp...")
        thread = threading.Thread(target=self.executar_robo_whatsapp, daemon=True)
        thread.start()

    def executar_robo_whatsapp(self):
        try:
            self.whatsapp_enviados = 0
            self.atualizar_progresso_whatsapp(0, self.whatsapp_total_aptos, "Abrindo WhatsApp Web")
            self.criar_relatorio_whatsapp()
            self.aguardar_autenticacao_whatsapp()

            for i, linha in enumerate(self.whatsapp_df_aptos, start=1):
                self.verificar_controle_execucao_whatsapp()
                contrato = str(linha.get("Contrato", "")).strip()
                nome = str(linha.get("Nome", "")).strip()
                telefone = str(linha.get("Telefone", "")).strip()
                telefone_envio = str(linha.get("Telefone_whatsapp", "")).strip()
                valor_cobrar = linha.get("Valor a Cobrar", "")
                link = str(linha.get("Link", "")).strip()
                descricao_cobranca = (
                    str(linha.get("Descricao Cobranca", "")).strip().upper() or self.obter_descricao_modalidade_cobranca()
                )

                self.whatsapp_item_em_andamento = contrato
                self.atualizar_progresso_whatsapp(i, self.whatsapp_total_aptos, f"Enviando contrato {contrato}")
                self.adicionar_log_whatsapp(
                    f"[{i}/{self.whatsapp_total_aptos}] Contrato: {contrato} | Cliente: {nome} | Telefone: {telefone_envio}"
                )

                status_whatsapp = ""
                status_final = ""
                erro_msg = ""

                try:
                    mensagem = self.montar_mensagem_whatsapp_link(
                        nome_cliente=nome,
                        valor_pagamento=valor_cobrar,
                        link_pagamento=link,
                        descricao_cobranca=descricao_cobranca
                    )
                    self.enviar_mensagem_whatsapp(telefone_envio, mensagem)
                    self.whatsapp_enviados += 1
                    status_whatsapp = "Enviado com Sucesso"
                    status_final = "Mensagem Enviada"
                    self.adicionar_log_whatsapp(f"Mensagem enviada com sucesso para o contrato {contrato}.")
                except ExecucaoInterrompida:
                    raise
                except Exception as e:
                    status_whatsapp = "Erro no Envio"
                    status_final = "Falha no Envio"
                    erro_msg = str(e)
                    self.adicionar_log_whatsapp(f"Falha ao enviar mensagem do contrato {contrato}: {str(e)}")
                finally:
                    self.atualizar_relatorio_whatsapp({
                        "Contrato": contrato,
                        "Nome": nome,
                        "Telefone": telefone,
                        "Valor a Cobrar": str(valor_cobrar),
                        "Descricao Cobranca": descricao_cobranca,
                        "Link": link,
                        "Status WhatsApp": status_whatsapp,
                        "Status Final": status_final,
                        "Data/Hora": time.strftime("%d/%m/%Y %H:%M:%S"),
                        "Erro": erro_msg
                    })

                if self.whatsapp_parar_solicitado:
                    break

            self.atualizar_progresso_whatsapp(self.whatsapp_total_aptos, self.whatsapp_total_aptos, "Finalizado")
            self.adicionar_log_whatsapp(
                f"Envio finalizado. Mensagens enviadas: {self.whatsapp_enviados} | "
                f"Relatório salvo em: {self.whatsapp_report_output_path}"
            )
            messagebox.showinfo(
                "Concluído",
                f"Envio no WhatsApp finalizado.\n\n"
                f"Mensagens enviadas: {self.whatsapp_enviados}\n\n"
                f"Relatório salvo em:\n{self.whatsapp_report_output_path}"
            )
        except ExecucaoInterrompida as e:
            self.adicionar_log_whatsapp(str(e))
            messagebox.showinfo("Interrompido", "Envio no WhatsApp interrompido pelo usuário.")
        except Exception as e:
            self.adicionar_log_whatsapp(f"ERRO GERAL WHATSAPP: {str(e)}")
            messagebox.showerror("Erro", f"Ocorreu um erro no WhatsApp:\n\n{str(e)}")
        finally:
            self.fechar_driver_whatsapp()
            self.adicionar_log_whatsapp("Navegador do WhatsApp encerrado.")
            self.btn_iniciar_whatsapp.configure(state="normal")
            self.btn_pausar_whatsapp.configure(state="disabled", text="Pausar")
            self.btn_parar_whatsapp.configure(state="disabled")
            self.whatsapp_pausado = False
            self.whatsapp_parar_solicitado = False
            self.whatsapp_item_em_andamento = ""


if __name__ == "__main__":
    root = tk.Tk()
    app = RoboCobrancaMensalApp(root)
    root.mainloop()
