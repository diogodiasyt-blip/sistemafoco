import tkinter as tk
from tkinter import ttk, filedialog, scrolledtext, messagebox
import customtkinter as ctk
import requests
import getpass
from datetime import datetime
import pandas as pd
import os
import socket
import subprocess
import sys
import tempfile
import threading
import time
import copy
import unicodedata
import json
import re
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path
from urllib.parse import quote
try:
    import keyring
except Exception:
    keyring = None

# ====================== SELENIUM ======================
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.chrome.options import Options
from selenium.common.exceptions import (
    TimeoutException, StaleElementReferenceException, ElementClickInterceptedException,
    ElementNotInteractableException, WebDriverException, NoSuchElementException
)

# ====================== CONFIGURAÇÕES GLOBAIS ======================
URL_VALIDACAO = "https://raw.githubusercontent.com/diogodiasyt-blip/validacaofoco/refs/heads/main/chave"
URL_CORAL_LOGIN = "https://coral.aluguefoco.com.br/login"
URL_CORAL_CONTRATOS = "https://coral.aluguefoco.com.br/contratos"
CORAL_API_BASE_URL = os.environ.get("CORAL_API_BASE_URL", "https://servicescoral.aluguefoco.com.br").rstrip("/")
CORAL_API_LOGIN_URL = f"{CORAL_API_BASE_URL}/api/auth/login"
CORAL_API_RENT_AGREEMENT_URL = f"{CORAL_API_BASE_URL}/api/rentagreement"
CORAL_API_PAYMENT_URL = f"{CORAL_API_RENT_AGREEMENT_URL}/payment"
CORAL_API_HTTP_TIMEOUT_SECONDS = max(10, int(os.environ.get("CORAL_API_HTTP_TIMEOUT_SECONDS", "45")))
XPATH_ABA_CONTRATOS = "/html/body/foco-app/div[1]/foco-rent-agreement-home/div/ngb-tabset/ul/li[3]/a"
XPATH_CAMPO_BUSCA_CONTRATOS = "/html/body/foco-app/div[1]/foco-rent-agreement-home/div/div/div[2]/input"
XPATH_ABA_PAGAMENTOS = "/html/body/foco-app/div[1]/foco-rent-agreement-edit/div/div[1]/div/div/div[2]/div[11]/button"
XPATH_EFETUAR_PAGAMENTO = "/html/body/foco-app/div[1]/foco-rent-agreement-edit/div/div[2]/div[6]/foco-rent-agreement-payment/div/div[2]/div/div[2]/div[16]/button"
APP_CREDENTIAL_SERVICE = "SistemaFOCO"
CREDENTIAL_MODULE_KEY = "repasse_coral"
HUMAN_CHECK_AUTH_TIMEOUT_SECONDS = 300
_JWT_PATTERN = re.compile(r"eyJ[A-Za-z0-9_-]{10,}\.[A-Za-z0-9_-]{10,}\.[A-Za-z0-9_-]{10,}")

_READ_CORAL_TOKEN_JS = """
return (() => {
  const cleanToken = (val) => {
    if (typeof val !== 'string') return null;
    const t = val.trim().replace(/^Bearer\\s+/i, '').trim();
    return t.length >= 8 ? t : null;
  };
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
  const stores = [window.localStorage, window.sessionStorage];
  for (const store of stores) {
    try {
      for (let i = 0; i < store.length; i++) {
        const val = store.getItem(store.key(i));
        if (!val) continue;
        const m = String(val).match(jwtRe);
        if (m) return m[0];
      }
    } catch (e) {}
  }
  return null;
})();
"""


def _find_local_browser_executable():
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


def _find_free_local_port():
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as sock:
        sock.bind(("127.0.0.1", 0))
        return int(sock.getsockname()[1])


def _is_human_check_payload(parsed):
    if not isinstance(parsed, dict):
        return False
    status = int(parsed.get("_http_status") or 0)
    if status != 403:
        return False
    data = parsed.get("data")
    if isinstance(data, dict) and str(data.get("code", "")).strip() == "HumanCheckRequired":
        return True
    raw_msg = str(parsed.get("message") or "") + " " + str(data or "")
    return "HumanCheckRequired" in raw_msg or "Human verification required" in raw_msg


def autenticar_coral_no_navegador(*, log=lambda msg: None, should_stop=lambda: False, timeout_seconds=HUMAN_CHECK_AUTH_TIMEOUT_SECONDS):
    """Abre o Chrome real do Windows (sem chromedriver na tela /login) para o operador
    concluir o login no Coral, captura localStorage['user'].token + cookies + User-Agent
    e fecha o navegador automaticamente."""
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
        URL_CORAL_LOGIN,
    ]
    log("API Coral solicitou verificacao humana. Abrindo Chrome local para login...")
    proc = subprocess.Popen(cmd, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    driver = None
    try:
        log("Faca o login normalmente no navegador que abriu. Ele fechara automaticamente apos entrar.")
        deadline = time.monotonic() + max(30, int(timeout_seconds))
        logged_in_url = ""
        while time.monotonic() < deadline:
            if should_stop():
                raise ParadaSolicitada("Execucao interrompida pelo usuario.")
            if proc.poll() is not None:
                raise RuntimeError("Navegador fechado antes da conclusao do login no Coral.")
            try:
                resp = requests.get(f"http://127.0.0.1:{debug_port}/json/list", timeout=1.5)
                if resp.status_code == 200:
                    for page in resp.json():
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

        time.sleep(1.0)
        options = Options()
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

        try:
            for handle in driver.window_handles:
                driver.switch_to.window(handle)
                if "coral.aluguefoco.com.br" in str(driver.current_url or "").lower():
                    break
        except Exception:
            pass

        captured_token = None
        for _ in range(10):
            if should_stop():
                raise ParadaSolicitada("Execucao interrompida pelo usuario.")
            try:
                raw_token = driver.execute_script(_READ_CORAL_TOKEN_JS)
                if isinstance(raw_token, str) and len(raw_token.strip()) >= 8:
                    captured_token = raw_token.strip()
                    break
            except Exception:
                pass
            time.sleep(0.4)

        if not captured_token:
            raise RuntimeError("Login detectado no navegador, mas nao foi possivel ler o token da sessao do Coral.")

        try:
            user_agent = str(driver.execute_script("return navigator.userAgent;") or "").strip()
        except Exception:
            user_agent = ""

        cookies_dict = {}
        try:
            cdp_res = driver.execute_cdp_cmd("Network.getAllCookies", {})
            raw_cookies = cdp_res.get("cookies", []) if isinstance(cdp_res, dict) else []
        except Exception:
            raw_cookies = driver.get_cookies() or []
        for item in raw_cookies:
            if isinstance(item, dict) and item.get("name") and item.get("value") is not None:
                domain = str(item.get("domain") or "").lower()
                if not domain or "aluguefoco.com.br" in domain:
                    cookies_dict[str(item["name"])] = str(item["value"])

        log("Login no Coral confirmado! Fechando navegador e continuando via API...")
        return {
            "token": captured_token,
            "user_agent": user_agent,
            "cookies": cookies_dict,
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

COLUNAS = {
    "status": 3,
    "contrato": 4,
    "valor_repasse": 10
}

TIMEOUT_PADRAO = 45
TIMEOUT_ACAO = 20
TIMEOUT_PAGAMENTOS = 60
PAUSA_CURTA = 1.0
PAUSA_MEDIA = 2.0
MAX_TENTATIVAS_POR_CONTRATO = 2

MAIN_BG = "#f6f4f1"
CARD_BG = "#ffffff"
CARD_BORDER = "#eadfdb"
PRIMARY_TEXT = "#d81919"
MUTED_TEXT = "#5c5c5c"
BUTTON_BG = "#ef1a14"
BUTTON_ACTIVE_BG = "#c91410"
SUCCESS_TEXT = "#187a2f"
SOFT_RED = "#fff1ef"


class ParadaSolicitada(Exception):
    """Interrompe a fila apenas nos pontos seguros do processamento."""


class FalhaTransporteCoralApi(RuntimeError):
    """Falha de rede sem garantia de que o servidor recebeu a requisicao."""


class FalhaFinanceiraNaoRepetivel(RuntimeError):
    """Impede nova tentativa automatica depois do envio do PUT financeiro."""


class ResultadoIndeterminadoRepasseApi(FalhaFinanceiraNaoRepetivel):
    """O resultado do PUT nao pode ser confirmado com seguranca."""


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


def normalizar_texto_api(valor):
    texto = unicodedata.normalize("NFKD", str(valor or ""))
    texto = "".join(ch for ch in texto if not unicodedata.combining(ch))
    return " ".join(texto.replace("_", " ").replace("-", " ").upper().split())


def status_apto_para_repasse_api(status):
    normalizado = normalizar_texto_api(status)
    return normalizado in {
        "AGUARDANDO DEVOLUCAO",
        "WAITING RETURN",
        "AWAITING RETURN",
        "WAITING FOR RETURN",
        "STARTED",
        "OPEN",
    }


def data_repasse_para_iso(data_br):
    data = datetime.strptime(str(data_br).strip(), "%d/%m/%Y")
    return data.strftime("%Y-%m-%dT03:00:00.000Z")


def decimal_monetario(valor):
    try:
        return Decimal(str(valor).strip().replace("R$", "").replace(" ", "").replace(",", ".")).quantize(Decimal("0.01"))
    except (InvalidOperation, ValueError) as exc:
        raise ValueError(f"Valor monetario invalido: {valor}") from exc


def pagamento_invoice_corresponde(pagamento, valor, data_iso):
    if not isinstance(pagamento, dict) or str(pagamento.get("type") or "").lower() != "invoice":
        return False
    try:
        mesmo_valor = decimal_monetario(pagamento.get("value")) == decimal_monetario(valor)
    except ValueError:
        return False
    data_existente = str(pagamento.get("date") or "")[:10]
    return mesmo_valor and data_existente == str(data_iso)[:10]


def contrato_possui_invoice(contrato_api, valor, data_iso):
    pagamentos = contrato_api.get("payments") if isinstance(contrato_api, dict) else []
    return any(pagamento_invoice_corresponde(item, valor, data_iso) for item in (pagamentos or []))


def _id_api(valor):
    return valor.get("id") if isinstance(valor, dict) else valor


def montar_cupons_formulario(contrato_api, search_id):
    detalhes = (contrato_api.get("couponsDetailed") or {}).get("details") or {}

    def codigos(tipo):
        encontrados = []
        for item in detalhes.get(tipo) or []:
            cupom = item.get("coupon") if isinstance(item, dict) else item
            codigo = cupom.get("code") if isinstance(cupom, dict) else cupom
            if codigo:
                encontrados.append(codigo)
        return encontrados or None

    drv_total = 0
    for grupo in detalhes.values():
        if isinstance(grupo, list):
            drv_total += sum(float(item.get("drvTotal") or 0) for item in grupo if isinstance(item, dict))
    return {
        "searchId": f"CORAL-COUPONS-{int(time.time() * 1000)}",
        "included": codigos("included") or [],
        "conquered": codigos("conquered"),
        "added": codigos("added"),
        "drvTotal": drv_total,
    }


def montar_opcionais_formulario(contrato_api):
    if normalizar_texto_api(contrato_api.get("status")) == "OPEN":
        resultado = copy.deepcopy(contrato_api.get("optionals") or [])
        for item in resultado:
            if isinstance(item, dict):
                item["optionalHistory"] = ""
        return resultado

    resultado = []
    for item in contrato_api.get("optionals") or []:
        if not isinstance(item, dict):
            continue
        historico = item.get("optionalHistory") if isinstance(item.get("optionalHistory"), dict) else {}
        opcional = copy.deepcopy(historico.get("data") or item.get("optional") or {})
        resultado.append({
            "code": item.get("optionalCode") or opcional.get("code"),
            "quantity": 1,
            "fees": item.get("fees"),
            "type": item.get("type"),
            "discount": item.get("discount"),
            "optional": opcional,
            "version": opcional.get("version"),
            "price": item.get("price"),
            "dailyPrice": item.get("dailyPrice"),
            "hourPrice": item.get("hourPrice"),
            "extraInfo": [item.get("rentAgreementOptionalExtraInfo")],
            "id": item.get("id"),
            "optionalHistory": "",
        })
    return resultado


def calcular_desconto_exato_formulario(contrato_api):
    detalhes = (contrato_api.get("couponsDetailed") or {}).get("details") or {}
    desconto_cupons = sum(
        Decimal(str(item.get("total") or 0))
        for grupo in detalhes.values() if isinstance(grupo, list)
        for item in grupo if isinstance(item, dict)
    )
    if desconto_cupons:
        return desconto_cupons

    if normalizar_texto_api(contrato_api.get("status")) == "OPEN":
        taxas = contrato_api.get("subtotalDailyFee") or []
        if isinstance(taxas, str):
            try:
                taxas = json.loads(taxas)
            except (TypeError, ValueError):
                taxas = []
        total_diario = Decimal(str(contrato_api.get("dailyPrice") or 0)) * Decimal(
            str(contrato_api.get("days") or 0)
        )
        percentual = sum(
            Decimal(str(item.get("percentage") or 0))
            for item in taxas if isinstance(item, dict)
        )
        if total_diario and percentual:
            calculo_js = float(contrato_api.get("totalDaily") or 0) * (float(percentual) / 100)
            return Decimal(str(calculo_js))
    return Decimal(str(contrato_api.get("discountPrice") or 0))


def obter_numero_pacote(contrato_api):
    customer = contrato_api.get("customer") if isinstance(contrato_api.get("customer"), dict) else {}
    classe = _id_api(contrato_api.get("rentedVehicleClass")) or _id_api(contrato_api.get("vehicleClass"))
    for pacote in customer.get("packagesTravelMore") or []:
        if isinstance(pacote, dict) and str(pacote.get("vehicleClassId") or "") == str(classe or ""):
            return pacote.get("packageNumber")
    return 0


def arredondar_desconto_open_para_centavos(contrato_api, desconto_exato):
    taxas = contrato_api.get("subtotalDailyFee") or []
    if isinstance(taxas, str):
        try:
            taxas = json.loads(taxas)
        except (TypeError, ValueError):
            taxas = []
    percentual = sum(
        Decimal(str(item.get("percentage") or 0))
        for item in taxas if isinstance(item, dict)
    )
    if percentual:
        desconto_matematico = (
            Decimal(str(contrato_api.get("dailyPrice") or 0))
            * Decimal(str(contrato_api.get("days") or 0))
            * percentual
            / Decimal("100")
        )
        return desconto_matematico.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    return desconto_exato.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def resumir_erro_api(resposta):
    if not isinstance(resposta, dict):
        return "Resposta de erro sem JSON estruturado"
    partes = []
    for chave in ("message", "error", "code", "details", "errors"):
        valor = resposta.get(chave)
        if valor not in (None, "", [], {}):
            partes.append(f"{chave}={json.dumps(valor, ensure_ascii=False, default=str)}")
    texto = "; ".join(partes) or f"HTTP {resposta.get('_http_status', 'desconhecido')}"
    texto = re.sub(r"(?i)bearer\s+[A-Za-z0-9._-]+", "Bearer [OCULTO]", texto)
    texto = re.sub(r"\b\d{11,14}\b", "[DOCUMENTO OCULTO]", texto)
    return texto[:800]


def montar_payload_atualizacao_contrato(
    contrato_api, valor, data_iso, *, search_id=None, optionals=None, coupons=None
):
    if not isinstance(contrato_api, dict) or not contrato_api.get("id"):
        raise RuntimeError("Contrato consultado sem data.id para atualizacao.")
    customer = contrato_api.get("customer") if isinstance(contrato_api.get("customer"), dict) else {}
    origem = {}
    origem.update(customer)
    origem.update(contrato_api)
    reservation = contrato_api.get("reservation") if isinstance(contrato_api.get("reservation"), dict) else {}
    status_normalizado = normalizar_texto_api(contrato_api.get("status"))
    desconto_exato = calcular_desconto_exato_formulario(contrato_api)
    search_id = search_id or f"CORAL-{int(time.time() * 1000)}"
    origem.update({
        "country": _id_api(customer.get("country")),
        "nationality": _id_api(customer.get("nationality")),
        "state": _id_api(customer.get("state")),
        "customerCountryIso": (customer.get("country") or {}).get("iso3") if isinstance(customer.get("country"), dict) else None,
        "driverLicenseNotRequired": bool(customer.get("driverLicenseNotRequired", False)),
        "disregardDma": False,
        "return": {"accessories": {}, "accessoriesForm": {}, "returnWithoutLeave": False},
        "searchId": search_id,
        "isOldPrice": False,
        "optionals": copy.deepcopy(optionals if optionals is not None else montar_opcionais_formulario(contrato_api)),
        "coupons": copy.deepcopy(coupons if coupons is not None else montar_cupons_formulario(contrato_api, search_id)),
        "packageNumber": obter_numero_pacote(contrato_api),
        "discountPricePrepayment": float(desconto_exato)
        if status_normalizado == "OPEN" else reservation.get("discountPricePrepayment"),
        "tagPrice": 0,
        "nonRevPermissionFinished": True,
        "nonRevPermissionPosted": True,
        "upgradeVehicleClass": _id_api(contrato_api.get("rentedVehicleClass")),
        "upgradeReason": _id_api(contrato_api.get("upgradeReason")),
        "rescue": None,
    })
    payload = {campo: copy.deepcopy(origem.get(campo)) for campo in RENT_AGREEMENT_PUT_FIELDS}
    if not any(
        contrato_api.get(campo)
        for campo in ("upgradeReason", "upgradeType", "upgradeUpsellComment", "rentedVehicleClass")
    ):
        for campo in ("upgradeReason", "upgradeType", "upgradeUpsellComment", "upgradeVehicleClass"):
            payload.pop(campo, None)
    pagamentos_atuais = copy.deepcopy(contrato_api.get("payments") or [])
    if not isinstance(pagamentos_atuais, list):
        raise RuntimeError("Contrato retornou payments em formato invalido.")
    pagamentos_normais = [
        item for item in pagamentos_atuais
        if not isinstance(item, dict) or not bool(item.get("bail"))
    ]
    pagamentos_caucao = [
        item for item in pagamentos_atuais
        if isinstance(item, dict) and bool(item.get("bail"))
    ]
    novo_boleto = {"type": "invoice", "value": float(decimal_monetario(valor)), "date": data_iso}
    payload["payments"] = pagamentos_normais + [novo_boleto] + pagamentos_caucao
    return payload


def montar_payload_calculo_pagamento(
    contrato_api, *, search_id=None, optionals=None, coupons=None
):
    search_id = search_id or f"CORAL-{int(time.time() * 1000)}"
    desconto_exato = calcular_desconto_exato_formulario(contrato_api)
    total_diario = Decimal(str(contrato_api.get("totalDaily") or 0)).quantize(Decimal("0.01"))
    if normalizar_texto_api(contrato_api.get("status")) == "OPEN":
        desconto_arredondado = arredondar_desconto_open_para_centavos(contrato_api, desconto_exato)
        total_price = float(contrato_api.get("totalDaily") or 0) - float(desconto_arredondado)
    else:
        total_price = float(total_diario - desconto_exato) if desconto_exato else contrato_api.get("totalPrice")
    reservation = contrato_api.get("reservation") if isinstance(contrato_api.get("reservation"), dict) else {}
    return {
        "action": "edit",
        "coupons": copy.deepcopy(coupons if coupons is not None else montar_cupons_formulario(contrato_api, search_id)),
        "days": contrato_api.get("days"),
        "discountPrice": float(desconto_exato) if desconto_exato else contrato_api.get("discountPrice"),
        "discountPricePrepayment": float(desconto_exato)
        if normalizar_texto_api(contrato_api.get("status")) == "OPEN"
        else reservation.get("discountPricePrepayment"),
        "extraHours": contrato_api.get("extraHours"),
        "isOldPrice": bool(contrato_api.get("isOldPrice", False)),
        "optionals": copy.deepcopy(optionals if optionals is not None else montar_opcionais_formulario(contrato_api)),
        "paidPrice": contrato_api.get("paidPrice"),
        "rentAgreement": {"id": contrato_api.get("id")},
        "searchId": search_id,
        "tagPrice": contrato_api.get("tagPrice") or 0,
        "totalPrice": total_price,
        "upgradeReason": copy.deepcopy(contrato_api.get("upgradeReason")),
        "upgradeType": contrato_api.get("upgradeType"),
        "upgradeUpsellComment": contrato_api.get("upgradeUpsellComment"),
        "upgradeVehicleClass": _id_api(contrato_api.get("rentedVehicleClass")),
    }


def obter_current_url_segura(driver):
    if driver is None:
        return ""
    try:
        return driver.current_url or ""
    except WebDriverException:
        return ""


def montar_url_edicao_contrato(contrato):
    contrato_limpo = str(contrato or "").strip()
    if not contrato_limpo:
        raise ValueError("Contrato vazio para montar URL de edicao do Coral.")
    return f"{URL_CORAL_CONTRATOS}/editar/{quote(contrato_limpo, safe='')}"


def sessao_driver_ativa(driver):
    return bool(obter_current_url_segura(driver))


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


class AppRepasse:
    def __init__(self, root):
        ctk.set_appearance_mode("light")
        ctk.set_default_color_theme("blue")
        self.root = root
        self.root.title("🤖 Robô de Repasse de Recebimentos v6 - Criado por Diogo Medeiros")
        self.root.geometry("1120x820")
        self.root.minsize(980, 720)
        self.root.resizable(True, True)
        self.root.configure(bg=MAIN_BG)

        self.driver = None
        self.chrome_proc = None
        self.wait = None
        self.campo_busca = None
        self.coral_api_token = ""
        self.coral_api_token_obtained_at = None
        self.coral_api_cookies = {}
        self.coral_api_user_agent = "SistemaFOCO-RepasseAPI/1.0"
        self.processando = False
        self.pausa_ativa = False
        self.evento_pausa = threading.Event()
        self.evento_parada = threading.Event()

        self.caminho_planilha = tk.StringVar()
        self.usuario = tk.StringVar()
        self.senha = tk.StringVar()
        self.aba_selecionada = tk.StringVar()
        self.data_repasse_var = tk.StringVar()
        self.modo_invisivel = tk.BooleanVar(value=True)

        self.progresso = tk.DoubleVar(value=0)
        self.df = None
        self.total_aptos = 0
        self.lancados = 0
        self.ignorados = 0
        self.erros = 0
        self.atual = 0

        self.contratos_lancados = []
        self.contratos_com_erro = []
        self.contratos_ignorados = []
        self.caminho_relatorio_final = None
        self.logo_image = None

        self.indice_inicio = 0
        self.caminho_relatorio_parcial = None
        self.tentativas_do_contrato_atual = 0

        self.carregar_credenciais_salvas()
        self.configurar_estilo()
        self.criar_interface()
        self.validar_abertura()

    def chave_credencial(self, sufixo):
        return f"{CREDENTIAL_MODULE_KEY}:{sufixo}"

    def carregar_credenciais_salvas(self):
        if keyring is None:
            return
        try:
            usuario = keyring.get_password(APP_CREDENTIAL_SERVICE, self.chave_credencial("usuario")) or ""
            senha = keyring.get_password(APP_CREDENTIAL_SERVICE, self.chave_credencial("senha")) or ""
            if usuario:
                self.usuario.set(usuario)
            if senha:
                self.senha.set(senha)
        except Exception:
            pass

    def salvar_credenciais(self):
        if keyring is None:
            messagebox.showwarning("Salvar acesso", "Biblioteca keyring nao esta disponivel neste ambiente.")
            return
        usuario = self.usuario.get().strip()
        senha = self.senha.get().strip()
        if not usuario or not senha:
            messagebox.showwarning("Salvar acesso", "Preencha usuario e senha antes de salvar.")
            return
        try:
            keyring.set_password(APP_CREDENTIAL_SERVICE, self.chave_credencial("usuario"), usuario)
            keyring.set_password(APP_CREDENTIAL_SERVICE, self.chave_credencial("senha"), senha)
            messagebox.showinfo("Salvar acesso", "Usuario e senha salvos neste computador.")
        except Exception as exc:
            messagebox.showerror("Salvar acesso", f"Nao foi possivel salvar o acesso:\n{exc}")

    def limpar_credenciais(self):
        if keyring is not None:
            for sufixo in ("usuario", "senha"):
                try:
                    keyring.delete_password(APP_CREDENTIAL_SERVICE, self.chave_credencial(sufixo))
                except Exception:
                    pass
        self.usuario.set("")
        self.senha.set("")
        messagebox.showinfo("Limpar acesso", "Acesso removido deste computador.")

    def configurar_estilo(self):
        style = ttk.Style()
        try:
            style.theme_use("clam")
        except Exception:
            pass
        style.configure("Modern.TCombobox", fieldbackground="#ffffff", background="#ffffff", foreground="#303030", padding=8)

    def carregar_logo(self, reducao=2):
        caminho_logo = localizar_logo()
        if not caminho_logo:
            return None
        try:
            logo = tk.PhotoImage(file=caminho_logo)
            if reducao > 1:
                logo = logo.subsample(reducao, reducao)
            self.logo_image = logo
            return logo
        except Exception:
            return None

    def criar_secao(self, parent, titulo):
        frame = ctk.CTkFrame(
            parent,
            fg_color=CARD_BG,
            corner_radius=22,
            border_width=1,
            border_color=CARD_BORDER,
        )
        frame.pack(fill="x", padx=8, pady=(0, 14))
        ctk.CTkLabel(
            frame,
            text=titulo,
            text_color=PRIMARY_TEXT,
            font=("Segoe UI", 18, "bold"),
        ).pack(anchor="w", padx=18, pady=(16, 12))
        return frame

    # ====================== INTERFACE GR?FICA ======================
    def criar_interface(self):
        container = ctk.CTkFrame(self.root, fg_color=MAIN_BG, corner_radius=0)
        container.pack(fill="both", expand=True, padx=12, pady=12)

        scroll = ctk.CTkScrollableFrame(container, fg_color=MAIN_BG, corner_radius=0)
        scroll.pack(fill="both", expand=True)

        hero = ctk.CTkFrame(scroll, fg_color=CARD_BG, corner_radius=26, border_width=1, border_color=CARD_BORDER)
        hero.pack(fill="x", padx=8, pady=(8, 14))

        hero_inner = ctk.CTkFrame(hero, fg_color="transparent")
        hero_inner.pack(fill="x", padx=24, pady=24)

        logo = self.carregar_logo(reducao=2)
        if logo:
            ctk.CTkLabel(hero_inner, text="", image=logo).pack(side="left", padx=(0, 18))

        header_texto = ctk.CTkFrame(hero_inner, fg_color="transparent")
        header_texto.pack(side="left", fill="x", expand=True)
        ctk.CTkLabel(header_texto, text="Repasse FOCO", text_color=PRIMARY_TEXT, font=("Segoe UI", 30, "bold")).pack(anchor="w")
        ctk.CTkLabel(
            header_texto,
            text="Processamento de repasses com validacao, progresso em tempo real e relatorio final.",
            text_color=MUTED_TEXT,
            font=("Segoe UI", 14),
        ).pack(anchor="w", pady=(6, 0))
        ctk.CTkLabel(header_texto, text="OPERACAO DE REPASSE", text_color="#a65f56", font=("Segoe UI", 12, "bold")).pack(anchor="w", pady=(10, 0))

        acesso = self.criar_secao(scroll, "Acesso ao Coral")
        acesso_grid = ctk.CTkFrame(acesso, fg_color="transparent")
        acesso_grid.pack(fill="x", padx=18, pady=(0, 18))
        acesso_grid.grid_columnconfigure((0, 1), weight=1)
        ctk.CTkLabel(acesso_grid, text="Usuario", font=("Segoe UI", 13, "bold"), text_color="#303030").grid(row=0, column=0, sticky="w", padx=(0, 10), pady=(0, 6))
        ctk.CTkLabel(acesso_grid, text="Senha", font=("Segoe UI", 13, "bold"), text_color="#303030").grid(row=0, column=1, sticky="w", padx=(10, 0), pady=(0, 6))
        self.entry_usuario = ctk.CTkEntry(acesso_grid, textvariable=self.usuario, height=42, corner_radius=12)
        self.entry_usuario.grid(row=1, column=0, sticky="ew", padx=(0, 10))
        self.entry_senha = ctk.CTkEntry(acesso_grid, textvariable=self.senha, show="*", height=42, corner_radius=12)
        self.entry_senha.grid(row=1, column=1, sticky="ew", padx=(10, 0))
        credenciais_box = ctk.CTkFrame(acesso_grid, fg_color="transparent")
        credenciais_box.grid(row=2, column=0, columnspan=2, sticky="w", pady=(12, 0))
        ctk.CTkButton(
            credenciais_box,
            text="Salvar acesso",
            command=self.salvar_credenciais,
            height=36,
            width=145,
            corner_radius=12,
            fg_color="#ffffff",
            text_color=PRIMARY_TEXT,
            hover_color=SOFT_RED,
            border_width=1,
            border_color="#f0d7d2",
            font=("Segoe UI", 13, "bold"),
        ).pack(side="left", padx=(0, 10))
        ctk.CTkButton(
            credenciais_box,
            text="Limpar acesso",
            command=self.limpar_credenciais,
            height=36,
            width=145,
            corner_radius=12,
            fg_color="#ffffff",
            text_color=PRIMARY_TEXT,
            hover_color=SOFT_RED,
            border_width=1,
            border_color="#f0d7d2",
            font=("Segoe UI", 13, "bold"),
        ).pack(side="left")

        planilha = self.criar_secao(scroll, "Planilha de Repasses")
        planilha_form = ctk.CTkFrame(planilha, fg_color="transparent")
        planilha_form.pack(fill="x", padx=18, pady=(0, 18))
        planilha_form.grid_columnconfigure(0, weight=1)
        self.entry_planilha = ctk.CTkEntry(planilha_form, textvariable=self.caminho_planilha, height=44, corner_radius=12)
        self.entry_planilha.grid(row=0, column=0, sticky="ew", padx=(0, 10), pady=(0, 10))
        ctk.CTkButton(
            planilha_form,
            text="Selecionar",
            command=self.selecionar_planilha,
            height=44,
            width=150,
            corner_radius=14,
            fg_color="#ffffff",
            text_color=PRIMARY_TEXT,
            hover_color=SOFT_RED,
            border_width=1,
            border_color="#f0d7d2",
            font=("Segoe UI", 14, "bold"),
        ).grid(row=0, column=1, sticky="e", pady=(0, 10))
        ctk.CTkLabel(planilha_form, text="Aba da planilha", font=("Segoe UI", 13, "bold"), text_color="#303030").grid(row=1, column=0, sticky="w", pady=(0, 6))
        self.combo_abas = ttk.Combobox(planilha_form, textvariable=self.aba_selecionada, state="readonly", style="Modern.TCombobox")
        self.combo_abas.grid(row=2, column=0, columnspan=2, sticky="ew")

        indicadores = self.criar_secao(scroll, "Indicadores")
        indicadores_grid = ctk.CTkFrame(indicadores, fg_color="transparent")
        indicadores_grid.pack(fill="x", padx=18, pady=(0, 18))
        indicadores_grid.grid_columnconfigure((0, 1, 2, 3), weight=1)
        self.label_contador = ctk.CTkLabel(indicadores_grid, text="Aptos: 0", font=("Segoe UI", 13, "bold"), text_color="#303030")
        self.label_contador.grid(row=0, column=0, sticky="w", padx=(0, 12))
        self.label_lancados = ctk.CTkLabel(indicadores_grid, text="Lancados: 0", font=("Segoe UI", 13, "bold"), text_color=SUCCESS_TEXT)
        self.label_lancados.grid(row=0, column=1, sticky="w", padx=12)
        self.label_ignorados = ctk.CTkLabel(indicadores_grid, text="Ignorados: 0", font=("Segoe UI", 13, "bold"), text_color="#9a6c2f")
        self.label_ignorados.grid(row=0, column=2, sticky="w", padx=12)
        self.label_erros = ctk.CTkLabel(indicadores_grid, text="Erros: 0", font=("Segoe UI", 13, "bold"), text_color="#bf2121")
        self.label_erros.grid(row=0, column=3, sticky="w", padx=(12, 0))

        configuracoes = self.criar_secao(scroll, "Configuracoes")
        config_grid = ctk.CTkFrame(configuracoes, fg_color="transparent")
        config_grid.pack(fill="x", padx=18, pady=(0, 18))
        config_grid.grid_columnconfigure(1, weight=1)
        ctk.CTkLabel(config_grid, text="Data do repasse", font=("Segoe UI", 13, "bold"), text_color="#303030").grid(row=0, column=0, sticky="w", pady=(0, 6))
        self.entry_data = ctk.CTkEntry(config_grid, textvariable=self.data_repasse_var, height=42, corner_radius=12, width=180)
        self.entry_data.grid(row=1, column=0, sticky="w", padx=(0, 10))
        self.entry_data.insert(0, datetime.now().strftime("%d/%m/%Y"))
        ctk.CTkButton(
            config_grid,
            text="Hoje",
            command=self.colocar_data_hoje,
            height=42,
            width=120,
            corner_radius=14,
            fg_color="#ffffff",
            text_color=PRIMARY_TEXT,
            hover_color=SOFT_RED,
            border_width=1,
            border_color="#f0d7d2",
            font=("Segoe UI", 14, "bold"),
        ).grid(row=1, column=1, sticky="w")
        self.check_modo = ctk.CTkCheckBox(
            config_grid,
            text="Integracao direta pela API (sem navegador)",
            variable=self.modo_invisivel,
            state="disabled",
            font=("Segoe UI", 13),
            text_color="#303030",
            checkbox_width=22,
            checkbox_height=22,
            corner_radius=8,
        )
        self.check_modo.grid(row=2, column=0, columnspan=2, sticky="w", pady=(14, 0))

        progresso = self.criar_secao(scroll, "Progresso")
        self.progressbar = ctk.CTkProgressBar(progresso, height=16, corner_radius=999, progress_color=BUTTON_BG, fg_color="#f2dfdb")
        self.progressbar.pack(fill="x", padx=18, pady=(0, 10))
        self.progressbar.set(0)
        self.label_status = ctk.CTkLabel(progresso, text="0/0 - Aguardando inicio...", text_color=MUTED_TEXT, font=("Segoe UI", 13))
        self.label_status.pack(pady=(0, 18))

        acoes = ctk.CTkFrame(scroll, fg_color="transparent")
        acoes.pack(fill="x", padx=8, pady=(0, 8))
        self.btn_iniciar = ctk.CTkButton(
            acoes,
            text="Iniciar Processamento",
            command=self.iniciar_processamento_wrapper,
            height=48,
            width=220,
            corner_radius=14,
            fg_color=BUTTON_BG,
            hover_color=BUTTON_ACTIVE_BG,
            font=("Segoe UI", 16, "bold"),
        )
        self.btn_iniciar.pack(side="left", padx=(0, 10))
        self.btn_pausar = ctk.CTkButton(
            acoes,
            text="Pausar",
            command=self.pausar_ou_continuar,
            state="disabled",
            height=48,
            width=130,
            corner_radius=14,
            fg_color="#ffffff",
            text_color=PRIMARY_TEXT,
            hover_color=SOFT_RED,
            border_width=1,
            border_color="#efb7b1",
            font=("Segoe UI", 15, "bold"),
        )
        self.btn_pausar.pack(side="left", padx=(0, 10))
        self.btn_parar = ctk.CTkButton(
            acoes,
            text="Parar",
            command=self.solicitar_parada,
            state="disabled",
            height=48,
            width=130,
            corner_radius=14,
            fg_color="#a91515",
            hover_color="#861010",
            font=("Segoe UI", 15, "bold"),
        )
        self.btn_parar.pack(side="left", padx=(0, 10))
        self.btn_limpar = ctk.CTkButton(
            acoes,
            text="Limpar Log",
            command=self.limpar_log,
            height=48,
            width=160,
            corner_radius=14,
            fg_color="#ffffff",
            text_color=PRIMARY_TEXT,
            hover_color=SOFT_RED,
            border_width=1,
            border_color="#f0d7d2",
            font=("Segoe UI", 16, "bold"),
        )
        self.btn_limpar.pack(side="left")

        logs = self.criar_secao(scroll, "Log do Processamento")
        self.log_text = ctk.CTkTextbox(
            logs,
            height=320,
            corner_radius=16,
            fg_color="#fffaf9",
            border_width=1,
            border_color=CARD_BORDER,
            text_color="#2d2d2d",
            font=("Consolas", 12),
        )
        self.log_text.pack(fill="both", expand=True, padx=18, pady=(0, 18))
        self.log_text.configure(state="disabled")

        ctk.CTkLabel(scroll, text="Desenvolvido por Diogo Medeiros ? 2026", text_color="#b85b52", font=("Segoe UI", 11)).pack(anchor="w", padx=12, pady=(0, 12))


    # ====================== VALIDAÇÃO E CONTROLE ======================
    def validar_abertura(self):
        self.escrever_log("Inicializando robô...")
        registrar_abertura()
        if verificar_chave():
            self.escrever_log("✅ Robô pronto para execução.")
        else:
            self.escrever_log("❌ Robô BLOQUEADO pela validação remota.")
            messagebox.showerror("Acesso Bloqueado", "Este robô não está autorizado para execução.")
            self.btn_iniciar.configure(state="disabled")

    def validar_data_repasse(self):
        data_txt = self.data_repasse_var.get().strip()
        try:
            datetime.strptime(data_txt, "%d/%m/%Y")
            return True, ""
        except ValueError:
            return False, "A data do repasse deve estar no formato DD/MM/AAAA."

    def iniciar_processamento_wrapper(self):
        if self.processando:
            return
        if not self.caminho_planilha.get() or not self.aba_selecionada.get():
            messagebox.showwarning("Atenção", "Selecione planilha e aba.")
            return
        if not self.usuario.get() or not self.senha.get():
            messagebox.showwarning("Atenção", "Informe usuário e senha.")
            return
        data_ok, msg_data = self.validar_data_repasse()
        if not data_ok:
            messagebox.showwarning("Atenção", msg_data)
            return

        self.processando = True
        self.pausa_ativa = False
        self.evento_pausa.clear()
        self.evento_parada.clear()
        self.btn_iniciar.configure(state="disabled")
        self.btn_pausar.configure(state="normal", text="Pausar")
        self.btn_parar.configure(state="normal")
        thread = threading.Thread(target=self.processamento_com_reset, daemon=True)
        thread.start()

    def pausar_ou_continuar(self):
        if not self.processando or self.evento_parada.is_set():
            return
        if self.pausa_ativa:
            self.pausa_ativa = False
            self.evento_pausa.clear()
            self.btn_pausar.configure(text="Pausar")
            self.escrever_log("Processamento retomado pelo usuario.")
            return
        self.pausa_ativa = True
        self.evento_pausa.set()
        self.btn_pausar.configure(text="Continuar")
        self.escrever_log("Pausa solicitada; sera aplicada no proximo ponto seguro.")

    def solicitar_parada(self):
        if not self.processando or self.evento_parada.is_set():
            return
        self.evento_parada.set()
        self.pausa_ativa = False
        self.evento_pausa.clear()
        self.btn_pausar.configure(state="disabled", text="Pausar")
        self.btn_parar.configure(state="disabled")
        self.escrever_log("Parada solicitada; o contrato em etapa financeira sera concluido antes do encerramento.")

    def verificar_controle_execucao(self):
        if self.evento_parada.is_set():
            raise ParadaSolicitada()
        pausa_registrada = False
        while self.evento_pausa.is_set():
            if not pausa_registrada:
                self.escrever_log("Processamento pausado em ponto seguro.")
                pausa_registrada = True
            if self.evento_parada.wait(0.2):
                raise ParadaSolicitada()
        if pausa_registrada:
            self.escrever_log("Processamento continuando.")

    # ====================== LÓGICA DE RESET PRINCIPAL ======================
    def processamento_com_reset(self):
        processamento_concluido = False
        try:
            if self.df is None:
                self.escrever_log("Carregando planilha e filtrando contratos aptos...")
                self.df = pd.read_excel(self.caminho_planilha.get(), sheet_name=self.aba_selecionada.get(), dtype=str)
                self.df = self.filtrar_contratos_aptos(self.df)
                self.total_aptos = len(self.df)
                self.atualizar_contador()
                if self.total_aptos == 0:
                    self.root.after(0, lambda: messagebox.showwarning("Aviso", "Nenhum contrato aberto encontrado."))
                    return
                self.caminho_relatorio_parcial = self.criar_arquivo_relatorio_parcial()

            if self.driver is None or not sessao_driver_ativa(self.driver):
                if not self.abrir_coral():
                    raise RuntimeError("Nao foi possivel abrir e autenticar o Coral no navegador.")

            while self.indice_inicio < len(self.df):
                self.verificar_controle_execucao()
                self.tentativas_do_contrato_atual = 0
                contrato_atual = None
                deve_avancar_indice = True

                while self.tentativas_do_contrato_atual <= MAX_TENTATIVAS_POR_CONTRATO:
                    try:
                        self.verificar_controle_execucao()
                        row = self.df.iloc[self.indice_inicio]
                        contrato_atual = str(row.iloc[COLUNAS["contrato"]]).strip()
                        valor_raw = str(row.iloc[COLUNAS["valor_repasse"]]).strip()

                        self.atual = self.indice_inicio + 1
                        self.atualizar_progresso_processamento()

                        if not contrato_atual or contrato_atual.lower() == "nan":
                            self.ignorados += 1
                            self.contratos_ignorados.append(f"{contrato_atual} | Contrato vazio")
                            self.atualizar_labels_resultados()
                            self.escrever_log(f"⚠️ [{self.atual}/{self.total_aptos}] Linha ignorada: contrato vazio.")
                            self.salvar_relatorio_parcial()
                            break

                        valor_ok, valor_str = self.validar_e_normalizar_valor(valor_raw)
                        if not valor_ok:
                            self.ignorados += 1
                            self.contratos_ignorados.append(f"{contrato_atual} | Valor inválido: {valor_raw}")
                            self.atualizar_labels_resultados()
                            self.escrever_log(f"⚠️ [{self.atual}/{self.total_aptos}] Ignorado - valor inválido.")
                            self.salvar_relatorio_parcial()
                            break

                        self.escrever_log(f"🔍 Processando: {contrato_atual} | R$ {valor_str}" + (f" (Tentativa {self.tentativas_do_contrato_atual + 1})" if self.tentativas_do_contrato_atual > 0 else ""))

                        if self.tentativas_do_contrato_atual > 0:
                            self.escrever_log("🔄 Erro anterior. Recuperando tela de contratos...")
                            if not sessao_driver_ativa(self.driver):
                                if not self.abrir_coral(relogin=True):
                                    raise RuntimeError("Falha ao reabrir sessao do Coral.")
                            else:
                                self.preparar_tela_contratos_para_proximo_loop()

                        self.buscar_contrato_seguro(contrato_atual)
                        status_real = self.obter_status_real()
                        if "AGUARDANDO DEVOLU" not in status_real:
                            self.ignorados += 1
                            self.contratos_ignorados.append(f"{contrato_atual} | Status: {status_real}")
                            self.atualizar_labels_resultados()
                            self.escrever_log(f"⏭️ Ignorado - Status no Coral: {status_real}")
                            self.salvar_relatorio_parcial()
                            break

                        self.verificar_controle_execucao()
                        sucesso = self.lancar_repasse_tela(contrato_atual, valor_str)
                        if sucesso:
                            self.lancados += 1
                            self.contratos_lancados.append(contrato_atual)
                            self.atualizar_labels_resultados()
                            self.escrever_log(f"✅ [{self.atual}/{self.total_aptos}] Contrato {contrato_atual} lançado com sucesso.")
                            self.salvar_relatorio_parcial()
                            break
                        else:
                            raise Exception(f"Falha no lançamento do contrato {contrato_atual}.")

                    except ParadaSolicitada:
                        raise
                    except FalhaFinanceiraNaoRepetivel as e:
                        self.erros += 1
                        self.contratos_com_erro.append(f"{contrato_atual} | {e}")
                        self.atualizar_labels_resultados()
                        self.escrever_log(
                            f"🛑 Contrato {contrato_atual} marcado como ERRO sem nova tentativa automatica: {e}"
                        )
                        self.salvar_relatorio_parcial()
                        break
                    except Exception as e:
                        self.tentativas_do_contrato_atual += 1
                        self.escrever_log(f"❌ Erro na tentativa {self.tentativas_do_contrato_atual} para o contrato {contrato_atual}: {e}")

                        if self.tentativas_do_contrato_atual > MAX_TENTATIVAS_POR_CONTRATO:
                            self.erros += 1
                            self.contratos_com_erro.append(f"{contrato_atual} | {e}")
                            self.atualizar_labels_resultados()
                            self.escrever_log(f"🛑 Segunda tentativa falhou. Contrato {contrato_atual} marcado como ERRO.")
                            self.salvar_relatorio_parcial()
                            self.indice_inicio += 1
                            deve_avancar_indice = False
                            break

                if deve_avancar_indice:
                    self.indice_inicio += 1

            processamento_concluido = True
            self.escrever_log("\n🎉 Processamento finalizado com sucesso para todos os contratos aptos!")

        except ParadaSolicitada:
            self.escrever_log("Processamento interrompido com seguranca por solicitacao do usuario.")
        finally:
            self.escrever_log("\nExecutando ações finais...")
            try:
                if self.caminho_relatorio_parcial:
                    nome_final = self.caminho_relatorio_parcial.replace("Relatorio_Parcial", "Relatorio_Final")
                    os.rename(self.caminho_relatorio_parcial, nome_final)
                    self.caminho_relatorio_final = nome_final
                    self.escrever_log(f"Relatório parcial renomeado para final: {self.caminho_relatorio_final}")
            except Exception as e:
                self.escrever_log(f"⚠️ Erro ao gerar o relatório final: {e}")

            try:
                if self.driver:
                    self.driver.quit()
                    self.driver = None
            except:
                pass
            try:
                if self.chrome_proc and self.chrome_proc.poll() is None:
                    self.chrome_proc.terminate()
                self.chrome_proc = None
            except:
                pass

            self.processando = False
            self.pausa_ativa = False
            self.evento_pausa.clear()
            self.root.after(0, self.restaurar_botoes_apos_processamento)
            if not processamento_concluido and self.evento_parada.is_set():
                self.escrever_log("Fila encerrada. O relatorio contem apenas os itens processados ate a parada.")
            self.mostrar_resumo_final()

    def restaurar_botoes_apos_processamento(self):
        self.btn_iniciar.configure(state="normal")
        self.btn_pausar.configure(state="disabled", text="Pausar")
        self.btn_parar.configure(state="disabled")

    # ====================== API DO CORAL ======================
    def _login_coral_api(self, force=False):
        if self.coral_api_token and not force:
            return self.coral_api_token
        usuario = self.usuario.get().strip()
        senha = self.senha.get().strip()
        if usuario and senha:
            self.escrever_log(f"API Coral: autenticando usuario {usuario}.")
            resposta = self._coral_api_json_request(
                "POST",
                CORAL_API_LOGIN_URL,
                payload={"login": usuario, "password": senha},
                auth=False,
                retry_auth=False,
                allow_http_error_json=True,
            )
            http_status = int(resposta.get("_http_status") or 0) if isinstance(resposta, dict) else 0
            if 200 <= http_status < 300:
                data = resposta.get("data") if isinstance(resposta, dict) else None
                token = str(data.get("token") or "").strip() if isinstance(data, dict) else ""
                if not token:
                    raise RuntimeError("Login da API do Coral nao retornou data.token.")
                self.coral_api_token = token
                self.coral_api_token_obtained_at = datetime.now()
                self.escrever_log("API Coral: autenticacao confirmada.")
                return token
            if not _is_human_check_payload(resposta):
                detalhe = resposta.get("message") or resposta.get("error") or f"HTTP {http_status}"
                raise RuntimeError(f"Coral API HTTP {http_status}: {detalhe}")
        else:
            self.escrever_log("Usuario/senha nao preenchidos; iniciando login assistido no navegador.")

        browser_session = autenticar_coral_no_navegador(
            log=self.escrever_log,
            should_stop=lambda: self.evento_parada.is_set(),
        )
        self.coral_api_token = str(browser_session["token"]).strip()
        self.coral_api_cookies = dict(browser_session.get("cookies") or {})
        if browser_session.get("user_agent"):
            self.coral_api_user_agent = str(browser_session["user_agent"]).strip()
        self.coral_api_token_obtained_at = datetime.now()
        self.escrever_log("API Coral: autenticacao assistida confirmada.")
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
    ):
        if auth and not self.coral_api_token:
            self._login_coral_api()
        headers = {
            "Accept": "application/json, text/plain, */*",
            "Content-Type": "application/json",
            "User-Agent": getattr(self, "coral_api_user_agent", "SistemaFOCO-RepasseAPI/1.0"),
        }
        cookies = getattr(self, "coral_api_cookies", None) or None
        if cookies:
            headers["Origin"] = "https://coral.aluguefoco.com.br"
            headers["Referer"] = "https://coral.aluguefoco.com.br/"
        if auth:
            headers["Authorization"] = f"Bearer {self.coral_api_token}"
        try:
            response = requests.request(
                method.upper(),
                url,
                json=payload,
                headers=headers,
                cookies=cookies,
                timeout=CORAL_API_HTTP_TIMEOUT_SECONDS,
            )
        except requests.Timeout as exc:
            raise FalhaTransporteCoralApi("Timeout ao comunicar com a API do Coral.") from exc
        except requests.RequestException as exc:
            raise FalhaTransporteCoralApi(f"Falha de comunicacao com a API do Coral: {exc}") from exc

        try:
            parsed = response.json() if response.content else {}
        except ValueError:
            parsed = {"message": (response.text or "")[:500]}
        if not isinstance(parsed, dict):
            parsed = {"data": parsed}
        parsed.setdefault("_http_status", int(response.status_code))

        if response.status_code == 401 and auth and retry_auth:
            self.escrever_log("API Coral: sessao expirada; renovando o token uma unica vez.")
            self.coral_api_token = ""
            self._login_coral_api(force=True)
            return self._coral_api_json_request(
                method,
                url,
                payload=payload,
                auth=auth,
                retry_auth=False,
                allow_http_error_json=allow_http_error_json,
            )
        if response.status_code >= 400 and not allow_http_error_json:
            detalhe = parsed.get("message") or parsed.get("error") or f"HTTP {response.status_code}"
            raise RuntimeError(f"Coral API HTTP {response.status_code}: {detalhe}")
        return parsed

    @staticmethod
    def extrair_status_contrato_api(contrato_api):
        reservation = contrato_api.get("reservation") if isinstance(contrato_api.get("reservation"), dict) else {}
        for origem in (contrato_api, reservation):
            for campo in ("statusDescription", "rentAgreementStatus", "statusRentAgreement", "status"):
                valor = origem.get(campo)
                if isinstance(valor, dict):
                    valor = next(
                        (valor.get(chave) for chave in ("description", "name", "label", "value", "status") if valor.get(chave)),
                        "",
                    )
                if str(valor or "").strip():
                    return str(valor).strip()
        return ""

    def consultar_contrato_api(self, contrato, *, retry_auth=True):
        resposta = self._coral_api_json_request(
            "GET",
            f"{CORAL_API_RENT_AGREEMENT_URL}/{quote(str(contrato).strip(), safe='')}",
            retry_auth=retry_auth,
        )
        data = resposta.get("data") if isinstance(resposta, dict) else None
        if not isinstance(data, dict) or not data.get("id"):
            raise RuntimeError(f"Consulta do contrato {contrato} nao retornou data valida.")
        return data

    def _confirmar_invoice_apos_put(self, contrato, valor_str, data_iso):
        try:
            atualizado = self.consultar_contrato_api(contrato)
        except Exception as exc:
            raise ResultadoIndeterminadoRepasseApi(
                "PUT enviado, mas a consulta de confirmacao falhou. Conferir manualmente antes de tentar novamente."
            ) from exc
        return contrato_possui_invoice(atualizado, valor_str, data_iso)

    def lancar_repasse(self, contrato, valor_str, contrato_api=None):
        contrato_api = contrato_api or self.consultar_contrato_api(contrato)
        data_iso = data_repasse_para_iso(self.data_repasse_var.get())

        if contrato_possui_invoice(contrato_api, valor_str, data_iso):
            self.escrever_log(
                f"API Coral: boleto de R$ {valor_str} na data informada ja existe em {contrato}; nenhuma duplicacao foi feita."
            )
            return True

        search_id = f"CORAL-{int(time.time() * 1000)}"
        optionals = montar_opcionais_formulario(contrato_api)
        coupons = montar_cupons_formulario(contrato_api, search_id)
        self.escrever_log(f"API Coral: validando calculo do contrato {contrato}.")
        self._coral_api_json_request(
            "POST",
            CORAL_API_PAYMENT_URL,
            payload=montar_payload_calculo_pagamento(
                contrato_api, search_id=search_id, optionals=optionals, coupons=coupons
            ),
        )

        payload_put = montar_payload_atualizacao_contrato(
            contrato_api,
            valor_str,
            data_iso,
            search_id=search_id,
            optionals=optionals,
            coupons=coupons,
        )
        self.escrever_log(
            f"API Coral: incluindo boleto de R$ {valor_str} em {contrato}. O PUT financeiro sera enviado uma unica vez."
        )
        try:
            resposta = self._coral_api_json_request(
                "PUT",
                CORAL_API_RENT_AGREEMENT_URL,
                payload=payload_put,
                retry_auth=False,
                allow_http_error_json=True,
            )
        except FalhaTransporteCoralApi:
            self.escrever_log("API Coral: resposta do PUT nao chegou; consultando o contrato antes de decidir.")
            if self._confirmar_invoice_apos_put(contrato, valor_str, data_iso):
                self.escrever_log("API Coral: boleto confirmado pela consulta posterior.")
                return True
            raise ResultadoIndeterminadoRepasseApi(
                "Resposta do PUT foi perdida e o boleto nao apareceu na verificacao. Nao repetir automaticamente; conferir manualmente."
            )

        http_status = int(resposta.get("_http_status", 0) or 0)
        if http_status >= 400:
            detalhe = resumir_erro_api(resposta)
            raise FalhaFinanceiraNaoRepetivel(
                f"PUT financeiro recusado pelo Coral ({http_status}: {detalhe}). Nao houve nova tentativa automatica."
            )

        if self._confirmar_invoice_apos_put(contrato, valor_str, data_iso):
            self.escrever_log(f"API Coral: boleto confirmado com sucesso no contrato {contrato}.")
            return True
        raise ResultadoIndeterminadoRepasseApi(
            "PUT retornou sucesso, mas o boleto nao foi localizado na confirmacao. Conferir manualmente antes de repetir."
        )

    def lancar_repasse_tela(self, contrato, valor_str):
        try:
            # Menu Acoes
            self.clicar_seguro(
                By.XPATH,
                '/html/body/foco-app/div[1]/foco-rent-agreement-home/div/ngb-tabset/div/div/div/div/foco-rent-agreement-list/div/div/div[3]/table/tbody/tr/td[8]/div/div/button',
                "Menu Acoes"
            )
            time.sleep(PAUSA_CURTA)

            # Editar
            self.clicar_seguro(
                By.XPATH,
                '/html/body/foco-app/div[1]/foco-rent-agreement-home/div/ngb-tabset/div/div/div/div/foco-rent-agreement-list/div/div/div[3]/table/tbody/tr/td[8]/div/div/div/button[1]',
                "Editar contrato"
            )
            time.sleep(PAUSA_MEDIA)

            # Verificacao de pop-up de CPF
            xpath_popup_cadastro = '/html/body/ngb-modal-window/div/div/foco-confirm-modal'
            ja_esta_em_pagamentos = False

            if self.elemento_existe(By.XPATH, xpath_popup_cadastro, timeout=8):
                self.escrever_log("⚠️ Pop-up de cadastro pendente detectado -> Caminho secundario")
                self.clicar_seguro(By.XPATH, f'{xpath_popup_cadastro}/div[3]/button[2]', "Botao 'Sim'")
                time.sleep(PAUSA_MEDIA)

                for i in range(1, 5):
                    btn_xpath = '/html/body/foco-app/div[1]/foco-rent-agreement-edit/div/div[3]/div/div/div[2]/button'
                    if i == 2:
                        btn_xpath += '[3]'
                    elif i >= 3:
                        btn_xpath += '[2]'
                    self.clicar_seguro(By.XPATH, btn_xpath, f"Avancar {i}/4")
                    time.sleep(PAUSA_MEDIA)

                ja_esta_em_pagamentos = True
                self.escrever_log("✅ Caminho secundario concluido (ja na aba Pagamentos)")
            else:
                self.escrever_log("✅ Sem pop-up. Caminho normal.")

            if not ja_esta_em_pagamentos:
                self.escrever_log(f"⏳ Aguardando a aba Pagamentos ficar realmente clicavel (ate {TIMEOUT_PAGAMENTOS}s)...")
                self.clicar_seguro(
                    By.XPATH,
                    XPATH_ABA_PAGAMENTOS,
                    "Aba Pagamentos",
                    timeout=TIMEOUT_PAGAMENTOS
                )
                time.sleep(PAUSA_MEDIA)

            # Preenchimento (Boleto + Data + Valor)
            self.clicar_seguro(
                By.XPATH,
                '/html/body/foco-app/div[1]/foco-rent-agreement-edit/div/div[2]/div[6]/foco-rent-agreement-payment/div/div[2]/div/div[2]/div[1]/div[1]/button[4]',
                "Boleto"
            )
            time.sleep(PAUSA_CURTA)

            self.digitar_seguro(
                By.XPATH,
                '/html/body/foco-app/div[1]/foco-rent-agreement-edit/div/div[2]/div[6]/foco-rent-agreement-payment/div/div[2]/div/div[2]/div[6]/div/div[1]/foco-form-date/div/foco-date/div/input[1]',
                self.data_repasse_var.get(),
                "Data"
            )
            time.sleep(PAUSA_CURTA)

            self.digitar_seguro(
                By.XPATH,
                '/html/body/foco-app/div[1]/foco-rent-agreement-edit/div/div[2]/div[6]/foco-rent-agreement-payment/div/div[2]/div/div[2]/div[6]/div/div[2]/foco-form-input/div/div[1]/input',
                valor_str,
                "Valor"
            )
            time.sleep(PAUSA_MEDIA)

            # Efetuar pagamento (tenta XPATH_EFETUAR_PAGAMENTO div[16] com fallback div[15])
            try:
                self.clicar_seguro(By.XPATH, XPATH_EFETUAR_PAGAMENTO, "Efetuar pagamento", timeout=12)
            except Exception:
                self.clicar_seguro(
                    By.XPATH,
                    '/html/body/foco-app/div[1]/foco-rent-agreement-edit/div/div[2]/div[6]/foco-rent-agreement-payment/div/div[2]/div/div[2]/div[15]/button',
                    "Efetuar pagamento (fallback)"
                )
            time.sleep(PAUSA_MEDIA)

            self.clicar_seguro(
                By.XPATH,
                '/html/body/foco-app/div[1]/foco-rent-agreement-edit/div/div[3]/div/div/div[2]/button[2]',
                "Concluir"
            )
            time.sleep(PAUSA_MEDIA)

            self.clicar_seguro(
                By.XPATH,
                '/html/body/ngb-modal-window/div/div/foco-confirm-modal/div[3]/button[2]',
                "Atualizar contrato"
            )
            time.sleep(PAUSA_MEDIA)

            fechar_xpath = '/html/body/ngb-modal-window/div/div/foco-reservation-created/div[3]/button'
            if self.elemento_existe(By.XPATH, fechar_xpath, timeout=12):
                self.clicar_seguro(By.XPATH, fechar_xpath, "Fechar")
                time.sleep(PAUSA_MEDIA)
                self.escrever_log(f"✅ Repasse concluido e modal fechado com sucesso -> {contrato}")
                try:
                    self.preparar_tela_contratos_para_proximo_loop()
                except Exception as e:
                    self.escrever_log(f"⚠️ Repasse ja confirmado, mas o retorno para contratos falhou: {e}")
                return True
            else:
                self.escrever_log("⚠️ Modal de sucesso nao apareceu. Tentando fluxo de descarte...")
                self.descartar_evento_e_ir_para_contratos()
                return False

        except Exception as e:
            self.escrever_log(f"❌ Falha critica no lancamento de {contrato}: {e}")
            return False

    def abrir_edicao_contrato_direta(self, contrato):
        url_edicao = montar_url_edicao_contrato(contrato)
        self.escrever_log(f"Abrindo edicao direta do contrato {contrato}: {url_edicao}")
        self.driver.get(url_edicao)
        WebDriverWait(self.driver, TIMEOUT_PADRAO).until(
            EC.presence_of_element_located((By.XPATH, XPATH_ABA_PAGAMENTOS))
        )
        self.escrever_log(f"Tela de edicao aberta diretamente para o contrato {contrato}.")
        return True

    # ====================== PREPARAÇÃO DA TELA (CORRIGIDO) ======================
    def preparar_tela_contratos_para_proximo_loop(self):
        self.escrever_log("🔄 Preparando tela de contratos para o próximo item...")
        try:
            self.driver.get(URL_CORAL_CONTRATOS)
            time.sleep(PAUSA_CURTA)
            self.clicar_seguro(By.XPATH, XPATH_ABA_CONTRATOS, "Aba de Contratos")
            time.sleep(PAUSA_MEDIA)
            self.atualizar_campo_busca()
            self.escrever_log("✅ Tela de contratos pronta para o próximo contrato.")
            return True
        except Exception as e:
            self.escrever_log(f"⚠️ Falha ao preparar tela: {e}")
            raise

    # ====================== OUTROS MÉTODOS ======================
    def filtrar_contratos_aptos(self, df):
        serie_status = df.iloc[:, COLUNAS["status"]].fillna("").str.upper()
        return df[serie_status.str.contains("ABERTO|ATIVO", na=False)].copy()

    def clicar_seguro(self, by, locator, descricao="", timeout=None):
        timeout_final = timeout if timeout is not None else TIMEOUT_ACAO
        try:
            self.escrever_log(f"🖱️ Clicando em '{descricao}' (timeout de {timeout_final}s)...")
            elemento = WebDriverWait(self.driver, timeout_final).until(
                EC.element_to_be_clickable((by, locator))
            )
            self.driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", elemento)
            time.sleep(0.2)
            elemento.click()
            self.escrever_log(f"✅ Clique em '{descricao}' bem-sucedido.")
            return True
        except Exception as e:
            self.escrever_log(f"❌ FALHA ao clicar em '{descricao}': {e}")
            raise

    def digitar_seguro(self, by, locator, texto, descricao=""):
        try:
            self.escrever_log(f"⌨️ Preenchendo '{descricao}' com '{texto}' (timeout de {TIMEOUT_ACAO}s)...")
            campo = WebDriverWait(self.driver, TIMEOUT_ACAO).until(EC.presence_of_element_located((by, locator)))
            self.driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", campo)
            time.sleep(0.2)
            campo.clear()
            campo.send_keys(texto)
            self.escrever_log(f"✅ Campo '{descricao}' preenchido com sucesso.")
            return True
        except Exception as e:
            self.escrever_log(f"❌ FALHA ao digitar em '{descricao}': {e}")
            raise

    def elemento_existe(self, by, locator, timeout=8):
        try:
            WebDriverWait(self.driver, timeout).until(EC.presence_of_element_located((by, locator)))
            return True
        except:
            return False

    def buscar_contrato_seguro(self, contrato):
        self.atualizar_campo_busca()
        self.campo_busca.clear()
        self.campo_busca.send_keys(contrato)
        self.campo_busca.send_keys("\n")
        time.sleep(1.5)
        WebDriverWait(self.driver, 15).until(EC.presence_of_element_located((By.XPATH, f'//td[2][contains(text(), "{contrato}")]')))

    def obter_status_real(self):
        xpath = '/html/body/foco-app/div[1]/foco-rent-agreement-home/div/ngb-tabset/div/div/div/div/foco-rent-agreement-list/div/div/div[3]/table/tbody/tr/td[7]'
        elem = WebDriverWait(self.driver, 10).until(EC.presence_of_element_located((By.XPATH, xpath)))
        return elem.text.strip().upper()

    def abrir_coral(self, relogin=False):
        try:
            if relogin and self.driver is not None:
                try:
                    self.driver.quit()
                except Exception:
                    pass
                self.driver = None
            if relogin and self.chrome_proc is not None and self.chrome_proc.poll() is None:
                try:
                    self.chrome_proc.terminate()
                except Exception:
                    pass
                self.chrome_proc = None

            if self.driver is None:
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
                    "--start-maximized",
                    "--new-window",
                    URL_CORAL_LOGIN,
                ]
                self.escrever_log("Abrindo Chrome local para login no Coral (modo cliques)...")
                self.chrome_proc = subprocess.Popen(cmd, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
                self.escrever_log("Faca o login no Chrome se solicitado; assim que entrar, o robo assume automaticamente.")

                deadline = time.monotonic() + HUMAN_CHECK_AUTH_TIMEOUT_SECONDS
                logged_in = False
                while time.monotonic() < deadline:
                    self.verificar_controle_execucao()
                    if self.chrome_proc.poll() is not None:
                        raise RuntimeError("Navegador fechado antes da conclusao do login no Coral.")
                    try:
                        resp = requests.get(f"http://127.0.0.1:{debug_port}/json/list", timeout=1.5)
                        if resp.status_code == 200:
                            for page in resp.json():
                                if not isinstance(page, dict) or page.get("type") != "page":
                                    continue
                                url = str(page.get("url") or "")
                                if "coral.aluguefoco.com.br" in url.lower() and "/login" not in url.lower():
                                    logged_in = True
                                    break
                            if logged_in:
                                break
                    except Exception:
                        pass
                    time.sleep(0.5)

                if not logged_in:
                    raise RuntimeError("Tempo esgotado aguardando login no Coral.")

                time.sleep(1.0)
                options = Options()
                options.add_experimental_option("debuggerAddress", f"127.0.0.1:{debug_port}")
                try:
                    self.driver = webdriver.Chrome(options=options)
                except Exception:
                    from selenium.webdriver.chrome.service import Service as ChromeService
                    from webdriver_manager.chrome import ChromeDriverManager
                    self.driver = webdriver.Chrome(service=ChromeService(ChromeDriverManager().install()), options=options)

                try:
                    for handle in self.driver.window_handles:
                        self.driver.switch_to.window(handle)
                        if "coral.aluguefoco.com.br" in str(self.driver.current_url or "").lower():
                            break
                except Exception:
                    pass

            self.preparar_tela_contratos_para_proximo_loop()
            self.escrever_log("✅ Coral pronto para lancamentos (modo cliques).")
            return True
        except ParadaSolicitada:
            raise
        except Exception as e:
            self.escrever_log(f"❌ Erro ao abrir o Coral: {e}")
            return False

    def atualizar_campo_busca(self):
        self.campo_busca = WebDriverWait(self.driver, 15).until(
            EC.presence_of_element_located((By.XPATH, XPATH_CAMPO_BUSCA_CONTRATOS))
        )
        return self.campo_busca

    def descartar_evento_e_ir_para_contratos(self):
        self.escrever_log("⚠️ Executando descarte e retorno para contratos...")
        self.clicar_seguro(By.XPATH, '/html/body/foco-app/div[1]/div/ul/li[5]/a/i', "Menu Contratos para descarte")
        time.sleep(PAUSA_CURTA)
        self.clicar_seguro(By.XPATH, '/html/body/ngb-modal-window/div/div/foco-discard-event-modal/div[3]/button[1]', "Confirmar descarte")
        time.sleep(PAUSA_MEDIA)
        self.preparar_tela_contratos_para_proximo_loop()

    def criar_arquivo_relatorio_parcial(self):
        try:
            base_dir = Path(self.caminho_planilha.get()).parent if self.caminho_planilha.get() else Path.cwd()
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            nome_arquivo = f"Relatorio_Parcial_Repasse_{timestamp}.xlsx"
            caminho_arquivo = base_dir / nome_arquivo
            pd.DataFrame(columns=["CONTRATOS_LANCADOS", "CONTRATOS_COM_ERRO", "CONTRATOS_IGNORADOS"]).to_excel(caminho_arquivo, index=False)
            self.escrever_log(f"📄 Arquivo de relatório parcial criado: {caminho_arquivo}")
            return str(caminho_arquivo)
        except Exception as e:
            self.escrever_log(f"❌ Erro ao criar relatório parcial: {e}")
            return None

    def salvar_relatorio_parcial(self):
        if not self.caminho_relatorio_parcial:
            return
        try:
            max_len = max(len(self.contratos_lancados), len(self.contratos_com_erro), len(self.contratos_ignorados), 1)
            df = pd.DataFrame({
                "CONTRATOS_LANCADOS": self.contratos_lancados + [""] * (max_len - len(self.contratos_lancados)),
                "CONTRATOS_COM_ERRO": self.contratos_com_erro + [""] * (max_len - len(self.contratos_com_erro)),
                "CONTRATOS_IGNORADOS": self.contratos_ignorados + [""] * (max_len - len(self.contratos_ignorados))
            })
            df.to_excel(self.caminho_relatorio_parcial, index=False)
        except:
            pass

    def validar_e_normalizar_valor(self, valor_str):
        valor = valor_str.strip().replace("R$", "").replace(" ", "")
        if not valor or valor.lower() == "nan":
            return False, None
        if "," in valor:
            valor = valor.replace(",", ".")
        try:
            numero = float(valor)
            return True, f"{numero:.2f}"
        except:
            return False, None

    def escrever_log(self, mensagem):
        horario = datetime.now().strftime("%H:%M:%S")
        self.root.after(0, self._escrever_log_safe, f"[{horario}] {mensagem}\n")

    def _escrever_log_safe(self, texto):
        self.log_text.configure(state="normal")
        self.log_text.insert("end", texto)
        self.log_text.see("end")
        self.log_text.configure(state="disabled")

    def limpar_log(self):
        self.log_text.configure(state="normal")
        self.log_text.delete("1.0", "end")
        self.log_text.configure(state="disabled")

    def atualizar_contador(self):
        self.root.after(0, lambda: self.label_contador.configure(text=f"Aptos: {self.total_aptos}"))

    def atualizar_labels_resultados(self):
        self.root.after(0, self._atualizar_labels_resultados_safe)

    def _atualizar_labels_resultados_safe(self):
        self.label_lancados.configure(text=f"Lancados: {self.lancados}")
        self.label_ignorados.configure(text=f"Ignorados: {self.ignorados}")
        self.label_erros.configure(text=f"Erros: {self.erros}")

    def atualizar_progresso_processamento(self):
        self.root.after(0, self._atualizar_progresso_safe)

    def _atualizar_progresso_safe(self):
        if self.total_aptos > 0:
            percent = (self.atual / self.total_aptos) * 100
            self.progresso.set(percent)
            self.progressbar.set(percent / 100)
            self.label_status.configure(text=f"{self.atual}/{self.total_aptos} - Em andamento")

    def colocar_data_hoje(self):
        self.data_repasse_var.set(datetime.now().strftime("%d/%m/%Y"))

    def selecionar_planilha(self):
        arquivo = filedialog.askopenfilename(filetypes=[("Excel", "*.xlsx *.xls")])
        if arquivo:
            self.caminho_planilha.set(arquivo)
            self.escrever_log(f"Planilha selecionada: {os.path.basename(arquivo)}")
            self.carregar_abas_e_contar()

    def carregar_abas_e_contar(self):
        try:
            xl = pd.ExcelFile(self.caminho_planilha.get())
            self.combo_abas["values"] = xl.sheet_names
            if xl.sheet_names:
                self.combo_abas.current(0)
                self.aba_selecionada.set(xl.sheet_names[0])
            self.contar_contratos_aptos()
        except Exception as e:
            messagebox.showerror("Erro", str(e))

    def contar_contratos_aptos(self):
        try:
            aba = self.aba_selecionada.get() if self.aba_selecionada.get() else 0
            df_temp = pd.read_excel(self.caminho_planilha.get(), sheet_name=aba, dtype=str)
            df_temp = self.filtrar_contratos_aptos(df_temp)
            self.total_aptos = len(df_temp)
            self.atualizar_contador()
        except Exception as e:
            self.escrever_log(f"⚠️ Não foi possível contar contratos aptos: {e}")

    def mostrar_resumo_final(self):
        def montar_lista(lista, limite=20):
            if not lista:
                return "Nenhum"
            if len(lista) <= limite:
                return "\n".join(f"- {item}" for item in lista)
            exibidos = "\n".join(f"- {item}" for item in lista[:limite])
            restantes = len(lista) - limite
            return f"{exibidos}\n- ... e mais {restantes} item(ns)"

        caminho_relatorio_txt = self.caminho_relatorio_final if self.caminho_relatorio_final else "Não foi possível gerar"
        resumo = (
            f"Processamento concluído.\n\n"
            f"Total aptos: {self.total_aptos}\n"
            f"Lançados: {self.lancados}\n"
            f"Ignorados: {self.ignorados}\n"
            f"Erros: {self.erros}\n\n"
            f"RELATÓRIO EXCEL:\n"
            f"{caminho_relatorio_txt}\n\n"
            f"CONTRATOS LANÇADOS:\n"
            f"{montar_lista(self.contratos_lancados)}\n\n"
            f"CONTRATOS COM ERRO:\n"
            f"{montar_lista(self.contratos_com_erro)}"
        )
        self.root.after(0, lambda: messagebox.showinfo("Resumo final do processamento", resumo))


# ====================== VALIDAÇÃO REMOTA + PING ======================
def registrar_abertura():
    try:
        url = "https://docs.google.com/forms/d/e/1FAIpQLScmxNbTO-vXw0LEOKIyEhSpIl9aTbw8x5hnEI5VY2eVMRh5gQ/formResponse"
        data = {"entry.846583903": getpass.getuser(), "entry.1509395143": datetime.now().strftime("%d/%m/%Y %H:%M:%S")}
        requests.post(url, data=data, timeout=5)
    except:
        pass

def verificar_chave():
    try:
        r = requests.get(URL_VALIDACAO, timeout=10)
        return r.text.strip().upper() == "ATIVO"
    except:
        return True


if __name__ == "__main__":
    root = tk.Tk()
    app = AppRepasse(root)
    root.mainloop()
