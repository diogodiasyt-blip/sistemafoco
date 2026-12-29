"""Modulo de automacao para bloqueio de clientes inadimplentes no Coral via API REST.

Le a planilha de faturamento PF (Excel ou CSV), filtra contratos com STATUS APROVADO,
pesquisa o cliente pelo CPF no Coral e:
- Se já estiver com classificacao BAD ou 404, marca como JA BLOQUEADO.
- Se estiver com outra classificacao, atualiza para BAD, criticidade 5,
  motivo 139 (Inadimplente), valor do contrato em negativeBalance e
  adiciona o numero do contrato no historico de observacoes (comments).
- Gera relatorio detalhado em Excel com o status de cada cliente.
"""

from __future__ import annotations

import csv
from dataclasses import dataclass, field
from datetime import datetime
import json
import os
from pathlib import Path
import queue
import re
import sys
import threading
import time
from typing import Any, Dict, List, Optional, Tuple
from tkinter import filedialog, messagebox

import customtkinter as ctk
import pandas as pd
from PIL import Image
import requests

try:
    import keyring
except ImportError:  # pragma: no cover
    keyring = None


APP_TITLE = "Robo de Bloqueio de Clientes no Coral"
APP_VERSION = "1.0.0"
APP_GEOMETRY = "1180x760"

APP_CREDENTIAL_SERVICE = "SistemaFOCO"
CREDENTIAL_MODULE_KEY = "bloqueio_clientes_coral"

CORAL_API_BASE_URL = os.environ.get(
    "CORAL_API_BASE_URL", "https://servicescoral.aluguefoco.com.br"
).rstrip("/")
CORAL_API_LOGIN_URL = f"{CORAL_API_BASE_URL}/api/auth/login"
CORAL_API_CUSTOMER_URL = f"{CORAL_API_BASE_URL}/api/pricing/rates/rental-rate/customer"
CORAL_API_HTTP_TIMEOUT_SECONDS = int(os.environ.get("CORAL_API_HTTP_TIMEOUT_SECONDS", "30"))

CLASSIFICATION_BAD_ID = 3
CLASSIFICATION_404_ID = 2
REASON_INADIMPLENTE_ID = 139
CRITICALITY_LEVEL_BLOCKED = 5

STATUS_BLOQUEADO_SUCESSO = "BLOQUEADO COM SUCESSO"
STATUS_JA_BLOQUEADO_BAD = "JA BLOQUEADO (BAD)"
STATUS_JA_BLOQUEADO_404 = "JA BLOQUEADO (404)"
STATUS_NAO_LOCALIZADO = "NAO LOCALIZADO NO CORAL"
STATUS_ERRO_API = "ERRO API CORAL"
STATUS_IGNORADO = "IGNORADO"

EXCEL_COLUMN_ALIASES: Dict[str, set[str]] = {
    "CPF": {"CPF", "DOCUMENTO", "DOC", "CPF/CNPJ", "NUMERO DOCUMENTO"},
    "CONTRATO": {
        "CONTRATO",
        "COD CONTRATO",
        "CÓD CONTRATO",
        "CODIGO CONTRATO",
        "CÓDIGO CONTRATO",
        "NUMERO CONTRATO",
        "Nº CONTRATO",
    },
    "STATUS": {
        "STATUS",
        "FATURAMENTO_STATUS",
        "STATUS FATURAMENTO",
        "FATURAMENTO",
        "APROVACAO FATURAMENTO",
        "APROVAÇÃO FATURAMENTO",
    },
    "VALOR": {"VALOR", "VALOR TOTAL", "VALOR A FATURAR", "VALOR FATURADO"},
}

EXCEL_OPTIONAL_COLUMN_ALIASES: Dict[str, set[str]] = {
    "CLIENTE": {"CLIENTE", "NOME", "NOME CLIENTE", "LOCATARIO", "LOCATÁRIO"},
    "LOJA": {"LOJA", "AGENCIA", "AGÊNCIA", "FILIAL"},
    "MOTIVO": {"MOTIVO", "MOTIVO AVARIA"},
    "TOTVS": {"TOTVS", "FATURA", "NUMERO FATURA", "N FATURA"},
    "ORIGEM": {"ORIGEM"},
    "MODALIDADE": {"MODALIDADE"},
}


def _clean_cell_text(value: Any) -> str:
    if value is None:
        return ""
    try:
        if pd.isna(value):
            return ""
    except Exception:
        pass
    text = str(value).strip()
    if text.upper() in {"NAN", "NONE", "NULL", "<NA>", "NAT"}:
        return ""
    return text


def _normalize_header(header: Any) -> str:
    text = str(header).strip().upper()
    replacements = {
        "Á": "A",
        "À": "A",
        "Ã": "A",
        "Â": "A",
        "É": "E",
        "Ê": "E",
        "Í": "I",
        "Ó": "O",
        "Ô": "O",
        "Õ": "O",
        "Ú": "U",
        "Ç": "C",
    }
    for orig, rep in replacements.items():
        text = text.replace(orig, rep)
    return re.sub(r"\s+", " ", text)


def _normalize_cpf_digits(value: Any) -> str:
    cleaned = _clean_cell_text(value)
    if not cleaned:
        return ""
    digits = re.sub(r"\D", "", cleaned)
    # Ignora passaportes/documentos alfanumericos
    if re.search(r"[A-Za-z]", cleaned):
        return ""
    if digits and len(digits) <= 11:
        return digits.zfill(11)
    return digits


def _parse_money_value(value: Any) -> Optional[float]:
    if value is None:
        return None
    try:
        if pd.isna(value):
            return None
    except Exception:
        pass
    if isinstance(value, (int, float)):
        return float(value)
    text = _clean_cell_text(value)
    if not text:
        return None
    cleaned = text.replace("R$", "").replace("\xa0", "").replace(" ", "").strip()
    cleaned = "".join(ch for ch in cleaned if ch.isdigit() or ch in {",", ".", "-", "+"})
    if not cleaned or cleaned in {"-", "+", ".", ","}:
        return None
    if "," in cleaned and "." in cleaned:
        if cleaned.rfind(",") > cleaned.rfind("."):
            cleaned = cleaned.replace(".", "").replace(",", ".")
        else:
            cleaned = cleaned.replace(",", "")
    elif "," in cleaned:
        cleaned = cleaned.replace(".", "").replace(",", ".")
    try:
        return float(cleaned)
    except Exception:
        return None


@dataclass
class WorkbookContext:
    source_path: Path
    dataframe: pd.DataFrame
    normalized_columns: Dict[str, str]


def _detect_csv_delimiter(path: Path) -> str:
    try:
        with open(path, "r", encoding="utf-8-sig", errors="replace") as f:
            sample = "".join(f.readline() for _ in range(5))
        dialect = csv.Sniffer().sniff(sample, delimiters=";,|\t,")
        return dialect.delimiter
    except Exception:
        return ","


def _read_csv_dataframe(path: Path) -> pd.DataFrame:
    delimiter = _detect_csv_delimiter(path)
    for enc in ("utf-8-sig", "utf-8", "latin-1", "cp1252"):
        try:
            return pd.read_csv(
                path,
                sep=delimiter,
                encoding=enc,
                dtype=str,
                keep_default_na=False,
            )
        except Exception:
            continue
    return pd.read_csv(path, sep=delimiter, dtype=str, keep_default_na=False)


def _select_primary_billing_dataframe(excel_file: pd.ExcelFile) -> Tuple[str, pd.DataFrame]:
    sheet_scores: List[Tuple[int, str, pd.DataFrame]] = []
    for sheet_name in excel_file.sheet_names:
        try:
            df = excel_file.parse(sheet_name, dtype=str, keep_default_na=False)
        except Exception:
            continue
        norm_cols = {_normalize_header(c) for c in df.columns}
        score = 0
        for canonical, aliases in EXCEL_COLUMN_ALIASES.items():
            if any(_normalize_header(a) in norm_cols for a in aliases):
                score += 10
        sheet_scores.append((score, sheet_name, df))

    if not sheet_scores:
        raise ValueError("Nenhuma aba valida encontrada na planilha.")

    sheet_scores.sort(key=lambda item: item[0], reverse=True)
    return sheet_scores[0][1], sheet_scores[0][2]


def load_workbook(path: str | Path) -> WorkbookContext:
    source = Path(path)
    if not source.exists():
        raise FileNotFoundError(f"Arquivo nao encontrado: {source}")

    suffix = source.suffix.lower()
    if suffix == ".csv":
        df = _read_csv_dataframe(source)
    elif suffix in {".xlsx", ".xlsm", ".xls"}:
        with pd.ExcelFile(source) as excel_file:
            _, df = _select_primary_billing_dataframe(excel_file)
    else:
        raise ValueError(f"Formato nao suportado: {suffix}. Utilize .xlsx, .xlsm, .xls ou .csv.")

    normalized_cols: Dict[str, str] = {}
    actual_columns = list(df.columns)
    for col in actual_columns:
        norm = _normalize_header(col)
        matched = False
        for canonical, aliases in EXCEL_COLUMN_ALIASES.items():
            if norm in {_normalize_header(a) for a in aliases} and canonical not in normalized_cols.values():
                normalized_cols[col] = canonical
                matched = True
                break
        if matched:
            continue
        for canonical, aliases in EXCEL_OPTIONAL_COLUMN_ALIASES.items():
            if norm in {_normalize_header(a) for a in aliases} and canonical not in normalized_cols.values():
                normalized_cols[col] = canonical
                break

    df = df.rename(columns=normalized_cols)
    return WorkbookContext(source_path=source, dataframe=df, normalized_columns=normalized_cols)


def validate_workbook(context: WorkbookContext) -> List[str]:
    errors: List[str] = []
    missing_required = [col for col in EXCEL_COLUMN_ALIASES if col not in context.dataframe.columns]
    if missing_required:
        errors.append(f"Colunas obrigatorias ausentes na planilha: {', '.join(missing_required)}")
    return errors


def prepare_rows(context: WorkbookContext) -> Tuple[pd.DataFrame, pd.DataFrame]:
    df = context.dataframe.copy()
    if df.empty:
        return df, pd.DataFrame()

    for col in ("CPF", "CONTRATO", "STATUS"):
        if col in df.columns:
            df[col] = df[col].apply(_clean_cell_text)

    if "VALOR" in df.columns:
        df["VALOR_NUM"] = df["VALOR"].apply(_parse_money_value)
    else:
        df["VALOR_NUM"] = None

    df["CPF_DIGITS"] = df["CPF"].apply(_normalize_cpf_digits)

    status_series = df["STATUS"].astype(str).str.strip().str.upper()

    motivos_rejeicao = []
    for idx, row in df.iterrows():
        st = status_series.loc[idx]
        cpf_clean = row["CPF"]
        cpf_num = row["CPF_DIGITS"]
        valor_num = row["VALOR_NUM"]
        contrato = row["CONTRATO"]

        if st != "APROVADO":
            motivos_rejeicao.append(f"Status diferente de APROVADO: {st or 'VAZIO'}")
        elif not contrato:
            motivos_rejeicao.append("Numero do contrato ausente")
        elif not cpf_clean:
            motivos_rejeicao.append("Documento ausente")
        elif not cpf_num or len(cpf_num) != 11:
            motivos_rejeicao.append(f"Documento invalido ou passaporte ({cpf_clean})")
        elif valor_num is None or valor_num <= 0:
            motivos_rejeicao.append(f"Valor zerado ou invalido ({row.get('VALOR', '')})")
        else:
            motivos_rejeicao.append("")

    df["MOTIVO_REJEICAO"] = motivos_rejeicao
    is_apt = df["MOTIVO_REJEICAO"] == ""

    apt = df[is_apt].copy()
    rejected = df[~is_apt].copy()
    return apt, rejected


def save_report_workbook(
    context: WorkbookContext,
    results_df: pd.DataFrame,
    output_path: Optional[Path] = None,
) -> Path:
    if output_path is None:
        stem = context.source_path.stem
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        output_path = context.source_path.parent / f"{stem}_relatorio_bloqueio_{ts}.xlsx"

    output_path.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        results_df.to_excel(writer, sheet_name="Bloqueio Coral", index=False)
    return output_path


def build_customer_block_payload(item: dict, contrato: str, valor: float) -> dict:
    """Constroi o payload PUT de bloqueio com base nos dados reais retornados pelo Coral."""
    customer_id = str(item.get("id") or "").strip()
    prev_comments = str(item.get("comments") or "").strip()
    contrato_str = str(contrato).strip()

    if not prev_comments:
        new_comments = f"{contrato_str}\n"
    elif contrato_str in prev_comments:
        new_comments = f"{prev_comments}\n"
    else:
        new_comments = f"{prev_comments}\n{contrato_str}\n"

    country_obj = item.get("country")
    country_id = country_obj.get("id") if isinstance(country_obj, dict) else (country_obj or 31)

    state_obj = item.get("state")
    state_id = state_obj.get("id") if isinstance(state_obj, dict) else state_obj

    city_obj = item.get("city")
    city_id = city_obj.get("id") if isinstance(city_obj, dict) else city_obj

    nat_obj = item.get("customerNationality")
    if isinstance(nat_obj, dict):
        nat_id = nat_obj.get("id") or 31
    elif nat_obj:
        nat_id = nat_obj
    else:
        nat_id = 31

    return {
        "id": customer_id,
        "type": item.get("type") or "person",
        "numberComplaints": item.get("numberComplaints") or 0,
        "criticalityLevel": CRITICALITY_LEVEL_BLOCKED,
        "classification": {"id": CLASSIFICATION_BAD_ID},
        "allow_contract": False,
        "customerCountryIso": item.get("customerCountryIso") or "BRA",
        "useInternationalDocument": bool(item.get("useInternationalDocument", False)),
        "companyCountryIso": item.get("companyCountryIso") or "",
        "email": item.get("email") or "",
        "phone1": item.get("phone1") or "",
        "phone2": item.get("phone2") or "",
        "phoneAcceptWhatsapp": bool(item.get("phoneAcceptWhatsapp", False)),
        "cep": item.get("cep") or "",
        "addressStreet": item.get("addressStreet") or "",
        "number": item.get("number") or "",
        "complement": item.get("complement"),
        "neighborhood": item.get("neighborhood") or "",
        "country": {"id": country_id} if country_id else None,
        "state": {"id": state_id} if state_id else None,
        "city": {"id": city_id} if city_id else None,
        "breakdownCount": item.get("breakdownCount") or 0,
        "fineCount": item.get("fineCount") or 0,
        "disabled": bool(item.get("disabled", False)),
        "rentDays": item.get("rentDays") or [],
        "customerNationality": nat_id,
        "documentNumber": item.get("documentNumber") or "",
        "passport": item.get("passport") or "",
        "birthDate": item.get("birthDate"),
        "pidRegistrationNumber": item.get("pidRegistrationNumber") or "",
        "customerAlias": item.get("customerAlias") or item.get("alias") or "",
        "customerName": item.get("customerName") or item.get("name") or "",
        "driverLicense": item.get("driverLicense") or "",
        "driverLicenseIssueDate": item.get("driverLicenseIssueDate"),
        "driverLicenseValidateDate": item.get("driverLicenseValidateDate"),
        "reason": REASON_INADIMPLENTE_ID,
        "negativeBalance": round(float(valor), 2),
        "comments": new_comments,
    }


class CoralCustomerBlocker:
    """Cliente de API para buscar e bloquear clientes no Coral."""

    def __init__(
        self,
        username: str,
        password: str,
        logger=None,
        session: Optional[requests.Session] = None,
    ):
        self.username = username.strip()
        self.password = password.strip()
        self.logger = logger or (lambda msg: None)
        self.session = session or requests.Session()
        self.token: str = ""

    def log(self, message: str) -> None:
        self.logger(message)

    def login(self, force: bool = False) -> str:
        if self.token and not force:
            return self.token
        prev_token = self.token if force else ""
        if self.username and self.password:
            self.log(f"Autenticando usuario '{self.username}' no Coral API...")
            url = CORAL_API_LOGIN_URL
            resp = self.session.post(
                url,
                json={"login": self.username, "password": self.password},
                timeout=CORAL_API_HTTP_TIMEOUT_SECONDS,
                headers={
                    "Accept": "application/json, text/plain, */*",
                    "Content-Type": "application/json",
                },
            )
            if resp.status_code == 200:
                data = resp.json().get("data") or {}
                token = str(data.get("token") or "").strip()
                if not token:
                    raise RuntimeError("API do Coral nao retornou token de acesso valido.")
                self.token = token
                self.log("Autenticacao no Coral confirmada com sucesso.")
                return token
            if not _coral_is_human_check(resp.status_code, resp.text):
                raise RuntimeError(f"Falha de autenticacao Coral (HTTP {resp.status_code}): {resp.text}")
        else:
            self.log("Usuario/senha nao preenchidos; iniciando login assistido no navegador...")

        sess = _coral_autenticar_navegador(log=self.log, previous_token=prev_token)
        self.token = str(sess["token"]).strip()
        if sess.get("user_agent"):
            self._user_agent = str(sess["user_agent"]).strip()
        for ck_name, ck_val in (sess.get("cookies") or {}).items():
            self.session.cookies.set(ck_name, ck_val, domain=".aluguefoco.com.br")
        self.log("Autenticacao assistida no Coral confirmada com sucesso.")
        return self.token

    def _headers(self) -> dict:
        token = self.login()
        hdrs = {
            "Accept": "application/json, text/plain, */*",
            "Content-Type": "application/json",
            "Origin": "https://coral.aluguefoco.com.br",
            "Referer": "https://coral.aluguefoco.com.br/",
            "Authorization": f"Bearer {token}",
        }
        if getattr(self, "_user_agent", ""):
            hdrs["User-Agent"] = self._user_agent
        return hdrs

    def search_customer_by_cpf(self, cpf: str) -> Optional[dict]:
        cpf_clean = re.sub(r"\D", "", str(cpf).strip())
        if not cpf_clean:
            return None

        url = f"{CORAL_API_CUSTOMER_URL}?take=10&skip=0&customer={cpf_clean}&orderBy=alias&orderBySort=ASC"
        resp = self.session.get(url, headers=self._headers(), timeout=CORAL_API_HTTP_TIMEOUT_SECONDS)
        if resp.status_code == 401:
            self.log("Sessao Coral expirou (401); renovando autenticacao...")
            self.login(force=True)
            resp = self.session.get(url, headers=self._headers(), timeout=CORAL_API_HTTP_TIMEOUT_SECONDS)
        if resp.status_code != 200:
            raise RuntimeError(f"Erro ao consultar cliente (HTTP {resp.status_code}): {resp.text}")

        data = resp.json().get("data") or {}
        items = data.get("items") or []
        if not items:
            return None

        for item in items:
            doc = re.sub(r"\D", "", str(item.get("documentNumber") or ""))
            if doc == cpf_clean:
                return item

        # Se nao achou match exato no doc, retorna o primeiro item se houver apenas um
        if len(items) == 1:
            return items[0]
        return None

    def block_customer(self, item: dict, contrato: str, valor: float) -> Tuple[bool, str]:
        customer_id = str(item.get("id") or "").strip()
        if not customer_id:
            return False, "ID do cliente ausente no Coral"

        payload = build_customer_block_payload(item, contrato, valor)
        url = f"{CORAL_API_CUSTOMER_URL}/{customer_id}/true"

        resp = self.session.put(
            url,
            json=payload,
            headers=self._headers(),
            timeout=CORAL_API_HTTP_TIMEOUT_SECONDS,
        )
        if resp.status_code in {200, 201}:
            return True, "Bloqueio atualizado no Coral com sucesso"
        return False, f"HTTP {resp.status_code} - {resp.text[:300]}"


class RoboBloqueioClientesCoralApp(ctk.CTk):
    """Interface grafica para o Robo de Bloqueio de Clientes no Coral."""

    PRIMARY_COLOR = "#ef1a14"
    PRIMARY_HOVER = "#c91410"
    DARK_BG = "#121417"
    CARD_BG = "#1a1d24"
    CARD_BORDER = "#2a2e39"
    TEXT_MAIN = "#f3f4f6"
    TEXT_MUTED = "#9ca3af"

    def __init__(self):
        super().__init__()
        self.title(f"{APP_TITLE} v{APP_VERSION}")
        self.geometry(APP_GEOMETRY)
        self.minsize(980, 680)
        ctk.set_appearance_mode("dark")

        self.username_var = ctk.StringVar()
        self.password_var = ctk.StringVar()
        self.file_path_var = ctk.StringVar()
        self.status_var = ctk.StringVar(value="Aguardando carregamento da planilha.")

        self.worker_thread: Optional[threading.Thread] = None
        self.pause_event = threading.Event()
        self.stop_event = threading.Event()
        self.pause_event.set()

        self.context: Optional[WorkbookContext] = None
        self.apt_df: pd.DataFrame = pd.DataFrame()
        self.rejected_df: pd.DataFrame = pd.DataFrame()

        self.log_queue: queue.Queue = queue.Queue()
        self.metrics = {
            "total": 0,
            "apt": 0,
            "processed": 0,
            "blocked": 0,
            "already_blocked": 0,
            "not_found": 0,
            "errors": 0,
        }

        self._build_ui()
        self._load_saved_credentials()
        self.after(100, self._process_log_queue)

    def _credential_key(self, suffix: str) -> str:
        return f"{CREDENTIAL_MODULE_KEY}:{suffix}"

    def _load_saved_credentials(self) -> None:
        if keyring is None:
            return
        try:
            user = keyring.get_password(APP_CREDENTIAL_SERVICE, self._credential_key("usuario")) or ""
            pwd = keyring.get_password(APP_CREDENTIAL_SERVICE, self._credential_key("senha")) or ""
            if user:
                self.username_var.set(user)
            if pwd:
                self.password_var.set(pwd)
        except Exception:
            pass

    def save_credentials(self) -> None:
        if keyring is None:
            messagebox.showwarning("Salvar acesso", "Biblioteca keyring nao disponivel neste ambiente.")
            return
        user = self.username_var.get().strip()
        pwd = self.password_var.get().strip()
        if not user or not pwd:
            messagebox.showwarning("Salvar acesso", "Preencha usuario e senha antes de salvar.")
            return
        try:
            keyring.set_password(APP_CREDENTIAL_SERVICE, self._credential_key("usuario"), user)
            keyring.set_password(APP_CREDENTIAL_SERVICE, self._credential_key("senha"), pwd)
            self.log("Acesso ao Coral salvo com seguranca no cofre do Windows.")
            messagebox.showinfo("Salvar acesso", "Acesso salvo com sucesso.")
        except Exception as exc:
            messagebox.showerror("Salvar acesso", f"Nao foi possivel salvar credenciais:\n{exc}")

    def clear_credentials(self) -> None:
        if keyring is not None:
            for suffix in ("usuario", "senha"):
                try:
                    keyring.delete_password(APP_CREDENTIAL_SERVICE, self._credential_key(suffix))
                except Exception:
                    pass
        self.username_var.set("")
        self.password_var.set("")
        self.log("Acesso ao Coral removido do cofre local.")
        messagebox.showinfo("Limpar acesso", "Acesso removido com sucesso.")

    def log(self, message: str) -> None:
        timestamp = datetime.now().strftime("%H:%M:%S")
        self.log_queue.put(f"[{timestamp}] {message}")

    def _process_log_queue(self) -> None:
        try:
            while True:
                msg = self.log_queue.get_nowait()
                self.log_textbox.insert("end", msg + "\n")
                self.log_textbox.see("end")
        except queue.Empty:
            pass
        self.after(100, self._process_log_queue)

    def _build_ui(self) -> None:
        self.configure(fg_color=self.DARK_BG)

        # Header
        header = ctk.CTkFrame(self, fg_color="transparent")
        header.pack(fill="x", padx=24, pady=(16, 10))

        title_box = ctk.CTkFrame(header, fg_color="transparent")
        title_box.pack(side="left")
        ctk.CTkLabel(
            title_box,
            text="foco,",
            text_color=self.PRIMARY_COLOR,
            font=("Segoe UI", 24, "bold"),
        ).pack(side="left", padx=(0, 6))
        ctk.CTkLabel(
            title_box,
            text="Bloqueio de Clientes no Coral (Inadimplência PF)",
            text_color=self.TEXT_MAIN,
            font=("Segoe UI", 18, "bold"),
        ).pack(side="left")

        ctk.CTkLabel(
            header,
            text=f"v{APP_VERSION}",
            text_color=self.TEXT_MUTED,
            font=("Segoe UI", 12),
        ).pack(side="right")

        main_scroll = ctk.CTkScrollableFrame(self, fg_color="transparent")
        main_scroll.pack(fill="both", expand=True, padx=24, pady=(0, 16))

        # Secao 1: Credenciais Coral
        sec_cred = self._card_section(main_scroll, "1. Acesso ao Coral")
        cred_grid = ctk.CTkFrame(sec_cred, fg_color="transparent")
        cred_grid.pack(fill="x", padx=16, pady=(0, 14))
        cred_grid.grid_columnconfigure((0, 1), weight=1)

        ctk.CTkLabel(cred_grid, text="Usuário Coral", text_color=self.TEXT_MUTED).grid(row=0, column=0, sticky="w", pady=(0, 4))
        ctk.CTkLabel(cred_grid, text="Senha", text_color=self.TEXT_MUTED).grid(row=0, column=1, sticky="w", pady=(0, 4))

        ctk.CTkEntry(
            cred_grid,
            textvariable=self.username_var,
            placeholder_text="usuario.sobrenome",
            height=36,
        ).grid(row=1, column=0, sticky="ew", padx=(0, 8))
        ctk.CTkEntry(
            cred_grid,
            textvariable=self.password_var,
            placeholder_text="••••••••",
            show="*",
            height=36,
        ).grid(row=1, column=1, sticky="ew", padx=(8, 0))

        cred_actions = ctk.CTkFrame(cred_grid, fg_color="transparent")
        cred_actions.grid(row=2, column=0, columnspan=2, sticky="w", pady=(10, 0))
        ctk.CTkButton(
            cred_actions,
            text="Salvar Acesso",
            command=self.save_credentials,
            fg_color="#2b313d",
            hover_color="#373e4d",
            height=30,
            width=130,
        ).pack(side="left", padx=(0, 8))
        ctk.CTkButton(
            cred_actions,
            text="Limpar Acesso",
            command=self.clear_credentials,
            fg_color="#2b313d",
            hover_color="#373e4d",
            height=30,
            width=130,
        ).pack(side="left")

        # Secao 2: Planilha de Faturamento
        sec_file = self._card_section(main_scroll, "2. Planilha de Faturamento PF (.xlsx, .csv)")
        file_box = ctk.CTkFrame(sec_file, fg_color="transparent")
        file_box.pack(fill="x", padx=16, pady=(0, 12))
        file_box.grid_columnconfigure(0, weight=1)

        file_row = ctk.CTkFrame(file_box, fg_color="transparent")
        file_row.pack(fill="x", pady=(0, 8))
        file_row.grid_columnconfigure(0, weight=1)

        ctk.CTkEntry(
            file_row,
            textvariable=self.file_path_var,
            placeholder_text="Selecione o arquivo da planilha...",
            height=38,
            state="readonly",
        ).grid(row=0, column=0, sticky="ew", padx=(0, 10))

        ctk.CTkButton(
            file_row,
            text="Selecionar Arquivo",
            command=self.select_file,
            fg_color=self.PRIMARY_COLOR,
            hover_color=self.PRIMARY_HOVER,
            height=38,
            width=160,
            font=("Segoe UI", 12, "bold"),
        ).grid(row=0, column=1, sticky="e")

        self.summary_label = ctk.CTkLabel(
            file_box,
            text="Nenhum arquivo carregado.",
            text_color=self.TEXT_MUTED,
            font=("Segoe UI", 12),
        )
        self.summary_label.pack(anchor="w")

        # Secao 3: Controles de Execucao
        sec_ctrl = self._card_section(main_scroll, "3. Execução e Controle")
        ctrl_box = ctk.CTkFrame(sec_ctrl, fg_color="transparent")
        ctrl_box.pack(fill="x", padx=16, pady=(0, 14))

        btn_row = ctk.CTkFrame(ctrl_box, fg_color="transparent")
        btn_row.pack(fill="x", pady=(0, 12))

        self.btn_start = ctk.CTkButton(
            btn_row,
            text="Iniciar Bloqueios",
            command=self.start_processing,
            fg_color="#0f8a4b",
            hover_color="#0a6b39",
            height=40,
            width=170,
            font=("Segoe UI", 13, "bold"),
        )
        self.btn_start.pack(side="left", padx=(0, 10))

        self.btn_pause = ctk.CTkButton(
            btn_row,
            text="Pausar",
            command=self.toggle_pause,
            fg_color="#b96a10",
            hover_color="#92540b",
            height=40,
            width=130,
            state="disabled",
            font=("Segoe UI", 12, "bold"),
        )
        self.btn_pause.pack(side="left", padx=(0, 10))

        self.btn_stop = ctk.CTkButton(
            btn_row,
            text="Parar",
            command=self.stop_processing,
            fg_color="#7f1d1d",
            hover_color="#991b1b",
            height=40,
            width=130,
            state="disabled",
            font=("Segoe UI", 12, "bold"),
        )
        self.btn_stop.pack(side="left")

        # Barra de Progresso
        self.progress_bar = ctk.CTkProgressBar(ctrl_box, height=12)
        self.progress_bar.set(0)
        self.progress_bar.pack(fill="x", pady=(4, 6))

        self.metrics_label = ctk.CTkLabel(
            ctrl_box,
            text="Aguardando início...",
            text_color=self.TEXT_MAIN,
            font=("Segoe UI", 12),
        )
        self.metrics_label.pack(anchor="w")

        # Secao 4: Logs
        sec_log = self._card_section(main_scroll, "4. Logs em Tempo Real")
        log_box = ctk.CTkFrame(sec_log, fg_color="transparent")
        log_box.pack(fill="both", expand=True, padx=16, pady=(0, 14))

        self.log_textbox = ctk.CTkTextbox(
            log_box,
            height=180,
            font=("Consolas", 11),
            fg_color="#101216",
            text_color="#e5e7eb",
        )
        self.log_textbox.pack(fill="both", expand=True, pady=(0, 8))

        ctk.CTkButton(
            log_box,
            text="Limpar Logs",
            command=lambda: self.log_textbox.delete("1.0", "end"),
            fg_color="#2b313d",
            hover_color="#373e4d",
            height=28,
            width=110,
        ).pack(anchor="e")

    def _card_section(self, parent, title: str) -> ctk.CTkFrame:
        card = ctk.CTkFrame(parent, fg_color=self.CARD_BG, border_color=self.CARD_BORDER, border_width=1)
        card.pack(fill="x", pady=(0, 14))
        ctk.CTkLabel(
            card,
            text=title,
            text_color=self.TEXT_MAIN,
            font=("Segoe UI", 13, "bold"),
        ).pack(anchor="w", padx=16, pady=(12, 10))
        return card

    def select_file(self) -> None:
        file_path = filedialog.askopenfilename(
            title="Selecione a planilha de faturamento",
            filetypes=[
                ("Planilhas de faturamento", "*.xlsx;*.xlsm;*.xls;*.csv"),
                ("Excel (*.xlsx, *.xlsm, *.xls)", "*.xlsx;*.xlsm;*.xls"),
                ("CSV (*.csv)", "*.csv"),
                ("Todos os arquivos", "*.*"),
            ],
        )
        if not file_path:
            return

        try:
            self.file_path_var.set(file_path)
            self.log(f"Carregando planilha: {file_path}")
            ctx = load_workbook(file_path)
            errors = validate_workbook(ctx)
            if errors:
                msg = "\n".join(errors)
                self.log(f"Erro de validacao: {msg}")
                messagebox.showerror("Planilha Invalida", msg)
                return

            apt, rejected = prepare_rows(ctx)
            self.context = ctx
            self.apt_df = apt
            self.rejected_df = rejected

            total = len(ctx.dataframe)
            total_apt = len(apt)
            total_rej = len(rejected)

            summary_text = (
                f"Total de linhas: {total} | Aprovados aptos para bloqueio: {total_apt} | "
                f"Ignorados/Rejeitados: {total_rej}"
            )
            self.summary_label.configure(text=summary_text, text_color=self.TEXT_MAIN)
            self.log(summary_text)

        except Exception as exc:
            self.log(f"Falha ao carregar planilha: {exc}")
            messagebox.showerror("Erro ao carregar", str(exc))

    def toggle_pause(self) -> None:
        if self.pause_event.is_set():
            self.pause_event.clear()
            self.btn_pause.configure(text="Continuar", fg_color="#0f8a4b", hover_color="#0a6b39")
            self.log("Processamento pausado pelo usuario.")
        else:
            self.pause_event.set()
            self.btn_pause.configure(text="Pausar", fg_color="#b96a10", hover_color="#92540b")
            self.log("Processamento retomado.")

    def stop_processing(self) -> None:
        if self.worker_thread and self.worker_thread.is_alive():
            self.stop_event.set()
            self.pause_event.set()
            self.log("Solicitacao de parada enviada. Aguardando finalizacao da linha atual...")
            self.btn_stop.configure(state="disabled")

    def start_processing(self) -> None:
        user = self.username_var.get().strip()
        pwd = self.password_var.get().strip()
        if not user or not pwd:
            messagebox.showwarning("Acesso", "Preencha usuario e senha do Coral.")
            return

        if self.context is None or self.apt_df.empty:
            messagebox.showwarning("Planilha", "Nenhuma linha apta para bloqueio foi encontrada na planilha.")
            return

        self.btn_start.configure(state="disabled")
        self.btn_pause.configure(state="normal", text="Pausar", fg_color="#b96a10", hover_color="#92540b")
        self.btn_stop.configure(state="normal")
        self.pause_event.set()
        self.stop_event.clear()

        self.worker_thread = threading.Thread(target=self._run_worker, daemon=True)
        self.worker_thread.start()

    def _run_worker(self) -> None:
        user = self.username_var.get().strip()
        pwd = self.password_var.get().strip()
        blocker = CoralCustomerBlocker(username=user, password=pwd, logger=self.log)

        try:
            blocker.login()
        except Exception as exc:
            self.log(f"Erro critico de login no Coral: {exc}")
            self.after(0, lambda: messagebox.showerror("Erro de Login", str(exc)))
            self._reset_buttons()
            return

        total_apt = len(self.apt_df)
        self.metrics = {
            "total": len(self.context.dataframe),
            "apt": total_apt,
            "processed": 0,
            "blocked": 0,
            "already_blocked": 0,
            "not_found": 0,
            "errors": 0,
        }

        # Cria DataFrames para relatorio
        results_rows: List[dict] = []

        # Adiciona primeiro as rejeitadas/ignoradas
        for _, row in self.rejected_df.iterrows():
            row_dict = row.to_dict()
            row_dict["STATUS_BLOQUEIO"] = STATUS_IGNORADO
            row_dict["CLASSIFICACAO_ANTERIOR"] = ""
            row_dict["DETALHE_BLOQUEIO"] = row.get("MOTIVO_REJEICAO", "")
            row_dict["DATA_BLOQUEIO"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            results_rows.append(row_dict)

        self.log(f"Iniciando verificacao e bloqueio de {total_apt} clientes aptos no Coral...")

        for idx, (_, row) in enumerate(self.apt_df.iterrows(), start=1):
            if self.stop_event.is_set():
                self.log("Processamento interrompido pelo usuario.")
                break

            while not self.pause_event.is_set():
                if self.stop_event.is_set():
                    break
                time.sleep(0.5)

            cpf = row.get("CPF_DIGITS") or _normalize_cpf_digits(row.get("CPF"))
            contrato = _clean_cell_text(row.get("CONTRATO"))
            valor = float(row.get("VALOR_NUM") or 0.0)
            nome = _clean_cell_text(row.get("CLIENTE") or row.get("NOME") or "")

            row_dict = row.to_dict()
            row_dict["DATA_BLOQUEIO"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

            self.log(f"[{idx}/{total_apt}] Consultando CPF {cpf} ({nome} - Contrato {contrato})...")

            try:
                item = blocker.search_customer_by_cpf(cpf)
                if not item:
                    row_dict["STATUS_BLOQUEIO"] = STATUS_NAO_LOCALIZADO
                    row_dict["CLASSIFICACAO_ANTERIOR"] = ""
                    row_dict["DETALHE_BLOQUEIO"] = "Cliente nao localizado no Coral com este CPF"
                    self.metrics["not_found"] += 1
                    self.log(f"  -> CPF {cpf} nao encontrado no Coral.")
                else:
                    classification = item.get("classification") or {}
                    class_code = str(classification.get("code") or "").strip().upper()
                    row_dict["CLASSIFICACAO_ANTERIOR"] = class_code

                    if class_code == "BAD":
                        row_dict["STATUS_BLOQUEIO"] = STATUS_JA_BLOQUEADO_BAD
                        row_dict["DETALHE_BLOQUEIO"] = "Cliente ja possui classificacao BAD no Coral"
                        self.metrics["already_blocked"] += 1
                        self.log(f"  -> CPF {cpf} ja esta como BAD. Nenhuma alteracao necessaria.")
                    elif class_code == "404":
                        row_dict["STATUS_BLOQUEIO"] = STATUS_JA_BLOQUEADO_404
                        row_dict["DETALHE_BLOQUEIO"] = "Cliente ja possui classificacao 404 no Coral"
                        self.metrics["already_blocked"] += 1
                        self.log(f"  -> CPF {cpf} ja esta como 404. Nenhuma alteracao necessaria.")
                    else:
                        # Realiza o bloqueio
                        success, detail = blocker.block_customer(item, contrato=contrato, valor=valor)
                        if success:
                            row_dict["STATUS_BLOQUEIO"] = STATUS_BLOQUEADO_SUCESSO
                            row_dict["DETALHE_BLOQUEIO"] = (
                                f"Classificacao alterada de {class_code} para BAD (Inadimplente R$ {valor:.2f})"
                            )
                            self.metrics["blocked"] += 1
                            self.log(f"  -> SUCESSO: CPF {cpf} bloqueado como BAD (antes {class_code}).")
                        else:
                            row_dict["STATUS_BLOQUEIO"] = STATUS_ERRO_API
                            row_dict["DETALHE_BLOQUEIO"] = detail
                            self.metrics["errors"] += 1
                            self.log(f"  -> ERRO API: Falha ao bloquear CPF {cpf}: {detail}")

            except Exception as exc:
                row_dict["STATUS_BLOQUEIO"] = STATUS_ERRO_API
                row_dict["CLASSIFICACAO_ANTERIOR"] = ""
                row_dict["DETALHE_BLOQUEIO"] = f"Excecao na requisicao: {exc}"
                self.metrics["errors"] += 1
                self.log(f"  -> EXCECAO no CPF {cpf}: {exc}")

            results_rows.append(row_dict)
            self.metrics["processed"] = idx

            # Atualiza UI de progresso
            pct = idx / total_apt
            self.after(0, lambda p=pct: self.progress_bar.set(p))
            metric_msg = (
                f"Processados: {self.metrics['processed']}/{total_apt} | "
                f"Bloqueados agora: {self.metrics['blocked']} | "
                f"Já bloqueados: {self.metrics['already_blocked']} | "
                f"Não localizados: {self.metrics['not_found']} | "
                f"Erros: {self.metrics['errors']}"
            )
            self.after(0, lambda m=metric_msg: self.metrics_label.configure(text=m))

        # Gera relatorio final
        try:
            report_df = pd.DataFrame(results_rows)
            report_path = save_report_workbook(self.context, report_df)
            self.log(f"Relatorio salvo com sucesso em: {report_path}")
            self.after(
                0,
                lambda p=report_path: messagebox.showinfo(
                    "Concluido",
                    f"Processamento concluido!\n\nRelatorio gerado em:\n{p}",
                ),
            )
        except Exception as exc:
            self.log(f"Erro ao salvar relatorio final: {exc}")
            self.after(0, lambda e=exc: messagebox.showerror("Erro ao salvar relatorio", str(e)))

        self._reset_buttons()

    def _reset_buttons(self) -> None:
        def _apply():
            self.btn_start.configure(state="normal")
            self.btn_pause.configure(state="disabled", text="Pausar")
            self.btn_stop.configure(state="disabled")

        self.after(0, _apply)

    def run(self) -> None:
        self.mainloop()


if __name__ == "__main__":
    app = RoboBloqueioClientesCoralApp()
    app.run()
