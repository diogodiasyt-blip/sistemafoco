from __future__ import annotations

import os
import copy
import json
import re
import sys
import threading
import unicodedata
from dataclasses import dataclass
from datetime import date, datetime, timedelta
from pathlib import Path
from tkinter import filedialog, messagebox
from typing import Any, Callable, Iterable

import customtkinter as ctk
from openpyxl import Workbook, load_workbook
from PIL import Image
import requests

try:
    import keyring
except ImportError:  # pragma: no cover - depende do ambiente do executável
    keyring = None


APP_TITLE = "Gerador de Faturas FOCO"
APP_VERSION = "1.4.1"
TEMPLATE_SHEET = "INVOICE"
TREND_API_BASE_URL = "https://orig-natrendservicos.grupotrend.com"
TREND_CREDENTIAL_SERVICE = "SistemaFOCO"
TREND_CREDENTIAL_KEY = "gerador_faturas_trend"
TREND_BANK_DEPOSIT_BARCODE = "9" * 47
TREND_BANK_DEPOSIT_BANK = {"id": 121, "name": "AGIPLAN", "initials": "AGIPLAN"}
CORAL_API_BASE_URL = os.environ.get("CORAL_API_BASE_URL", "https://servicescoral.aluguefoco.com.br").rstrip("/")
CORAL_CREDENTIAL_SERVICE = "SistemaFOCO"
CORAL_CREDENTIAL_KEYS = ("contratos_coral", "repasse_coral", "cobranca_pedagios")
MONEY_TOLERANCE = 0.02
TREND_BASE_TOLERANCE = 0.02

FOCO_RED = "#D90812"
FOCO_RED_HOVER = "#B5070F"
FOCO_RED_SOFT = "#FDEBED"
BACKGROUND = "#F6F5F3"
CARD = "#FFFFFF"
CARD_BORDER = "#E7E2DF"
TEXT = "#222222"
MUTED = "#666666"
SUCCESS = "#138A3D"
WARNING = "#A65A00"


FIELD_ALIASES = {
    "cdp": ("cdp",),
    "contrato": ("numero de contrato", "contrato"),
    "reserva": ("reseva", "reserva"),
    "nome": ("nome", "cliente"),
    "loja": ("loja",),
    "data_saida": ("data de saida", "data saida"),
    "hora_saida": ("horario de saida", "hora de saida"),
    "data_retorno": ("data de retorno", "data retorno"),
    "hora_retorno": ("horario de chegada", "hora de chegada", "horario de retorno"),
    "qtd_diarias": ("qtd diarais", "qtd diarias", "quantidade de diarias"),
    "valor_diaria": ("valor diaria",),
    "valor_total": ("valor total", "valor"),
    "valor_comissionavel": ("valor comissionavel",),
    "desconto": ("desconto",),
    "comissao": ("comissao", "taxa de comissao"),
    "extra": ("extra",),
    "valor_devido": ("valor devido",),
    "sem_extra": ("sem extra",),
    "categoria": ("categoria do carro", "categoria"),
    "confirmacao": ("confirmacao",),
}

REQUIRED_FIELDS = (
    "contrato",
    "reserva",
    "nome",
    "loja",
    "data_saida",
    "data_retorno",
    "qtd_diarias",
    "valor_total",
    "valor_comissionavel",
    "desconto",
    "comissao",
    "extra",
    "valor_devido",
    "sem_extra",
    "categoria",
    "confirmacao",
)

INVOICE_CELL_MAP = {
    "contrato": "F56",
    "reserva": "G56",
    "nome": "H56",
    "loja": "I56",
    "data_saida": "J56",
    "data_retorno": "K56",
    "qtd_diarias": "L56",
    "categoria": "M56",
    "confirmacao": "N56",
    "valor_total": "F63",
    "valor_comissionavel": "G63",
    "desconto": "H63",
    "comissao": "I63",
    "extra": "J63",
    "valor_devido": "K63",
}


class GenerationCancelled(Exception):
    pass


@dataclass(frozen=True)
class InvoiceRecord:
    row_number: int
    values: dict[str, Any]

    @property
    def contract(self) -> str:
        return clean_text(self.values.get("contrato"))


@dataclass
class GenerationResult:
    row_number: int
    contract: str
    status: str
    detail: str
    output_path: str = ""


class TrendApiError(RuntimeError):
    pass


class TrendAmbiguousResult(TrendApiError):
    pass


class CoralApiError(RuntimeError):
    pass


class ManualReviewError(ValueError):
    """Interrompe o contrato antes do upload e o encaminha para conferência humana."""


class ExtraDivergenceError(ManualReviewError):
    """Bloqueia o faturamento FTO quando Coral e planilha não fecham."""


class DamageVoucherPendingError(ManualReviewError):
    """Avaria exige voucher e vistoria unidos antes do faturamento."""


@dataclass
class BillingResult:
    row_number: int
    contract: str
    locator: str
    status: str
    detail: str


@dataclass
class TrendBillingContext:
    record: InvoiceRecord
    invoice_pdf: Path
    voucher_pdf: Path
    reservation_id: int
    supplier_id: int
    payload: dict[str, Any]
    files_info: list[dict[str, Any]]
    remote_invoice_name: str
    remote_voucher_name: str


@dataclass
class FtoExtraBreakdown:
    telephone_value: float = 0.0
    telephone_tax: float = 0.0
    telephone_tax_value: float = 0.0
    meal_value: float = 0.0
    meal_tax: float = 0.0
    meal_tax_value: float = 0.0
    other_value: float = 0.0
    other_tax: float = 0.0
    other_tax_value: float = 0.0
    tourism_value: float = 0.0
    upsell_value: float = 0.0

    @property
    def subtotal(self) -> float:
        return round(
            self.telephone_value + self.meal_value + self.other_value
            + self.tourism_value + self.upsell_value,
            2,
        )

    @property
    def tax_total(self) -> float:
        return round(self.telephone_tax_value + self.meal_tax_value + self.other_tax_value, 2)

    @property
    def total(self) -> float:
        return round(self.subtotal + self.tax_total, 2)


def normalize_header(value: Any) -> str:
    text = unicodedata.normalize("NFKD", str(value or ""))
    text = "".join(char for char in text if not unicodedata.combining(char))
    text = text.casefold().replace("\xa0", " ")
    return re.sub(r"[^a-z0-9]+", " ", text).strip()


def build_header_map(headers: Iterable[Any]) -> dict[str, int]:
    normalized = {normalize_header(value): index for index, value in enumerate(headers, start=1) if value is not None}
    result: dict[str, int] = {}
    for field, aliases in FIELD_ALIASES.items():
        for alias in aliases:
            column = normalized.get(normalize_header(alias))
            if column:
                result[field] = column
                break
    return result


def validate_header_map(header_map: dict[str, int]) -> None:
    missing = [field for field in REQUIRED_FIELDS if field not in header_map]
    if not missing:
        return
    labels = {
        "contrato": "Número de contrato",
        "reserva": "Reseva/Reserva",
        "data_saida": "Data de saída",
        "data_retorno": "Data de retorno",
        "qtd_diarias": "Qtd. Diarais",
        "valor_total": "Valor Total",
        "valor_comissionavel": "Valor comissionavel",
        "comissao": "comissão",
        "valor_devido": "valor devido",
        "sem_extra": "SEM EXTRA",
        "confirmacao": "Confirmação",
    }
    friendly = [labels.get(field, field.replace("_", " ").title()) for field in missing]
    raise ValueError("Colunas obrigatórias não encontradas: " + ", ".join(friendly) + ".")


def clean_text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def parse_number(value: Any, field_label: str) -> float:
    if value is None or value == "":
        return 0.0
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return float(value)
    text = str(value).strip().replace("R$", "").replace("\xa0", "").replace(" ", "")
    if not text or text == "-":
        return 0.0
    if "," in text:
        text = text.replace(".", "").replace(",", ".")
    try:
        return float(text)
    except ValueError as exc:
        raise ValueError(f"{field_label} inválido: {value!r}") from exc


def billing_mode(record: InvoiceRecord) -> str:
    return normalize_header(record.values.get("cdp")).upper() or "FPA"


def validate_trend_base_value(expected_net: float, trend_net: float) -> float:
    difference = round(abs(expected_net - trend_net), 2)
    if difference > TREND_BASE_TOLERANCE:
        raise ManualReviewError(
            f"Divergência de valor devido: SEM EXTRA da planilha R$ {expected_net:.2f} e "
            f"Trend R$ {trend_net:.2f} (diferença R$ {difference:.2f}; tolerância R$ {TREND_BASE_TOLERANCE:.2f})."
        )
    return difference


def _fee_entries(value: Any) -> list[dict[str, Any]]:
    if isinstance(value, str):
        try:
            value = json.loads(value)
        except (TypeError, ValueError):
            return []
    if isinstance(value, dict):
        value = [value]
    return [item for item in (value or []) if isinstance(item, dict)] if isinstance(value, list) else []


def _optional_fee(optional: dict[str, Any]) -> tuple[float, float]:
    entries = _fee_entries(optional.get("fees"))
    fee_value = round(sum(parse_number(item.get("value"), "taxa do extra") for item in entries), 2)
    percentages = {
        round(parse_number(item.get("percentage"), "percentual da taxa"), 6)
        for item in entries
        if parse_number(item.get("value"), "taxa do extra") > 0
    }
    if len(percentages) > 1:
        raise ExtraDivergenceError("Extra do Coral possui mais de uma taxa e exige conferência manual.")
    return (next(iter(percentages), 0.0), fee_value)


def _is_damage_label(value: Any) -> bool:
    normalized = normalize_header(value)
    return any(term in normalized for term in ("avaria", "damage", "sinistro", "failure"))


def ensure_no_damage_in_coral(coral_contract: dict[str, Any]) -> None:
    for payment in coral_contract.get("payments") or []:
        if not isinstance(payment, dict) or payment.get("isDeleted") is True:
            continue
        for item in payment.get("profitItems") or []:
            if _is_damage_label(item):
                raise DamageVoucherPendingError(
                    f"Avaria identificada no Coral ({clean_text(item)}). É necessário unir a vistoria ao voucher."
                )

    for optional in coral_contract.get("optionals") or []:
        if not isinstance(optional, dict) or normalize_header(optional.get("type")) == "included":
            continue
        price = parse_number(optional.get("price"), "valor da avaria")
        optional_data = optional.get("optional") or {}
        optional_history = optional.get("optionalHistory")
        history_data = optional_history.get("data") if isinstance(optional_history, dict) else {}
        code = optional.get("optionalCode") or optional_data.get("code")
        name = optional_data.get("name") or (history_data or {}).get("name")
        if price > 0 and (_is_damage_label(code) or _is_damage_label(name)):
            raise DamageVoucherPendingError(
                f"Avaria identificada no Coral ({clean_text(code or name)}). É necessário unir a vistoria ao voucher."
            )

    for field in ("damageValue", "damagePrice", "avariaValue", "avariaPrice", "sinisterValue"):
        if parse_number(coral_contract.get(field), field) > 0:
            raise DamageVoucherPendingError(
                f"Avaria identificada no Coral pelo campo {field}. É necessário unir a vistoria ao voucher."
            )


def ensure_no_damage_in_trend(base_model: dict[str, Any]) -> None:
    if base_model.get("isMultaAvariaInvoice") is True:
        raise DamageVoucherPendingError(
            "A Trend classificou a cobrança como multa/avaria. É necessário unir a vistoria ao voucher."
        )
    for reservation in base_model.get("reservationsPrices") or []:
        if not isinstance(reservation, dict):
            continue
        for price in reservation.get("listPricePerDay") or []:
            if parse_number((price or {}).get("avariaVeiculoValue"), "avaria da Trend") > 0:
                raise DamageVoucherPendingError(
                    "A Trend retornou valor de avaria. É necessário unir a vistoria ao voucher."
                )


def extract_fto_extras(coral_contract: dict[str, Any]) -> FtoExtraBreakdown:
    """Converte apenas categorias confirmadas no Coral/Trend; desconhecidas ficam bloqueadas."""
    result = FtoExtraBreakdown()

    tag = coral_contract.get("tagFreeFlow") or {}
    if isinstance(tag, dict):
        # O formulário da Trend recebe o valor da utilização e a taxa juntos neste campo.
        result.meal_value = round(
            parse_number(tag.get("price"), "tag utilizada")
            + parse_number(tag.get("fee"), "taxa da tag"),
            2,
        )

    category_by_code = {
        "PWSH": "telephone", "PWSH2": "telephone", "LWSH": "telephone", "FUEL": "telephone",
        "RTD": "meal", "DRV": "meal", "DRVAP": "meal", "TGP": "meal", "TAG": "meal",
        "TOLL": "other", "MISC": "other", "OPT": "other", "AJUST": "other",
        "CPKG2": "other", "FCVG": "other", "DFCVG": "other", "PRTMF": "other", "UPSEL": "other",
    }
    tax_policy_by_code = {
        "DRV": "none",
        "CPKG2": "15_percent", "FCVG": "15_percent", "DFCVG": "15_percent",
        "PRTMF": "15_percent", "UPSEL": "15_percent",
    }
    unsupported: list[str] = []
    for optional in coral_contract.get("optionals") or []:
        if not isinstance(optional, dict) or normalize_header(optional.get("type")) == "included":
            continue
        price = round(parse_number(optional.get("price"), "valor do extra Coral"), 2)
        percentage, fee_value = _optional_fee(optional)
        if price == 0 and fee_value == 0:
            continue
        code = clean_text(optional.get("optionalCode") or (optional.get("optional") or {}).get("code")).upper()
        tax_policy = tax_policy_by_code.get(code)
        if tax_policy == "none" and (fee_value or percentage):
            unsupported.append(f"{code} COM TAXA INDEVIDA NO CORAL")
            continue
        if tax_policy == "15_percent":
            expected_fee = round(price * 0.15, 2)
            if percentage not in (0, 15) or (fee_value and abs(fee_value - expected_fee) > MONEY_TOLERANCE):
                unsupported.append(f"{code} COM TAXA DIFERENTE DE 15%")
                continue
            percentage = 15
            fee_value = expected_fee
        category = category_by_code.get(code)
        if not category:
            unsupported.append(code or "SEM_CODIGO")
            continue
        if category == "upsell":
            if fee_value:
                unsupported.append(f"{code} COM TAXA")
            result.upsell_value = round(result.upsell_value + price, 2)
            continue
        value_attr = f"{category}_value"
        tax_attr = f"{category}_tax"
        tax_value_attr = f"{category}_tax_value"
        current_percentage = getattr(result, tax_attr)
        if current_percentage and percentage and abs(current_percentage - percentage) > 0.0001:
            unsupported.append(f"{code} COM TAXA DIFERENTE")
            continue
        setattr(result, value_attr, round(getattr(result, value_attr) + price, 2))
        setattr(result, tax_attr, percentage or current_percentage)
        setattr(result, tax_value_attr, round(getattr(result, tax_value_attr) + fee_value, 2))

    extra_km = round(parse_number(coral_contract.get("extraKmPrice"), "quilometragem extra"), 2)
    extra_daily = round(parse_number(coral_contract.get("extraDailyValue"), "diária extra"), 2)
    dropoff = round(parse_number(coral_contract.get("dropoffPrice"), "taxa de retorno"), 2)
    if extra_km:
        unsupported.append("QUILOMETRAGEM EXTRA")
    if extra_daily:
        unsupported.append("DIÁRIA EXTRA")
    if dropoff:
        unsupported.append("TAXA DE RETORNO")
    if unsupported:
        raise ExtraDivergenceError(
            "Itens extras do Coral ainda sem regra segura para a Trend: " + ", ".join(sorted(set(unsupported))) + "."
        )
    return result


def validate_fto_values(record: InvoiceRecord, coral_contract: dict[str, Any], extras: FtoExtraBreakdown) -> None:
    expected_base_gross = round(parse_number(record.values.get("valor_total"), "Valor Total"), 2)
    expected_base_net = round(parse_number(record.values.get("sem_extra"), "SEM EXTRA"), 2)
    expected_commission = round(parse_number(record.values.get("comissao"), "comissão"), 2)
    expected_extra = round(parse_number(record.values.get("extra"), "Extra"), 2)
    expected_due = round(parse_number(record.values.get("valor_devido"), "valor devido"), 2)
    coral_total = round(parse_number(coral_contract.get("totalPrice"), "total do Coral"), 2)

    failures: list[str] = []
    if abs((expected_base_net + expected_commission) - expected_base_gross) > MONEY_TOLERANCE:
        failures.append("SEM EXTRA + comissão não fecha com Valor Total")
    if abs((expected_base_net + expected_extra) - expected_due) > MONEY_TOLERANCE:
        failures.append("SEM EXTRA + Extra não fecha com valor devido")
    if abs(extras.total - expected_extra) > MONEY_TOLERANCE:
        failures.append(f"extras Coral R$ {extras.total:.2f} x planilha R$ {expected_extra:.2f}")
    expected_final_gross = round(expected_base_gross + expected_extra, 2)
    if coral_total and abs(coral_total - expected_final_gross) > MONEY_TOLERANCE:
        failures.append(f"total Coral R$ {coral_total:.2f} x total esperado R$ {expected_final_gross:.2f}")
    if failures:
        raise ExtraDivergenceError("Divergência FTO: " + "; ".join(failures) + ".")


def apply_fto_extras(base_model: dict[str, Any], extras: FtoExtraBreakdown) -> None:
    reservations = base_model.get("reservationsPrices") or []
    if len(reservations) != 1:
        raise ExtraDivergenceError("A Trend não retornou uma única reserva para aplicar os extras FTO.")
    reservation = reservations[0]
    prices = [item for item in (reservation.get("listPricePerDay") or []) if not item.get("hasToExclude")]
    if not prices:
        raise ExtraDivergenceError("A Trend não retornou a diária onde os extras FTO devem ser lançados.")
    for item in prices:
        for field in ("telephoneValue", "mealValue", "otherValue", "tourismValue", "upSellValue", "upSellValueTmp"):
            item[field] = 0
    first = prices[0]
    first.update(
        {
            "telephoneValue": extras.telephone_value,
            "mealValue": extras.meal_value,
            "otherValue": extras.other_value,
            "tourismValue": extras.tourism_value,
            "upSellValue": extras.upsell_value,
            "upSellValueTmp": extras.upsell_value,
        }
    )
    taxes = reservation.setdefault("priceTotalTax", {})
    taxes.update(
        {
            "telephoneTax": extras.telephone_tax,
            "telephoneTaxValue": extras.telephone_tax_value,
            "mealTax": extras.meal_tax,
            "mealTaxValue": extras.meal_tax_value,
            "otherTax": extras.other_tax,
            "otherTaxValue": extras.other_tax_value,
        }
    )


def parse_date(value: Any, field_label: str) -> datetime:
    if isinstance(value, datetime):
        return value.replace(hour=0, minute=0, second=0, microsecond=0)
    if isinstance(value, date):
        return datetime.combine(value, datetime.min.time())
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return datetime(1899, 12, 30) + timedelta(days=float(value))
    text = clean_text(value)
    for pattern in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y", "%m/%d/%Y"):
        try:
            return datetime.strptime(text, pattern)
        except ValueError:
            continue
    raise ValueError(f"{field_label} inválida: {value!r}")


def safe_filename(value: str) -> str:
    cleaned = re.sub(r'[<>:"/\\|?*\x00-\x1f]+', "_", value).strip(" .")
    return cleaned or "SEM_CONTRATO"


def find_default_template() -> Path | None:
    candidates: list[Path] = []
    env_path = os.environ.get("FOCO_MODELO_FATURA", "").strip()
    if env_path:
        candidates.append(Path(env_path))
    module_dir = Path(__file__).resolve().parent
    candidates.extend(
        [
            module_dir.parent / "assets" / "modelos" / "modelo_fatura_contrato.xlsx",
            module_dir / "modelo_fatura_contrato.xlsx",
            Path.cwd() / "DESENVOLVIMENTO" / "assets" / "modelos" / "modelo_fatura_contrato.xlsx",
            Path.cwd() / "assets" / "modelos" / "modelo_fatura_contrato.xlsx",
        ]
    )
    if getattr(sys, "_MEIPASS", None):
        candidates.insert(0, Path(sys._MEIPASS) / "assets" / "modelos" / "modelo_fatura_contrato.xlsx")
    return next((candidate for candidate in candidates if candidate.is_file()), None)


def find_logo_path() -> Path | None:
    module_dir = Path(__file__).resolve().parent
    candidates = [
        module_dir.parent / "assets" / "logo.png",
        Path.cwd() / "DESENVOLVIMENTO" / "assets" / "logo.png",
        Path.cwd() / "assets" / "logo.png",
    ]
    if getattr(sys, "_MEIPASS", None):
        candidates.insert(0, Path(sys._MEIPASS) / "assets" / "logo.png")
    return next((candidate for candidate in candidates if candidate.is_file()), None)


def list_input_sheets(path: Path) -> list[str]:
    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        return list(workbook.sheetnames)
    finally:
        workbook.close()


def read_records(path: Path, sheet_name: str) -> list[InvoiceRecord]:
    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        if sheet_name not in workbook.sheetnames:
            raise ValueError(f"A aba {sheet_name!r} não existe na planilha.")
        worksheet = workbook[sheet_name]
        header_values = [cell.value for cell in next(worksheet.iter_rows(min_row=1, max_row=1))]
        header_map = build_header_map(header_values)
        validate_header_map(header_map)

        records: list[InvoiceRecord] = []
        for row_number, row in enumerate(worksheet.iter_rows(min_row=2, values_only=True), start=2):
            values = {field: row[column - 1] if column <= len(row) else None for field, column in header_map.items()}
            if not any(value not in (None, "") for value in values.values()):
                continue
            records.append(InvoiceRecord(row_number=row_number, values=values))
        if not records:
            raise ValueError("A planilha não possui linhas preenchidas para gerar faturas.")
        return records
    finally:
        workbook.close()


def validate_template(path: Path) -> None:
    workbook = load_workbook(path, read_only=True, data_only=False)
    try:
        if TEMPLATE_SHEET not in workbook.sheetnames:
            raise ValueError(f"O modelo não contém a aba obrigatória {TEMPLATE_SHEET!r}.")
        worksheet = workbook[TEMPLATE_SHEET]
        required_cells = {"H24", "H25", "H26", "N32", "N35", "N39", *INVOICE_CELL_MAP.values()}
        if any(worksheet[cell].coordinate != cell for cell in required_cells):
            raise ValueError("O modelo de fatura não possui a estrutura esperada.")
    finally:
        workbook.close()


def write_report(results: list[GenerationResult], output_dir: Path) -> Path:
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    path = output_dir / f"Relatorio_Geracao_Faturas_{timestamp}.xlsx"
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Relatório"
    worksheet.append(["Linha", "Contrato", "Status", "Detalhe", "Arquivo PDF"])
    for result in results:
        worksheet.append([result.row_number, result.contract, result.status, result.detail, result.output_path])
    worksheet.freeze_panes = "A2"
    worksheet.auto_filter.ref = f"A1:E{max(1, worksheet.max_row)}"
    widths = {"A": 10, "B": 22, "C": 14, "D": 70, "E": 80}
    for column, width in widths.items():
        worksheet.column_dimensions[column].width = width
    for cell in worksheet[1]:
        cell.font = cell.font.copy(bold=True, color="FFFFFF")
        cell.fill = cell.fill.copy(fill_type="solid", fgColor="D90812")
    workbook.save(path)
    return path


class ExcelInvoiceExporter:
    def __init__(self, template_path: Path, log: Callable[[str], None] = print):
        self.template_path = template_path
        self.log = log
        self.excel = None
        self.workbook = None
        self.worksheet = None
        self.pythoncom = None

    def __enter__(self) -> "ExcelInvoiceExporter":
        try:
            import pythoncom
            import win32com.client
        except ImportError as exc:
            raise RuntimeError("Microsoft Excel/pywin32 não está disponível neste computador.") from exc
        self.pythoncom = pythoncom
        pythoncom.CoInitialize()
        try:
            self.excel = win32com.client.DispatchEx("Excel.Application")
            self.excel.Visible = False
            self.excel.DisplayAlerts = False
            self.excel.ScreenUpdating = False
            self.excel.EnableEvents = False
            self.workbook = self.excel.Workbooks.Open(str(self.template_path), UpdateLinks=0, ReadOnly=True)
            self.worksheet = self.workbook.Worksheets(TEMPLATE_SHEET)
            return self
        except Exception:
            self.close()
            raise

    def __exit__(self, exc_type, exc, traceback) -> None:
        self.close()

    def close(self) -> None:
        if self.workbook is not None:
            try:
                self.workbook.Close(SaveChanges=False)
            except Exception:
                pass
            self.workbook = None
        if self.excel is not None:
            try:
                self.excel.Quit()
            except Exception:
                pass
            self.excel = None
        if self.pythoncom is not None:
            try:
                self.pythoncom.CoUninitialize()
            except Exception:
                pass
            self.pythoncom = None

    def _range(self, address: str):
        target = self.worksheet.Range(address)
        return target.MergeArea.Cells(1, 1) if target.MergeCells else target

    def export(self, record: InvoiceRecord, output_path: Path, issue_date: datetime) -> None:
        if not self.worksheet:
            raise RuntimeError("O Excel não foi inicializado.")
        values = record.values
        contract = record.contract
        if not contract:
            raise ValueError("Número de contrato vazio.")

        self._range("H24").Value = contract
        self._range("H25").Value = issue_date
        self._range("H26").Value = issue_date + timedelta(days=15)
        self.worksheet.Range("H25:H26").NumberFormatLocal = "dd/mm/aaaa"

        self._range("N32").Value = parse_number(values.get("sem_extra"), "SEM EXTRA")
        self._range("N35").Value = parse_number(values.get("comissao"), "comissão")
        self._range("N39").Value = parse_number(values.get("valor_total"), "Valor Total")

        for field, cell in INVOICE_CELL_MAP.items():
            raw = values.get(field)
            if field in {"data_saida", "data_retorno"}:
                self._range(cell).Value = parse_date(raw, field.replace("_", " "))
                self.worksheet.Range(cell).NumberFormatLocal = "dd/mm/aaaa"
            elif field in {"valor_total", "valor_comissionavel", "desconto", "comissao", "extra", "valor_devido"}:
                self._range(cell).Value = parse_number(raw, field.replace("_", " "))
            elif field == "qtd_diarias":
                self._range(cell).Value = parse_number(raw, "Qtd. Diarais")
            else:
                self._range(cell).Value = clean_text(raw)

        output_path.parent.mkdir(parents=True, exist_ok=True)
        self.worksheet.ExportAsFixedFormat(
            Type=0,
            Filename=str(output_path),
            Quality=0,
            IncludeDocProperties=True,
            IgnorePrintAreas=False,
            OpenAfterPublish=False,
        )
        if not output_path.is_file() or output_path.stat().st_size == 0:
            raise RuntimeError("O Excel não criou o PDF esperado.")


def generate_invoices(
    input_path: Path,
    sheet_name: str,
    template_path: Path,
    output_dir: Path,
    *,
    log: Callable[[str], None] = print,
    on_progress: Callable[[int, int], None] = lambda current, total: None,
    wait_if_paused: Callable[[], None] = lambda: None,
    should_stop: Callable[[], bool] = lambda: False,
    issue_date: datetime | None = None,
) -> tuple[list[GenerationResult], Path]:
    validate_template(template_path)
    records = read_records(input_path, sheet_name)
    output_dir.mkdir(parents=True, exist_ok=True)
    issue_date = issue_date or datetime.now()
    results: list[GenerationResult] = []
    seen_contracts: set[str] = set()

    log(f"Planilha validada: {len(records)} linha(s) para processamento.")
    log(f"Emissão: {issue_date:%d/%m/%Y} | vencimento: {(issue_date + timedelta(days=15)):%d/%m/%Y}.")
    with ExcelInvoiceExporter(template_path, log=log) as exporter:
        for index, record in enumerate(records, start=1):
            wait_if_paused()
            if should_stop():
                raise GenerationCancelled("Parada solicitada pelo usuário.")
            contract = record.contract
            on_progress(index - 1, len(records))
            if not contract:
                results.append(GenerationResult(record.row_number, "", "IGNORADO", "Número de contrato vazio."))
                log(f"Linha {record.row_number}: ignorada porque o contrato está vazio.")
                continue
            key = contract.casefold()
            if key in seen_contracts:
                detail = "Contrato duplicado na planilha; PDF não foi sobrescrito."
                results.append(GenerationResult(record.row_number, contract, "IGNORADO", detail))
                log(f"{contract}: ignorado por duplicidade.")
                continue
            seen_contracts.add(key)
            output_path = output_dir / f"FATURA {safe_filename(contract)}.pdf"
            try:
                log(f"[{index}/{len(records)}] Gerando {output_path.name}...")
                exporter.export(record, output_path, issue_date)
                results.append(GenerationResult(record.row_number, contract, "GERADO", "PDF gerado com sucesso.", str(output_path)))
                log(f"{contract}: PDF gerado com sucesso.")
            except Exception as exc:
                results.append(GenerationResult(record.row_number, contract, "ERRO", str(exc)))
                log(f"{contract}: erro — {exc}")
            on_progress(index, len(records))

    report_path = write_report(results, output_dir)
    log(f"Relatório salvo: {report_path}")
    return results, report_path


def trend_date(value: datetime) -> dict[str, int]:
    return {
        "day": value.day,
        "month": value.month,
        "year": value.year,
        "hour": 0,
        "minute": 0,
        "second": 0,
    }


def money_string(value: float) -> str:
    return f"R$ {value:.2f}"


def _find_single_pdf(folder: Path, names: Iterable[str], label: str) -> Path:
    if not folder.is_dir():
        raise ValueError(f"Pasta de {label} não encontrada: {folder}")
    normalized_names = {name.casefold() for name in names}
    matches = [path for path in folder.rglob("*.pdf") if path.name.casefold() in normalized_names]
    if not matches:
        raise ValueError(f"{label} não encontrado para os nomes: {', '.join(names)}")
    if len(matches) > 1:
        raise ValueError(f"Mais de um {label} encontrado para o contrato; mantenha somente um arquivo.")
    path = matches[0]
    with path.open("rb") as file:
        if file.read(5) != b"%PDF-":
            raise ValueError(f"O arquivo de {label} não é um PDF válido: {path.name}")
    return path


def locate_billing_documents(record: InvoiceRecord, invoice_dir: Path, voucher_dir: Path) -> tuple[Path, Path]:
    contract = record.contract
    if not contract:
        raise ValueError("Número de contrato vazio.")
    safe_contract = safe_filename(contract)
    invoice_pdf = _find_single_pdf(
        invoice_dir,
        (f"FATURA {contract}.pdf", f"FATURA {safe_contract}.pdf"),
        "PDF da fatura",
    )
    voucher_pdf = _find_single_pdf(
        voucher_dir,
        (f"{contract}-voucher.pdf", f"{safe_contract}-voucher.pdf"),
        "voucher",
    )
    if invoice_pdf.stat().st_size > 15 * 1024 * 1024:
        raise ValueError("O PDF da fatura excede o limite de 15 MB da Trend.")
    if voucher_pdf.stat().st_size > 20 * 1024 * 1024:
        raise ValueError("O voucher excede o limite de 20 MB da Trend.")
    return invoice_pdf, voucher_pdf


def build_trend_search_payload(locator: str) -> dict[str, Any]:
    return {
        "reservationId": None,
        "checkin": None,
        "checkout": None,
        "objTypePeriod": {"id": 1, "name": "Período de Emissão"},
        "objTypeSystemSearch": {"id": 0, "name": "natrend", "isChecked": True, "title": "Natrend"},
        "companyToInvoicing": 1,
        "supplierTypeId": 3,
        "selectedDestination": {"cityId": 0, "cityName": ""},
        "isMultaAvariaVeiculo": False,
        "idOmnibeesPull": None,
        "typePeriodId": 1,
        "dateIn": trend_date(datetime(1, 1, 1)),
        "dateOut": trend_date(datetime(1, 1, 1)),
        "search": "",
        "keyCache": None,
        "registerPerPage": 15,
        "pageNumber": 1,
        "HasVcnReservation": False,
        "isSpecialBilling": False,
        "dtDtLastSpecialDueDateBilling": None,
        "ignoreLoadingBar": False,
        "cnfLocalizador": locator,
    }


def prepare_trend_invoice_payload(
    base_model: dict[str, Any],
    record: InvoiceRecord,
    *,
    supplier_id: int,
    issue_date: datetime,
    files_info: list[dict[str, Any]],
    remote_invoice_name: str,
    fto_extras: FtoExtraBreakdown | None = None,
) -> dict[str, Any]:
    payload = copy.deepcopy(base_model)
    is_fto = billing_mode(record) == "FTO"
    if is_fto:
        if fto_extras is None:
            raise ExtraDivergenceError("Contrato FTO sem composição de extras validada no Coral.")
        apply_fto_extras(payload, fto_extras)
    reservations = payload.get("reservationsPrices")
    if not isinstance(reservations, list) or len(reservations) != 1:
        raise ValueError("A Trend não retornou exatamente uma reserva para esta fatura.")

    base_net_value = round(parse_number(record.values.get("sem_extra"), "SEM EXTRA"), 2)
    expected_net_value = round(
        parse_number(record.values.get("valor_devido"), "valor devido") if is_fto
        else base_net_value,
        2,
    )
    expected_commission = round(parse_number(record.values.get("comissao"), "comissão"), 2)
    base_invoice_total = round(parse_number(record.values.get("valor_total"), "Valor Total"), 2)
    invoice_total = round(
        base_invoice_total + (parse_number(record.values.get("extra"), "Extra") if is_fto else 0),
        2,
    )
    if abs((expected_net_value + expected_commission) - invoice_total) > 0.02:
        raise ValueError(
            f"Valores não fecham: SEM EXTRA ({expected_net_value:.2f}) + comissão ({expected_commission:.2f}) "
            f"é diferente do Valor Total ({invoice_total:.2f})."
        )

    due_date = issue_date + timedelta(days=15)
    contract = record.contract
    reservation = reservations[0]
    prices = [item for item in (reservation.get("listPricePerDay") or []) if not item.get("hasToExclude")]
    if prices:
        for item in prices:
            daily_value = parse_number(item.get("dailyValue"), "valor diário da Trend")
            daily_sale_value = parse_number(item.get("dailySaleValue"), "valor de venda diário da Trend")
            telephone = parse_number(item.get("telephoneValue"), "telefone")
            meal = parse_number(item.get("mealValue"), "refeição")
            other = parse_number(item.get("otherValue"), "outros")
            tourism = parse_number(item.get("tourismValue"), "turismo")
            upsell = parse_number(item.get("upSellValue"), "upsell")
            extras = telephone + meal + other + tourism
            item["totalDailyValue"] = daily_value + extras
            item["totalDailySaleValue"] = daily_sale_value + extras
            item["totalExtrasValuePerDay"] = extras
            item["totalDailyValueVeiculo"] = daily_value + upsell + extras

        taxes = reservation.get("priceTotalTax") or {}
        tax_value = sum(
            parse_number(taxes.get(key), key)
            for key in ("telephoneTaxValue", "mealTaxValue", "otherTaxValue", "dailyTaxValue")
        )
        occurrence = reservation.get("ocurrenceSigot") or {}
        occurrence_value = parse_number(occurrence.get("valorFornecedor"), "ocorrência")
        occurrence_commission = parse_number(occurrence.get("comissaoFornecedor"), "comissão da ocorrência")
        administrative_fee = parse_number(reservation.get("valorTaxaAdministrativa"), "taxa administrativa")
        protection_fee = parse_number(reservation.get("valorTaxaProtecao"), "taxa de proteção")
        coverage_fee = parse_number(reservation.get("valorTaxaCobertura"), "taxa de cobertura")
        percentage = parse_number(reservation.get("percentageCommission"), "percentual de comissão") / 100
        supplier_fees = administrative_fee + protection_fee + coverage_fee
        daily_net = sum(parse_number(item.get("totalDailyValue"), "total diário") for item in prices)
        daily_vehicle = sum(parse_number(item.get("totalDailyValueVeiculo"), "total diário do veículo") for item in prices)
        daily_sale = sum(
            parse_number(item.get("dailySaleValue"), "venda diária")
            + parse_number(item.get("upSellValue"), "upsell")
            for item in prices
        )
        daily_vehicle_base = sum(
            parse_number(item.get("dailyValue"), "diária")
            + parse_number(item.get("upSellValue"), "upsell")
            for item in prices
        )
        calculated_net = daily_net + tax_value + occurrence_value + supplier_fees
        calculated_vehicle_net = daily_vehicle + tax_value + occurrence_value + supplier_fees
        calculated_commission = (daily_sale - supplier_fees) * percentage + occurrence_commission
        vehicle_commission_raw = (daily_vehicle_base - supplier_fees) * percentage + occurrence_commission

        if reservation.get("isHabilitadoComissaoReceberCarro"):
            sale_total = sum(
                parse_number(item.get("totalDailySaleValue"), "venda diária total")
                + parse_number(item.get("upSellValue"), "upsell")
                for item in prices
            )
            calculated_vehicle_net = sale_total + occurrence_value
            calculated_net = calculated_vehicle_net
        elif not reservation.get("isConfidentialRate") and not reservation.get("hasCommissionToReceive"):
            calculated_net -= calculated_commission
            calculated_vehicle_net -= vehicle_commission_raw

        net_value = round(calculated_net, 2)
        vehicle_net_value = round(calculated_vehicle_net, 2)
        commission = round(calculated_commission, 2)
        vehicle_commission = round(vehicle_commission_raw, 2)
        if abs(net_value - expected_net_value) > TREND_BASE_TOLERANCE:
            raise ManualReviewError(
                f"Valor líquido calculado pela Trend (R$ {net_value:.2f}) diverge do "
                f"{'valor devido' if is_fto else 'SEM EXTRA'} (R$ {expected_net_value:.2f}) acima da "
                f"tolerância de R$ {TREND_BASE_TOLERANCE:.2f}."
            )
        # A comissão exibida/calculada pela Trend pode divergir da planilha. Isso não altera
        # o boleto: a trava financeira obrigatória é o valor líquido validado acima.
        # Mantemos a comissão da própria Trend para que o payload permaneça coerente com o portal.
    else:
        # Compatibilidade com respostas antigas e com os testes unitários sem detalhamento diário.
        net_value = expected_net_value
        vehicle_net_value = expected_net_value
        commission = expected_commission
        vehicle_commission = round(parse_number(reservation.get("commissionValueVeiculo"), "comissão do veículo"), 2)

    voucher_info = next((item for item in files_info if int(item.get("reservationId") or 0) != 0), None)
    if voucher_info is None:
        voucher_info = next((item for item in files_info if clean_text(item.get("name")) != remote_invoice_name), None)
    if voucher_info is None:
        raise ValueError("Metadados do voucher não foram encontrados para montar a fatura Trend.")

    reservation["totalValue"] = net_value
    reservation["commissionValue"] = commission
    reservation["totalValueVeiculo"] = vehicle_net_value
    reservation["reservationFullValue"] = base_net_value if is_fto else net_value
    reservation["totalValueStr"] = money_string(net_value)
    reservation["totalValueVeiculoStr"] = money_string(vehicle_net_value)
    reservation["totalExtrasValueStr"] = money_string(
        fto_extras.subtotal if is_fto and fto_extras
        else parse_number(record.values.get("extra"), "Extra")
    )
    reservation["commissionValueVeiculo"] = vehicle_commission
    reservation["paymentReceiptFiles"] = [{"ngfName": clean_text(voucher_info.get("name"))}]
    reservation["pricePerDayCount"] = 1
    reservation["showDivReservation"] = is_fto
    reservation["wasChanged"] = False
    reservation["isOnlineInvoiceEnable"] = True
    reservation["isIntegrationOCREnable"] = False
    if isinstance(reservation.get("checkIn"), dict):
        reservation["checkInEdited"] = copy.deepcopy(reservation["checkIn"])
    if isinstance(reservation.get("checkOut"), dict):
        reservation["checkOutEdited"] = copy.deepcopy(reservation["checkOut"])
    reservation["dtIn"] = clean_text(reservation.get("checkInStr")) or reservation.get("dtIn")
    reservation["dtOut"] = clean_text(reservation.get("checkOutStr")) or reservation.get("dtOut")
    if isinstance(reservation.get("priceTotalTax"), dict):
        for key in (
            "dailyTax", "telephoneTax", "mealTax", "otherTax", "complementTax", "dailyTaxValue",
            "dailySaleTaxValue", "telephoneTaxValue", "mealTaxValue", "otherTaxValue", "dailySaleTax",
        ):
            if reservation["priceTotalTax"].get(key) is None:
                reservation["priceTotalTax"][key] = 0

    trend_gross_total = round(net_value + commission, 2)
    payload.update(
        {
            "id": 0,
            "invoiceNumber": contract,
            "invoiceNumberGrouped": None,
            "finalInvoiceNumber": None,
            "totalValue": net_value,
            "totalDiscountValue": None,
            "totalCommission": commission,
            "adjustmentAmount": "",
            "barcode": TREND_BANK_DEPOSIT_BARCODE,
            "supplierId": supplier_id,
            "status": None,
            "obsDivergence": None,
            "isBankDeposit": True,
            "enumStatus": 0,
            "isDivergent": False,
            "hasToChangeInvoiceEndDate": False,
            "hasToChangeInvoiceEndDateMessage": None,
            "productId": 0,
            "invoiceAddDate": trend_date(issue_date),
            "invoiceEndDate": trend_date(due_date),
            "invoiceFiles": [{"ngfName": remote_invoice_name}],
            "filesInfo": files_info,
            "totalValueString": f"{net_value:.2f}",
            "supplierTypeId": 3,
            "permiteVencimentoFuturo": False,
            "isMultaAvariaInvoice": False,
            "isSpecialBilling": False,
            "totalValueVeiculo": vehicle_net_value,
            "sumAmountsVeiculo": f"{trend_gross_total:.2f}",
            "totalValueStr": money_string(net_value),
            "totalValueVeiculoStr": money_string(vehicle_net_value),
            "totalCommissionStr": money_string(commission),
            "totalCommissionVeiculo": vehicle_commission,
            "totalCommissionVeiculoStr": money_string(vehicle_commission),
            "banks": copy.deepcopy(TREND_BANK_DEPOSIT_BANK),
            "dtIn": issue_date.strftime("%d/%m/%Y"),
            "dtOut": due_date.strftime("%d/%m/%Y"),
            "envioFatura": True,
            "totalValueVeiculoString": f"{vehicle_net_value:.2f}",
            "dtSpecialBilling": "01/01/1901",
            "phaseNumber": None,
        }
    )
    return payload


def load_coral_credentials() -> tuple[str, str]:
    if keyring is None:
        raise CoralApiError("A biblioteca keyring não está disponível para acessar o Coral.")
    for credential_key in CORAL_CREDENTIAL_KEYS:
        try:
            username = keyring.get_password(CORAL_CREDENTIAL_SERVICE, f"{credential_key}:usuario") or ""
            password = keyring.get_password(CORAL_CREDENTIAL_SERVICE, f"{credential_key}:senha") or ""
        except Exception:
            continue
        if username and password:
            return username, password
    raise CoralApiError(
        "Acesso do Coral não encontrado neste computador. Salve o acesso no robô de baixar contratos e tente novamente."
    )



# ====================== LOGIN ASSISTIDO CORAL (HUMAN CHECK) ======================
def _coral_is_human_check(status_code, body_text):
    if int(status_code or 0) != 403:
        return False
    text = str(body_text or "")
    return "HumanCheckRequired" in text or "Human verification required" in text


def _coral_find_local_browser():
    import os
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


def _coral_autenticar_navegador(log=None, should_stop=None, timeout_seconds=300, previous_token=""):
    import json as _json
    import os as _os
    import socket as _socket
    import subprocess as _subprocess
    import tempfile as _tempfile
    import time as _time
    from pathlib import Path as _Path
    from urllib.request import urlopen as _urlopen

    _log = log or (lambda msg: None)
    _stop = should_stop or (lambda: False)
    from selenium import webdriver as _webdriver
    from selenium.webdriver.chrome.options import Options as _ChromeOptions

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


class CoralApiClient:
    def __init__(self, session: requests.Session | None = None):
        self.session = session or requests.Session()
        self._last_login_creds: tuple[str, str] = ("", "")
        self._last_token = ""
        self.session.headers.update(
            {
                "Accept": "application/json, text/plain, */*",
                "Origin": "https://coral.aluguefoco.com.br",
                "Referer": "https://coral.aluguefoco.com.br/",
                "User-Agent": f"SistemaFOCO-GeradorFaturas/{APP_VERSION}",
            }
        )

    def close(self) -> None:
        self.session.close()

    def login(self, username: str, password: str, *, force_fresh: bool = False) -> None:
        self._last_login_creds = (username, password)
        try:
            response = self.session.post(
                CORAL_API_BASE_URL + "/api/auth/login",
                json={"login": username, "password": password},
                timeout=(15, 45),
            )
            if _coral_is_human_check(response.status_code, getattr(response, "text", "")):
                sess = _coral_autenticar_navegador(previous_token=self._last_token if force_fresh else "")
                token = clean_text(sess.get("token"))
                if not token:
                    raise CoralApiError("Login assistido no navegador nao retornou token valido.")
                self._last_token = token
                self.session.headers["Authorization"] = f"Bearer {token}"
                if sess.get("user_agent"):
                    self.session.headers["User-Agent"] = str(sess["user_agent"])
                for ck_name, ck_val in (sess.get("cookies") or {}).items():
                    self.session.cookies.set(ck_name, ck_val, domain=".aluguefoco.com.br")
                return
            response.raise_for_status()
            data = response.json()
        except CoralApiError:
            raise
        except (requests.RequestException, ValueError, RuntimeError) as exc:
            raise CoralApiError(f"Falha ao autenticar no Coral: {exc}") from exc
        token = clean_text((data.get("data") or {}).get("token")) if isinstance(data, dict) else ""
        if not token:
            raise CoralApiError("O Coral não retornou um token de acesso válido.")
        self.session.headers["Authorization"] = f"Bearer {token}"

    def get_contract(self, contract: str) -> dict[str, Any]:
        try:
            response = self.session.get(
                CORAL_API_BASE_URL + f"/api/rentagreement/{contract}",
                timeout=(15, 60),
            )
            if response.status_code == 401 and self._last_login_creds[0]:
                self.login(self._last_login_creds[0], self._last_login_creds[1], force_fresh=True)
                response = self.session.get(
                    CORAL_API_BASE_URL + f"/api/rentagreement/{contract}",
                    timeout=(15, 60),
                )
            response.raise_for_status()
            payload = response.json()
        except CoralApiError:
            raise
        except (requests.RequestException, ValueError) as exc:
            raise CoralApiError(f"Falha ao consultar o contrato {contract} no Coral: {exc}") from exc
        data = payload.get("data") if isinstance(payload, dict) else None
        if not isinstance(data, dict):
            raise CoralApiError(f"O Coral não retornou os dados do contrato {contract}.")
        returned_contract = clean_text(data.get("id"))
        if returned_contract and returned_contract.casefold() != contract.casefold():
            raise CoralApiError("O contrato retornado pelo Coral não corresponde ao solicitado.")
        return data


class TrendApiClient:
    def __init__(self, session: requests.Session | None = None):
        self.session = session or requests.Session()
        self.session.headers.update(
            {
                "Accept": "application/json, text/plain, */*",
                "Origin": "https://orig-natrendservicos.grupotrend.com",
                "Referer": "https://orig-natrendservicos.grupotrend.com/",
                "User-Agent": f"SistemaFOCO-GeradorFaturas/{APP_VERSION}",
            }
        )

    def close(self) -> None:
        self.session.close()

    @staticmethod
    def _safe_error_detail(response) -> str:
        try:
            data = response.json()
        except ValueError:
            data = None
        if isinstance(data, dict):
            parts = [clean_text(data.get(key)) for key in ("message", "error", "exceptionMessage", "detail")]
            detail = " | ".join(part for part in parts if part)
        else:
            detail = clean_text(response.text)
        detail = re.sub(r"(?i)bearer\s+[a-z0-9._-]+", "Bearer [oculto]", detail)
        detail = re.sub(r"(?i)(password|senha|token)\s*[:=]\s*[^,;\s]+", r"\1=[oculto]", detail)
        return detail[:300]

    def _request(self, method: str, path: str, *, mutating: bool = False, **kwargs):
        url = TREND_API_BASE_URL + path
        try:
            response = self.session.request(method, url, allow_redirects=False, timeout=(15, 90), **kwargs)
        except requests.RequestException as exc:
            if mutating:
                raise TrendAmbiguousResult(
                    f"Resultado indeterminado em {path}; não repetir automaticamente. Motivo: {exc}"
                ) from exc
            raise TrendApiError(f"Falha de comunicação com a Trend em {path}: {exc}") from exc
        if 200 <= response.status_code < 300:
            return response
        detail = self._safe_error_detail(response)
        if mutating and response.status_code >= 500:
            suffix = f" Detalhe da Trend: {detail}" if detail else ""
            raise TrendAmbiguousResult(
                f"Trend retornou HTTP {response.status_code} após operação de gravação; "
                f"não repetir automaticamente.{suffix}"
            )
        raise TrendApiError(f"Trend recusou {path}: HTTP {response.status_code}. {detail}")

    @staticmethod
    def _json(response, label: str):
        try:
            return response.json()
        except ValueError as exc:
            raise TrendApiError(f"Resposta inválida da Trend em {label}.") from exc

    def login(self, access_code: str, username: str, password: str) -> dict[str, Any]:
        try:
            parsed_access_code = int(access_code.strip())
        except ValueError as exc:
            raise ValueError("Código de acesso da Trend deve ser numérico.") from exc
        response = self._request(
            "POST",
            "/api/account/login",
            json={
                "rememberMe": True,
                "accessCode": parsed_access_code,
                "userName": username.strip(),
                "password": password,
                "Origin": None,
                "language": "pt-BR",
            },
        )
        data = self._json(response, "login")
        if not isinstance(data, dict) or not data.get("id"):
            raise TrendApiError("Login da Trend não foi confirmado.")
        self._request("POST", "/api/account/getUserClaim?claimName=ProviderId")
        return data

    def search_by_locator(self, locator: str) -> tuple[dict[str, Any], dict[str, Any]]:
        response = self._request(
            "POST",
            "/api/hotelservice/getPendingInvoicesReservations",
            json=build_trend_search_payload(locator),
        )
        data = self._json(response, "busca por localizador")
        items = data.get("listModel") if isinstance(data, dict) else None
        if not isinstance(items, list) or not items:
            raise ValueError(f"Nenhum faturamento pendente encontrado para o localizador {locator}.")
        exact = [item for item in items if clean_text(item.get("confLocalizador")).casefold() == locator.casefold()]
        if len(exact) != 1:
            raise ValueError(f"A busca do localizador {locator} não retornou exatamente uma reserva correspondente.")
        return exact[0], data

    def get_invoice_base(self, reservation_id: int) -> dict[str, Any]:
        response = self._request(
            "POST",
            "/api/hotelservice/getPendingInvoicesReservationsAndPrices",
            json=[
                {
                    "reservationId": reservation_id,
                    "isMultaAvariaVeiculo": False,
                    "companyToInvoicing": 1,
                    "permiteVencimentoFuturo": False,
                    "dtSpecialBilling": None,
                }
            ],
        )
        data = self._json(response, "dados da fatura")
        if not isinstance(data, dict):
            raise TrendApiError("A Trend não retornou o objeto-base da fatura.")
        return data

    def validate_barcode(self, payload: dict[str, Any]) -> None:
        response = self._request("POST", "/api/hotelservice/isBarcodeValid", json=payload)
        if self._json(response, "validação de depósito") is not True:
            raise ValueError("A Trend não aceitou a configuração de depósito bancário.")

    def invoice_exists(self, payload: dict[str, Any]) -> bool:
        response = self._request("POST", "/api/hotelservice/existsInvoiceNumber", json=payload)
        return self._json(response, "validação do número da fatura") is True

    def upload_documents(self, context: TrendBillingContext) -> None:
        with context.invoice_pdf.open("rb") as invoice_file, context.voucher_pdf.open("rb") as voucher_file:
            files = [
                ("file[0]", (context.remote_invoice_name, invoice_file, "application/pdf")),
                ("file[1]", (context.remote_voucher_name, voucher_file, "application/pdf")),
            ]
            response = self._request(
                "POST",
                "/api/hotelservice/uploadPDF/?isIntegrationOCREnable=false&isOnlineInvoiceEnable=true",
                mutating=True,
                files=files,
                data={"otherInfo": json.dumps(context.files_info, ensure_ascii=False, separators=(",", ":"))},
            )
        data = self._json(response, "upload dos PDFs")
        if not isinstance(data, dict) or "sucesso" not in clean_text(data.get("message")).casefold():
            raise TrendAmbiguousResult("A Trend não confirmou claramente o upload dos PDFs.")

    def save_invoice(self, payload: dict[str, Any]) -> None:
        self._request("POST", "/api/hotelservice/saveInvoices", mutating=True, json=payload)

    def get_invoice_details(self, invoice_number: str) -> dict[str, Any] | None:
        try:
            response = self._request(
                "POST",
                "/api/hotelservice/getInvoiceDetails",
                json={"invoiceNumber": invoice_number, "phaseNumber": 0, "companyToInvoicing": 1},
            )
            data = self._json(response, "confirmação da fatura")
            return data if isinstance(data, dict) and data.get("id") else None
        except TrendApiError:
            return None


def build_trend_billing_context(
    client: TrendApiClient,
    record: InvoiceRecord,
    invoice_dir: Path,
    voucher_dir: Path,
    issue_date: datetime,
    coral_client: CoralApiClient | None = None,
) -> TrendBillingContext:
    locator = clean_text(record.values.get("reserva"))
    if not locator:
        raise ValueError("Código da reserva/localizador vazio.")
    invoice_pdf, voucher_pdf = locate_billing_documents(record, invoice_dir, voucher_dir)
    search_item, search_data = client.search_by_locator(locator)
    if search_item.get("isMultaAvariaVeiculo") is True:
        raise DamageVoucherPendingError(
            "A Trend identificou faturamento de multa/avaria. É necessário unir a vistoria ao voucher."
        )
    reservation_id = int(search_item.get("reservationId") or 0)
    supplier_id = int(search_data.get("supplierId") or 0)
    if not reservation_id or not supplier_id:
        raise ValueError("A Trend não retornou reservationId e supplierId válidos.")

    expected_net = round(parse_number(record.values.get("sem_extra"), "SEM EXTRA"), 2)
    trend_net = round(parse_number(search_item.get("totalValue"), "valor líquido da Trend"), 2)
    validate_trend_base_value(expected_net, trend_net)

    fto_extras = None
    if billing_mode(record) == "FTO":
        if coral_client is None:
            raise CoralApiError("O faturamento FTO exige consulta ao Coral.")
        coral_contract = coral_client.get_contract(record.contract)
        ensure_no_damage_in_coral(coral_contract)
        fto_extras = extract_fto_extras(coral_contract)
        validate_fto_values(record, coral_contract, fto_extras)

    base_model = client.get_invoice_base(reservation_id)
    ensure_no_damage_in_trend(base_model)
    reservations = base_model.get("reservationsPrices") or []
    if len(reservations) != 1 or int(reservations[0].get("reservationId") or 0) != reservation_id:
        raise ValueError("A resposta detalhada da Trend não corresponde à reserva pesquisada.")

    due_date = issue_date + timedelta(days=15)
    stamp = datetime.now().strftime("%H%M%S")
    contract = record.contract
    remote_invoice_name = f"{supplier_id}_{due_date:%Y%m%d}_{contract}_{stamp}_0.pdf"
    remote_voucher_name = f"{supplier_id}_{due_date:%Y%m%d}_{contract}_{stamp}_{reservation_id}_0.pdf"
    files_info = [
        {
            "reservationId": 0,
            "invoiceNumber": contract,
            "productId": 0,
            "name": remote_invoice_name,
            "size": invoice_pdf.stat().st_size,
            "hasToExclude": False,
        },
        {
            "reservationId": reservation_id,
            "invoiceNumber": contract,
            "productId": int(search_item.get("productId") or 101),
            "name": remote_voucher_name,
            "size": voucher_pdf.stat().st_size,
            "hasToExclude": False,
        },
    ]
    payload = prepare_trend_invoice_payload(
        base_model,
        record,
        supplier_id=supplier_id,
        issue_date=issue_date,
        files_info=files_info,
        remote_invoice_name=remote_invoice_name,
        fto_extras=fto_extras,
    )
    return TrendBillingContext(
        record=record,
        invoice_pdf=invoice_pdf,
        voucher_pdf=voucher_pdf,
        reservation_id=reservation_id,
        supplier_id=supplier_id,
        payload=payload,
        files_info=files_info,
        remote_invoice_name=remote_invoice_name,
        remote_voucher_name=remote_voucher_name,
    )


def write_billing_checkpoint(result: BillingResult) -> Path:
    root = Path(os.environ.get("LOCALAPPDATA", str(Path.home()))) / "SistemaFOCO" / "gerador_faturas"
    root.mkdir(parents=True, exist_ok=True)
    path = root / f"faturamento_trend_{datetime.now():%Y%m%d}.jsonl"
    event = {
        "timestamp": datetime.now().isoformat(timespec="seconds"),
        "row": result.row_number,
        "contract": result.contract,
        "locator": result.locator,
        "status": result.status,
        "detail": result.detail,
    }
    with path.open("a", encoding="utf-8") as file:
        file.write(json.dumps(event, ensure_ascii=False) + "\n")
    return path


def load_billing_checkpoint_statuses() -> dict[str, str]:
    root = Path(os.environ.get("LOCALAPPDATA", str(Path.home()))) / "SistemaFOCO" / "gerador_faturas"
    statuses: dict[str, str] = {}
    if not root.is_dir():
        return statuses
    for path in sorted(root.glob("faturamento_trend_*.jsonl")):
        try:
            for line in path.read_text(encoding="utf-8").splitlines():
                event = json.loads(line)
                contract = clean_text(event.get("contract")).casefold()
                if contract:
                    statuses[contract] = clean_text(event.get("status"))
        except (OSError, ValueError, TypeError):
            continue
    return statuses


def write_billing_report(results: list[BillingResult], output_dir: Path, validate_only: bool) -> Path:
    mode = "Validacao" if validate_only else "Envio"
    path = output_dir / f"Relatorio_Trend_{mode}_{datetime.now():%Y%m%d_%H%M%S}.xlsx"
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Trend"
    worksheet.append(["Linha", "Contrato", "Localizador", "Status", "Detalhe"])
    for result in results:
        worksheet.append([result.row_number, result.contract, result.locator, result.status, result.detail])
    worksheet.freeze_panes = "A2"
    worksheet.auto_filter.ref = f"A1:E{max(1, worksheet.max_row)}"
    for column, width in {"A": 10, "B": 22, "C": 22, "D": 18, "E": 80}.items():
        worksheet.column_dimensions[column].width = width
    for cell in worksheet[1]:
        cell.font = cell.font.copy(bold=True, color="FFFFFF")
        cell.fill = cell.fill.copy(fill_type="solid", fgColor="D90812")
    workbook.save(path)
    return path


def process_trend_billing(
    records: list[InvoiceRecord],
    *,
    access_code: str,
    username: str,
    password: str,
    invoice_dir: Path,
    voucher_dir: Path,
    validate_only: bool,
    log: Callable[[str], None] = print,
    on_progress: Callable[[int, int], None] = lambda current, total: None,
    wait_if_paused: Callable[[], None] = lambda: None,
    should_stop: Callable[[], bool] = lambda: False,
    client_factory: Callable[[], TrendApiClient] = TrendApiClient,
    coral_client_factory: Callable[[], CoralApiClient] = CoralApiClient,
) -> list[BillingResult]:
    if not access_code.strip() or not username.strip() or not password:
        raise ValueError("Preencha código de acesso, usuário e senha da Trend.")
    client = client_factory()
    coral_client: CoralApiClient | None = None
    results: list[BillingResult] = []
    previous_statuses = load_billing_checkpoint_statuses()
    blocking_statuses = {"INDETERMINADO", "BLOQUEADO", "VALIDADO_BLOQUEADO"}
    try:
        log("TREND API: autenticando.")
        client.login(access_code, username, password)
        log("TREND API: autenticação confirmada.")
        if any(billing_mode(record) == "FTO" for record in records):
            coral_username, coral_password = load_coral_credentials()
            coral_client = coral_client_factory()
            log("CORAL API: autenticando para validar os extras FTO.")
            coral_client.login(coral_username, coral_password)
            log("CORAL API: autenticação confirmada.")
        issue_date = datetime.now().replace(hour=0, minute=0, second=0, microsecond=0)
        for index, record in enumerate(records, start=1):
            wait_if_paused()
            if should_stop():
                raise GenerationCancelled("Parada solicitada pelo usuário.")
            contract = record.contract
            locator = clean_text(record.values.get("reserva"))
            on_progress(index - 1, len(records))
            try:
                previous_blocked = previous_statuses.get(contract.casefold()) in blocking_statuses
                if previous_blocked:
                    details = client.get_invoice_details(contract)
                    if details:
                        status = clean_text(details.get("status")) or "registrada"
                        result = BillingResult(record.row_number, contract, locator, "FATURADO", f"Reconciliação confirmou a fatura com status {status}.")
                        results.append(result)
                        write_billing_checkpoint(result)
                        log(f"{contract}: {result.status} — {result.detail}")
                        continue
                    if not validate_only:
                        result = BillingResult(record.row_number, contract, locator, "BLOQUEADO", "Execução anterior terminou indeterminada; conferir manualmente antes de novo envio.")
                        results.append(result)
                        write_billing_checkpoint(result)
                        log(f"{contract}: {result.status} — {result.detail}")
                        continue
                    log(f"{contract}: existe bloqueio anterior; a validação continuará sem upload nem gravação.")
                log(f"[{index}/{len(records)}] {contract}: consultando localizador {locator}.")
                if billing_mode(record) == "FTO":
                    log(f"{contract}: comparando os itens extras do Coral com a planilha.")
                context = build_trend_billing_context(
                    client, record, invoice_dir, voucher_dir, issue_date, coral_client=coral_client
                )
                client.validate_barcode(context.payload)
                if client.invoice_exists(context.payload):
                    details = client.get_invoice_details(contract)
                    if details:
                        result = BillingResult(record.row_number, contract, locator, "JÁ EXISTE", "Fatura já registrada na Trend; nenhum envio realizado.")
                    else:
                        result = BillingResult(record.row_number, contract, locator, "BLOQUEADO", "Número de fatura já existe, mas os detalhes não puderam ser reconciliados.")
                    results.append(result)
                    write_billing_checkpoint(result)
                    log(f"{contract}: {result.status} — {result.detail}")
                    continue

                if validate_only:
                    if previous_blocked:
                        result = BillingResult(
                            record.row_number,
                            contract,
                            locator,
                            "VALIDADO_BLOQUEADO",
                            "Reserva, valores e dois PDFs validados; nada foi enviado. O bloqueio anterior continua ativo para envio.",
                        )
                    else:
                        result = BillingResult(record.row_number, contract, locator, "VALIDADO", "Reserva, valores e dois PDFs validados; nada foi enviado.")
                    results.append(result)
                    write_billing_checkpoint(result)
                    if previous_blocked:
                        log(f"{contract}: validado, mas continua bloqueado para envio por causa da execução anterior.")
                    else:
                        log(f"{contract}: pronto para faturar (modo validação).")
                    continue

                log(f"{contract}: enviando os dois PDFs uma única vez.")
                client.upload_documents(context)
                log(f"{contract}: gravando fatura uma única vez.")
                try:
                    client.save_invoice(context.payload)
                except Exception as exc:
                    raise TrendAmbiguousResult(
                        f"Os PDFs foram aceitos, mas a gravação da fatura não foi confirmada; não repetir automaticamente. Motivo: {exc}"
                    ) from exc
                details = client.get_invoice_details(contract)
                if not details:
                    raise TrendAmbiguousResult("A Trend recebeu o envio, mas a fatura não pôde ser confirmada depois da gravação.")
                status = clean_text(details.get("status")) or "registrada"
                result = BillingResult(record.row_number, contract, locator, "FATURADO", f"Confirmado na Trend com status {status}.")
                results.append(result)
                write_billing_checkpoint(result)
                log(f"{contract}: faturado e confirmado com status {status}.")
            except TrendAmbiguousResult as exc:
                details = client.get_invoice_details(contract) if contract else None
                if details:
                    status = clean_text(details.get("status")) or "registrada"
                    result = BillingResult(record.row_number, contract, locator, "FATURADO", f"Reconciliação confirmou a fatura com status {status}.")
                else:
                    result = BillingResult(record.row_number, contract, locator, "INDETERMINADO", str(exc))
                results.append(result)
                write_billing_checkpoint(result)
                log(f"{contract}: {result.status} — {result.detail}")
            except ExtraDivergenceError as exc:
                result = BillingResult(record.row_number, contract, locator, "DIVERGÊNCIA EXTRAS", str(exc))
                results.append(result)
                write_billing_checkpoint(result)
                log(f"{contract}: DIVERGÊNCIA EXTRAS — {exc} Nenhum arquivo foi enviado.")
            except DamageVoucherPendingError as exc:
                result = BillingResult(record.row_number, contract, locator, "AVARIA PENDENTE", str(exc))
                results.append(result)
                write_billing_checkpoint(result)
                log(f"{contract}: AVARIA PENDENTE — {exc} Nenhum arquivo foi enviado.")
            except ManualReviewError as exc:
                result = BillingResult(record.row_number, contract, locator, "ANÁLISE MANUAL", str(exc))
                results.append(result)
                write_billing_checkpoint(result)
                log(f"{contract}: ANÁLISE MANUAL — {exc} Nenhum arquivo foi enviado.")
            except Exception as exc:
                result = BillingResult(record.row_number, contract, locator, "ERRO", str(exc))
                results.append(result)
                write_billing_checkpoint(result)
                log(f"{contract}: erro — {exc}")
            finally:
                on_progress(index, len(records))
        return results
    finally:
        if coral_client is not None:
            coral_client.close()
        client.close()


class RoboGeradorFaturasApp:
    def __init__(self, root):
        ctk.set_appearance_mode("light")
        self.root = root
        self.root.title(APP_TITLE)
        self.root.geometry("960x740")
        self.root.minsize(850, 650)
        self.root.configure(bg=BACKGROUND)
        self.logo_image = None

        self.input_path = ctk.StringVar()
        self.template_path = ctk.StringVar(value=str(find_default_template() or ""))
        self.output_dir = ctk.StringVar()
        self.sheet_name = ctk.StringVar()
        self.summary_text = ctk.StringVar(value="Selecione a planilha para validar os dados.")
        self.status_text = ctk.StringVar(value="Pronto")
        self.progress = ctk.DoubleVar(value=0)
        self.pause_event = threading.Event()
        self.pause_event.set()
        self.stop_event = threading.Event()
        self.running = False
        self.last_output_dir: Path | None = None

        self.trend_access_code = ctk.StringVar()
        self.trend_username = ctk.StringVar()
        self.trend_password = ctk.StringVar()
        self.billing_invoice_dir = ctk.StringVar()
        self.billing_voucher_dir = ctk.StringVar()
        self.billing_validate_only = ctk.BooleanVar(value=True)
        self.billing_summary_text = ctk.StringVar(value="Use a mesma planilha da geração e selecione as duas pastas de PDFs.")
        self.billing_status_text = ctk.StringVar(value="Modo seguro: somente validar")
        self.billing_progress = ctk.DoubleVar(value=0)
        self.billing_pause_event = threading.Event()
        self.billing_pause_event.set()
        self.billing_stop_event = threading.Event()
        self.billing_running = False

        self._load_trend_credentials()

        self._build_ui()

    def _load_trend_credentials(self) -> None:
        if keyring is None:
            return
        try:
            self.trend_access_code.set(keyring.get_password(TREND_CREDENTIAL_SERVICE, f"{TREND_CREDENTIAL_KEY}:access_code") or "")
            self.trend_username.set(keyring.get_password(TREND_CREDENTIAL_SERVICE, f"{TREND_CREDENTIAL_KEY}:username") or "")
            self.trend_password.set(keyring.get_password(TREND_CREDENTIAL_SERVICE, f"{TREND_CREDENTIAL_KEY}:password") or "")
        except Exception:
            pass

    def _save_trend_credentials(self) -> None:
        if keyring is None:
            messagebox.showwarning("Salvar acesso", "A biblioteca keyring não está disponível.")
            return
        values = {
            "access_code": self.trend_access_code.get().strip(),
            "username": self.trend_username.get().strip(),
            "password": self.trend_password.get(),
        }
        if not all(values.values()):
            messagebox.showwarning("Salvar acesso", "Preencha código de acesso, usuário e senha.")
            return
        try:
            for name, value in values.items():
                keyring.set_password(TREND_CREDENTIAL_SERVICE, f"{TREND_CREDENTIAL_KEY}:{name}", value)
            messagebox.showinfo("Salvar acesso", "Acesso da Trend salvo com segurança neste computador.")
        except Exception as exc:
            messagebox.showerror("Salvar acesso", f"Não foi possível salvar o acesso:\n{exc}")

    def _build_ui(self) -> None:
        container = ctk.CTkFrame(self.root, fg_color=BACKGROUND, corner_radius=0)
        container.pack(fill="both", expand=True, padx=16, pady=14)

        header = ctk.CTkFrame(container, fg_color=CARD, border_width=1, border_color=CARD_BORDER, corner_radius=16)
        header.pack(fill="x", pady=(0, 8))
        title_box = ctk.CTkFrame(header, fg_color="transparent")
        title_box.pack(fill="x", padx=18, pady=10)
        logo_path = find_logo_path()
        if logo_path:
            try:
                logo = Image.open(logo_path)
                self.logo_image = ctk.CTkImage(light_image=logo, dark_image=logo, size=(116, 53))
                ctk.CTkLabel(title_box, text="", image=self.logo_image, width=116, height=53).pack(side="left", padx=(0, 16))
            except Exception:
                self.logo_image = None
        title_text = ctk.CTkFrame(title_box, fg_color="transparent")
        title_text.pack(side="left", fill="y")
        ctk.CTkLabel(title_text, text="Gerador de Faturas", font=("Segoe UI", 22, "bold"), text_color=TEXT).pack(anchor="w")
        ctk.CTkLabel(title_text, text="PDF e faturamento Trend", font=("Segoe UI", 11), text_color=MUTED).pack(anchor="w", pady=(1, 0))
        ctk.CTkLabel(
            title_box,
            text=f"v{APP_VERSION}",
            font=("Segoe UI", 10, "bold"),
            text_color=FOCO_RED,
            fg_color=FOCO_RED_SOFT,
            corner_radius=10,
            width=58,
            height=26,
        ).pack(side="right")

        self.tabview = ctk.CTkTabview(
            container,
            fg_color=BACKGROUND,
            segmented_button_selected_color=FOCO_RED,
            segmented_button_selected_hover_color=FOCO_RED_HOVER,
            segmented_button_unselected_color="#E9E5E2",
            segmented_button_unselected_hover_color="#DDD7D3",
            text_color=TEXT,
            corner_radius=12,
        )
        self.tabview.pack(fill="both", expand=True)
        generate_tab = self.tabview.add("Gerar PDFs")
        billing_tab = self.tabview.add("Faturar")
        generate_tab.configure(fg_color=BACKGROUND)
        billing_tab.configure(fg_color=BACKGROUND)

        generate_tab.grid_columnconfigure(0, weight=1)
        generate_tab.grid_rowconfigure(1, weight=1)

        form = ctk.CTkFrame(generate_tab, fg_color=CARD, border_width=1, border_color=CARD_BORDER, corner_radius=14)
        form.grid(row=0, column=0, sticky="ew", pady=(0, 8))
        form.grid_columnconfigure(0, weight=1)
        self._section_title(form, "Arquivos para geração", "Selecione a base, a saída e o modelo.")
        self._file_row(form, 1, "Planilha", self.input_path, "Selecionar", self._select_input)

        ctk.CTkLabel(form, text="Aba", font=("Segoe UI", 11, "bold"), text_color=TEXT).grid(row=3, column=0, sticky="w", padx=14, pady=(7, 3))
        self.sheet_combo = ctk.CTkComboBox(
            form,
            variable=self.sheet_name,
            values=[],
            command=lambda _value: self._preview(),
            height=34,
            corner_radius=8,
            border_color=CARD_BORDER,
            button_color=FOCO_RED,
            button_hover_color=FOCO_RED_HOVER,
        )
        self.sheet_combo.grid(row=4, column=0, columnspan=2, sticky="ew", padx=14)

        self._file_row(form, 5, "Pasta de saída", self.output_dir, "Escolher", self._select_output)
        self._file_row(form, 7, "Modelo oficial", self.template_path, "Trocar", self._select_template, bottom=12)

        operation = ctk.CTkFrame(generate_tab, fg_color=CARD, border_width=1, border_color=CARD_BORDER, corner_radius=14)
        operation.grid(row=1, column=0, sticky="nsew")
        operation.grid_columnconfigure(0, weight=1)
        operation.grid_rowconfigure(4, weight=1)
        operation_top = ctk.CTkFrame(operation, fg_color="transparent")
        operation_top.grid(row=0, column=0, sticky="ew", padx=14, pady=(10, 6))
        ctk.CTkLabel(operation_top, text="Execução", font=("Segoe UI", 13, "bold"), text_color=TEXT).pack(side="left")
        actions_inner = ctk.CTkFrame(operation_top, fg_color="transparent")
        actions_inner.pack(side="right")
        self.start_button = ctk.CTkButton(actions_inner, text="Iniciar geração", command=self._start, fg_color=FOCO_RED, hover_color=FOCO_RED_HOVER, height=36, corner_radius=9, font=("Segoe UI", 12, "bold"))
        self.start_button.pack(side="left")
        self.pause_button = self._secondary_button(actions_inner, "Pausar", self._toggle_pause, state="disabled")
        self.pause_button.pack(side="left", padx=6)
        self.stop_button = self._secondary_button(actions_inner, "Parar", self._stop, danger=True, state="disabled")
        self.stop_button.pack(side="left")
        self.open_button = self._secondary_button(actions_inner, "Abrir pasta", self._open_output)
        self.open_button.pack(side="left", padx=(6, 0))

        ctk.CTkLabel(operation, textvariable=self.summary_text, font=("Segoe UI", 11), text_color=FOCO_RED, wraplength=850, justify="left").grid(row=1, column=0, sticky="w", padx=14, pady=(0, 6))
        ctk.CTkLabel(operation, textvariable=self.status_text, font=("Segoe UI", 11, "bold"), text_color=TEXT).grid(row=2, column=0, sticky="w", padx=14, pady=(0, 4))
        self.progress_bar = ctk.CTkProgressBar(operation, variable=self.progress, progress_color=FOCO_RED, fg_color="#ECE8E5", height=8, corner_radius=4)
        self.progress_bar.grid(row=3, column=0, sticky="ew", padx=14, pady=(0, 8))
        self.log_box = ctk.CTkTextbox(operation, height=95, corner_radius=8, fg_color="#FAFAFA", border_width=1, border_color=CARD_BORDER, font=("Consolas", 10))
        self.log_box.grid(row=4, column=0, sticky="nsew", padx=14, pady=(0, 12))
        self.log_box.configure(state="disabled")

        self._build_billing_tab(billing_tab)

    def _build_billing_tab(self, parent) -> None:
        parent.grid_columnconfigure(0, weight=1)
        parent.grid_rowconfigure(0, weight=1)
        scroll = ctk.CTkScrollableFrame(parent, fg_color=BACKGROUND, corner_radius=0)
        scroll.grid(row=0, column=0, sticky="nsew", pady=(0, 8))

        source = ctk.CTkFrame(scroll, fg_color=CARD, border_width=1, border_color=CARD_BORDER, corner_radius=14)
        source.pack(fill="x", pady=(0, 8))
        source.grid_columnconfigure(0, weight=1)
        self._section_title(source, "Arquivos do faturamento", "Base, faturas e vouchers.")
        self._file_row(source, 1, "Planilha", self.input_path, "Selecionar", self._select_input)
        ctk.CTkLabel(source, text="Aba", font=("Segoe UI", 11, "bold"), text_color=TEXT).grid(row=3, column=0, sticky="w", padx=14, pady=(7, 3))
        self.billing_sheet_combo = ctk.CTkComboBox(
            source,
            variable=self.sheet_name,
            values=[],
            height=34,
            corner_radius=8,
            border_color=CARD_BORDER,
            button_color=FOCO_RED,
            button_hover_color=FOCO_RED_HOVER,
        )
        self.billing_sheet_combo.grid(row=4, column=0, columnspan=2, sticky="ew", padx=14)
        self._file_row(source, 5, "Pasta das faturas", self.billing_invoice_dir, "Escolher", self._select_billing_invoice_dir)
        self._file_row(source, 7, "Pasta dos vouchers", self.billing_voucher_dir, "Escolher", self._select_billing_voucher_dir, bottom=12)

        access = ctk.CTkFrame(scroll, fg_color=CARD, border_width=1, border_color=CARD_BORDER, corner_radius=14)
        access.pack(fill="x")
        access.grid_columnconfigure((0, 1, 2), weight=1)
        self._section_title(access, "Acesso Trend", "Credenciais salvas com segurança neste computador.", columns=3)
        labels = (("Código de acesso", self.trend_access_code, False), ("Usuário", self.trend_username, False), ("Senha", self.trend_password, True))
        for column, (label, variable, secret) in enumerate(labels):
            ctk.CTkLabel(access, text=label, font=("Segoe UI", 11, "bold"), text_color=TEXT).grid(row=1, column=column, sticky="w", padx=(14 if column == 0 else 7, 7), pady=(5, 3))
            ctk.CTkEntry(access, textvariable=variable, show="*" if secret else "", height=34, corner_radius=8, border_color=CARD_BORDER).grid(row=2, column=column, sticky="ew", padx=(14 if column == 0 else 7, 14 if column == 2 else 7))
        self._secondary_button(access, "Salvar acesso", self._save_trend_credentials).grid(row=3, column=0, sticky="w", padx=14, pady=(8, 12))

        operation = ctk.CTkFrame(parent, fg_color=CARD, border_width=1, border_color=CARD_BORDER, corner_radius=14)
        operation.grid(row=1, column=0, sticky="ew")
        operation.grid_columnconfigure(0, weight=1)
        operation.grid_columnconfigure(1, weight=0)
        operation.grid_rowconfigure(3, weight=1)
        ctk.CTkCheckBox(
            operation,
            text="Somente validar (não envia)",
            variable=self.billing_validate_only,
            command=self._update_billing_mode,
            fg_color=FOCO_RED,
            hover_color=FOCO_RED_HOVER,
            text_color=TEXT,
            font=("Segoe UI", 11, "bold"),
        ).grid(row=0, column=0, sticky="w", padx=14, pady=(10, 6))

        inner = ctk.CTkFrame(operation, fg_color="transparent")
        inner.grid(row=0, column=1, sticky="e", padx=14, pady=(8, 5))
        self.billing_start_button = ctk.CTkButton(inner, text="Validar faturamento", command=self._start_billing, height=36, corner_radius=9, fg_color=FOCO_RED, hover_color=FOCO_RED_HOVER, font=("Segoe UI", 12, "bold"))
        self.billing_start_button.pack(side="left")
        self.billing_pause_button = self._secondary_button(inner, "Pausar", self._toggle_billing_pause, state="disabled")
        self.billing_pause_button.pack(side="left", padx=6)
        self.billing_stop_button = self._secondary_button(inner, "Parar", self._stop_billing, danger=True, state="disabled")
        self.billing_stop_button.pack(side="left")

        ctk.CTkLabel(operation, textvariable=self.billing_status_text, font=("Segoe UI", 11, "bold"), text_color=TEXT).grid(row=1, column=0, columnspan=2, sticky="w", padx=14, pady=(0, 4))
        self.billing_progress_bar = ctk.CTkProgressBar(operation, variable=self.billing_progress, progress_color=FOCO_RED, fg_color="#ECE8E5", height=8, corner_radius=4)
        self.billing_progress_bar.grid(row=2, column=0, columnspan=2, sticky="ew", padx=14, pady=(0, 7))
        self.billing_log_box = ctk.CTkTextbox(operation, height=88, corner_radius=8, fg_color="#FAFAFA", border_width=1, border_color=CARD_BORDER, font=("Consolas", 10))
        self.billing_log_box.grid(row=3, column=0, columnspan=2, sticky="nsew", padx=14, pady=(0, 11))
        self.billing_log_box.configure(state="disabled")

    def _file_row(self, parent, row: int, label: str, variable, button_text: str, command, bottom: int = 0) -> None:
        ctk.CTkLabel(parent, text=label, font=("Segoe UI", 11, "bold"), text_color=TEXT).grid(row=row, column=0, sticky="w", padx=14, pady=(7, 3))
        entry = ctk.CTkEntry(parent, textvariable=variable, height=34, corner_radius=8, border_color=CARD_BORDER)
        entry.grid(row=row + 1, column=0, sticky="ew", padx=(14, 8), pady=(0, bottom))
        self._secondary_button(parent, button_text, command, width=94).grid(row=row + 1, column=1, padx=(0, 14), pady=(0, bottom))

    def _section_title(self, parent, title: str, subtitle: str = "", columns: int = 2) -> None:
        box = ctk.CTkFrame(parent, fg_color="transparent")
        box.grid(row=0, column=0, columnspan=columns, sticky="ew", padx=14, pady=(10, 1))
        ctk.CTkLabel(box, text=title, font=("Segoe UI", 13, "bold"), text_color=TEXT).pack(side="left")
        if subtitle:
            ctk.CTkLabel(box, text=subtitle, font=("Segoe UI", 10), text_color=MUTED).pack(side="left", padx=(8, 0))

    def _secondary_button(self, parent, text: str, command, *, danger: bool = False, state: str = "normal", width: int = 88):
        return ctk.CTkButton(
            parent,
            text=text,
            command=command,
            width=width,
            height=34,
            corner_radius=8,
            fg_color="#FFFFFF",
            text_color=FOCO_RED if danger else TEXT,
            hover_color=FOCO_RED_SOFT if danger else "#F0EDEA",
            border_width=1,
            border_color="#F0BFC2" if danger else CARD_BORDER,
            state=state,
            font=("Segoe UI", 11),
        )

    def _select_input(self) -> None:
        selected = filedialog.askopenfilename(title="Selecione a planilha", filetypes=[("Planilhas Excel", "*.xlsx *.xlsm")])
        if not selected:
            return
        self.input_path.set(selected)
        if not self.output_dir.get().strip():
            self.output_dir.set(str(Path(selected).parent / f"Faturas_{datetime.now():%Y%m%d_%H%M%S}"))
        if not self.billing_invoice_dir.get().strip():
            self.billing_invoice_dir.set(self.output_dir.get())
        try:
            sheets = list_input_sheets(Path(selected))
            self.sheet_combo.configure(values=sheets)
            if hasattr(self, "billing_sheet_combo"):
                self.billing_sheet_combo.configure(values=sheets)
            preferred = next((name for name in sheets if normalize_header(name) in {"reservas", "dados", "base"}), sheets[0])
            self.sheet_name.set(preferred)
            self._preview()
        except Exception as exc:
            self.summary_text.set(f"Não foi possível ler a planilha: {exc}")
            messagebox.showerror("Planilha inválida", str(exc))

    def _select_output(self) -> None:
        selected = filedialog.askdirectory(title="Selecione a pasta de saída")
        if selected:
            self.output_dir.set(selected)
            if not self.billing_invoice_dir.get().strip():
                self.billing_invoice_dir.set(selected)

    def _select_billing_invoice_dir(self) -> None:
        selected = filedialog.askdirectory(title="Selecione a pasta das faturas geradas")
        if selected:
            self.billing_invoice_dir.set(selected)

    def _select_billing_voucher_dir(self) -> None:
        selected = filedialog.askdirectory(title="Selecione a pasta dos vouchers")
        if selected:
            self.billing_voucher_dir.set(selected)

    def _update_billing_mode(self) -> None:
        if self.billing_validate_only.get():
            self.billing_start_button.configure(text="Validar faturamento")
            self.billing_status_text.set("Modo seguro: somente validar")
        else:
            self.billing_start_button.configure(text="Enviar faturamento")
            self.billing_status_text.set("Modo de envio habilitado")

    def _select_template(self) -> None:
        selected = filedialog.askopenfilename(title="Selecione o modelo oficial", filetypes=[("Planilhas Excel", "*.xlsx *.xlsm")])
        if selected:
            try:
                validate_template(Path(selected))
                self.template_path.set(selected)
                self.summary_text.set("Modelo oficial validado. Selecione a planilha de contratos.")
            except Exception as exc:
                messagebox.showerror("Modelo inválido", str(exc))

    def _preview(self) -> None:
        path = Path(self.input_path.get().strip())
        sheet = self.sheet_name.get().strip()
        if not path.is_file() or not sheet:
            return
        try:
            records = read_records(path, sheet)
            contracts = sum(bool(record.contract) for record in records)
            duplicates = contracts - len({record.contract.casefold() for record in records if record.contract})
            duplicate_text = f" • {duplicates} duplicado(s) serão ignorados" if duplicates else ""
            self.summary_text.set(f"{contracts} fatura(s) pronta(s) para gerar{duplicate_text}.")
        except Exception as exc:
            self.summary_text.set(str(exc))

    def _log(self, message: str) -> None:
        timestamped = f"[{datetime.now():%H:%M:%S}] {message}\n"
        def append():
            self.log_box.configure(state="normal")
            self.log_box.insert("end", timestamped)
            self.log_box.see("end")
            self.log_box.configure(state="disabled")
        self.root.after(0, append)

    def _set_progress(self, current: int, total: int) -> None:
        value = current / total if total else 0
        self.root.after(0, lambda: self.progress.set(value))
        self.root.after(0, lambda: self.status_text.set(f"Processando {current} de {total}"))

    def _wait_if_paused(self) -> None:
        while not self.pause_event.wait(timeout=0.2):
            if self.stop_event.is_set():
                raise GenerationCancelled("Parada solicitada pelo usuário.")

    def _start(self) -> None:
        if self.running:
            return
        input_path = Path(self.input_path.get().strip())
        template_path = Path(self.template_path.get().strip())
        output_dir = Path(self.output_dir.get().strip())
        sheet = self.sheet_name.get().strip()
        try:
            if not input_path.is_file():
                raise ValueError("Selecione a planilha de contratos.")
            if not template_path.is_file():
                raise ValueError("O modelo oficial de fatura não foi encontrado.")
            if not sheet:
                raise ValueError("Selecione a aba da planilha.")
            validate_template(template_path)
            read_records(input_path, sheet)
        except Exception as exc:
            messagebox.showerror("Verifique os dados", str(exc))
            return

        self.running = True
        self.stop_event.clear()
        self.pause_event.set()
        self.progress.set(0)
        self.status_text.set("Iniciando...")
        self.start_button.configure(state="disabled")
        self.pause_button.configure(state="normal", text="Pausar")
        self.stop_button.configure(state="normal")
        self.last_output_dir = output_dir
        threading.Thread(
            target=self._run,
            args=(input_path, sheet, template_path, output_dir),
            daemon=True,
        ).start()

    def _run(self, input_path: Path, sheet: str, template_path: Path, output_dir: Path) -> None:
        try:
            results, report = generate_invoices(
                input_path,
                sheet,
                template_path,
                output_dir,
                log=self._log,
                on_progress=self._set_progress,
                wait_if_paused=self._wait_if_paused,
                should_stop=self.stop_event.is_set,
            )
            generated = sum(result.status == "GERADO" for result in results)
            errors = sum(result.status == "ERRO" for result in results)
            ignored = sum(result.status == "IGNORADO" for result in results)
            self.root.after(0, lambda: self.status_text.set(f"Concluído: {generated} geradas, {errors} erros, {ignored} ignoradas"))
            self.root.after(0, lambda: messagebox.showinfo("Faturas concluídas", f"PDFs gerados: {generated}\nErros: {errors}\nIgnorados: {ignored}\n\nRelatório:\n{report}"))
        except GenerationCancelled as exc:
            self._log(str(exc))
            self.root.after(0, lambda: self.status_text.set("Processamento interrompido"))
        except Exception as exc:
            self._log(f"Falha: {exc}")
            self.root.after(0, lambda: self.status_text.set("Erro no processamento"))
            self.root.after(0, lambda: messagebox.showerror("Erro", str(exc)))
        finally:
            self.running = False
            self.root.after(0, self._reset_actions)

    def _reset_actions(self) -> None:
        self.start_button.configure(state="normal")
        self.pause_button.configure(state="disabled", text="Pausar")
        self.stop_button.configure(state="disabled")
        self.pause_event.set()

    def _toggle_pause(self) -> None:
        if not self.running:
            return
        if self.pause_event.is_set():
            self.pause_event.clear()
            self.pause_button.configure(text="Continuar")
            self.status_text.set("Pausado")
            self._log("Processamento pausado após a fatura atual.")
        else:
            self.pause_event.set()
            self.pause_button.configure(text="Pausar")
            self.status_text.set("Continuando...")
            self._log("Processamento retomado.")

    def _stop(self) -> None:
        if self.running:
            self.stop_event.set()
            self.pause_event.set()
            self.status_text.set("Parando após a fatura atual...")
            self._log("Parada solicitada; a exportação em andamento será concluída com segurança.")

    def _open_output(self) -> None:
        path = self.last_output_dir or (Path(self.output_dir.get().strip()) if self.output_dir.get().strip() else None)
        if path and path.exists():
            os.startfile(path)
        else:
            messagebox.showinfo("Pasta de saída", "A pasta ainda não foi criada.")

    def _billing_log(self, message: str) -> None:
        timestamped = f"[{datetime.now():%H:%M:%S}] {message}\n"
        def append():
            self.billing_log_box.configure(state="normal")
            self.billing_log_box.insert("end", timestamped)
            self.billing_log_box.see("end")
            self.billing_log_box.configure(state="disabled")
        self.root.after(0, append)

    def _set_billing_progress(self, current: int, total: int) -> None:
        value = current / total if total else 0
        self.root.after(0, lambda: self.billing_progress.set(value))
        self.root.after(0, lambda: self.billing_status_text.set(f"Processando {current} de {total}"))

    def _wait_if_billing_paused(self) -> None:
        while not self.billing_pause_event.wait(timeout=0.2):
            if self.billing_stop_event.is_set():
                raise GenerationCancelled("Parada solicitada pelo usuário.")

    def _start_billing(self) -> None:
        if self.billing_running or self.running:
            messagebox.showwarning("Processamento em andamento", "Aguarde o processamento atual terminar.")
            return
        input_path = Path(self.input_path.get().strip())
        invoice_dir = Path(self.billing_invoice_dir.get().strip())
        voucher_dir = Path(self.billing_voucher_dir.get().strip())
        sheet = self.sheet_name.get().strip()
        try:
            if not input_path.is_file():
                raise ValueError("Selecione a planilha de contratos.")
            if not sheet:
                raise ValueError("Selecione a aba da planilha.")
            if not invoice_dir.is_dir():
                raise ValueError("Selecione a pasta das faturas geradas.")
            if not voucher_dir.is_dir():
                raise ValueError("Selecione a pasta dos vouchers.")
            records = read_records(input_path, sheet)
            if not self.trend_access_code.get().strip() or not self.trend_username.get().strip() or not self.trend_password.get():
                raise ValueError("Preencha o acesso da Trend.")
        except Exception as exc:
            messagebox.showerror("Verifique os dados", str(exc))
            return

        validate_only = self.billing_validate_only.get()
        if not validate_only:
            confirmed = messagebox.askyesno(
                "Confirmar envio à Trend",
                f"Serão processadas {len(records)} linha(s).\n\n"
                "O robô fará upload da fatura e do voucher e gravará o faturamento na Trend. "
                "Operações financeiras não serão repetidas automaticamente.\n\nDeseja continuar?",
            )
            if not confirmed:
                return

        self.billing_running = True
        self.billing_stop_event.clear()
        self.billing_pause_event.set()
        self.billing_progress.set(0)
        self.billing_start_button.configure(state="disabled")
        self.billing_pause_button.configure(state="normal", text="Pausar")
        self.billing_stop_button.configure(state="normal")
        threading.Thread(
            target=self._run_billing,
            args=(records, invoice_dir, voucher_dir, validate_only),
            daemon=True,
        ).start()

    def _run_billing(self, records: list[InvoiceRecord], invoice_dir: Path, voucher_dir: Path, validate_only: bool) -> None:
        try:
            results = process_trend_billing(
                records,
                access_code=self.trend_access_code.get(),
                username=self.trend_username.get(),
                password=self.trend_password.get(),
                invoice_dir=invoice_dir,
                voucher_dir=voucher_dir,
                validate_only=validate_only,
                log=self._billing_log,
                on_progress=self._set_billing_progress,
                wait_if_paused=self._wait_if_billing_paused,
                should_stop=self.billing_stop_event.is_set,
            )
            report_path = write_billing_report(results, invoice_dir, validate_only)
            self._billing_log(f"Relatório salvo: {report_path}")
            success_status = "VALIDADO" if validate_only else "FATURADO"
            successes = sum(result.status == success_status for result in results)
            errors = sum(result.status in {"ERRO", "BLOQUEADO", "INDETERMINADO"} for result in results)
            existing = sum(result.status == "JÁ EXISTE" for result in results)
            final_status = f"Concluído: {successes} {success_status.lower()}(s), {existing} existentes, {errors} pendências"
            self.root.after(0, lambda: self.billing_status_text.set(final_status))
            self.root.after(
                0,
                lambda: messagebox.showinfo(
                    "Faturamento Trend",
                    f"{final_status}.\n\nRelatório:\n{report_path}\n\n"
                    "O checkpoint foi salvo em AppData\\Local\\SistemaFOCO\\gerador_faturas.",
                ),
            )
        except GenerationCancelled as exc:
            self._billing_log(str(exc))
            self.root.after(0, lambda: self.billing_status_text.set("Processamento interrompido"))
        except Exception as exc:
            self._billing_log(f"Falha: {exc}")
            self.root.after(0, lambda: self.billing_status_text.set("Erro no processamento"))
            self.root.after(0, lambda: messagebox.showerror("Erro Trend", str(exc)))
        finally:
            self.billing_running = False
            self.root.after(0, self._reset_billing_actions)

    def _reset_billing_actions(self) -> None:
        self.billing_start_button.configure(state="normal")
        self.billing_pause_button.configure(state="disabled", text="Pausar")
        self.billing_stop_button.configure(state="disabled")
        self.billing_pause_event.set()
        self._update_billing_mode()

    def _toggle_billing_pause(self) -> None:
        if not self.billing_running:
            return
        if self.billing_pause_event.is_set():
            self.billing_pause_event.clear()
            self.billing_pause_button.configure(text="Continuar")
            self.billing_status_text.set("Pausado")
            self._billing_log("Processamento pausado após o contrato atual.")
        else:
            self.billing_pause_event.set()
            self.billing_pause_button.configure(text="Pausar")
            self.billing_status_text.set("Continuando...")
            self._billing_log("Processamento retomado.")

    def _stop_billing(self) -> None:
        if self.billing_running:
            self.billing_stop_event.set()
            self.billing_pause_event.set()
            self.billing_status_text.set("Parando após o contrato atual...")
            self._billing_log("Parada solicitada; nenhum POST financeiro será repetido automaticamente.")


if __name__ == "__main__":
    root = ctk.CTk()
    RoboGeradorFaturasApp(root)
    root.mainloop()
