import calendar
import sqlite3
import tkinter as tk
from tkinter import filedialog, font as tkfont, ttk
from pathlib import Path
from datetime import datetime
from decimal import Decimal, InvalidOperation
from urllib import error, request
from urllib.parse import urlencode
from html import escape
from io import BytesIO
from copy import copy, deepcopy
import json
import ctypes
import math
import re
import queue
import uuid
import os
import shutil
import sys
import zipfile
import ssl
import socket
import time
from contextlib import closing
from concurrent.futures import ThreadPoolExecutor
from http.client import HTTPException

from PIL import Image, ImageDraw, ImageFont
import certifi
try:
    import truststore
except ImportError:
    truststore = None
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt
from docx.opc.exceptions import PackageNotFoundError
from docx.table import Table as DocxTable
from docx.text.paragraph import Paragraph as DocxParagraph
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from lxml.etree import XMLSyntaxError
from openpyxl import Workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from reportlab.graphics.shapes import Circle, Drawing, Polygon, Rect, String
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_JUSTIFY, TA_LEFT
from reportlab.lib.pagesizes import A3, A4, landscape
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen.canvas import Canvas
from reportlab.platypus import (
    HRFlowable,
    PageBreak,
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)


WINDOW_WIDTH = 1280
WINDOW_HEIGHT = 800
PROTOCOL_PAGE_MARGIN_MM = 10
PROTOCOL_PAGE_NUMBER_OFFSET_MM = 5
PROTOCOL_PREVIEW_BACKGROUND = "#FFFFFF"
PROTOCOL_PREVIEW_FOREGROUND = "#000000"
CONTRACT_DATE_PLACEHOLDER = "ДД/ММ/ГГГГ"
APP_VERSION = "1.0.3"


def _basis_task_column_widths(canvas_width, column_weights):
    if canvas_width <= 0:
        return [0 for _weight in column_weights]
    total_weight = sum(column_weights)
    widths = [
        canvas_width * weight // total_weight
        for weight in column_weights
    ]
    widths[-1] += canvas_width - sum(widths)
    return widths


def _windows_font_path(filename):
    windows_path = Path(os.environ.get("WINDIR", r"C:\Windows"))
    font_path = windows_path / "Fonts" / filename
    if font_path.is_file():
        return font_path
    raise OSError(f"Не найден системный шрифт: {font_path}")


def _create_url_ssl_context():
    if sys.platform == "win32" and truststore is not None:
        truststore.inject_into_ssl()
        return ssl.create_default_context()

    if sys.platform == "win32":
        return ssl.create_default_context()

    ssl_context = ssl.create_default_context()
    ssl_context.load_verify_locations(cafile=certifi.where())
    return ssl_context


_URL_SSL_CONTEXT = _create_url_ssl_context()


def _is_dns_connection_error(exception):
    reason = exception.reason if isinstance(exception, error.URLError) else exception
    details = str(reason).strip().casefold()
    return (
        isinstance(reason, socket.gaierror)
        or "getaddrinfo failed" in details
        or "[errno 11001]" in details
        or "name or service not known" in details
    )


def _urlopen_with_dns_fallback(api_request, timeout=20):
    return request.urlopen(
        api_request,
        timeout=timeout,
        context=_URL_SSL_CONTEXT,
    )

def _is_valid_date_input(value):
    if value == CONTRACT_DATE_PLACEHOLDER:
        return True
    return re.fullmatch(
        r"\d{0,2}(?:([./])\d{0,2}(?:\1\d{0,4})?)?",
        value,
    ) is not None


def _parse_analytics_date(value):
    for date_format in ("%d.%m.%Y", "%d/%m/%Y", "%Y-%m-%d"):
        try:
            return datetime.strptime(str(value or "").strip(), date_format).date()
        except ValueError:
            continue
    return None


def _analytics_protocols_for_period(
    protocols,
    period,
    today,
    start_date=None,
    end_date=None,
):
    if period == "По последнему протоколу":
        selected = (
            [
                max(
                    protocols,
                    key=lambda item: (
                        item["parsed_date"] or datetime.min.date(),
                        item["id"],
                    ),
                )
            ]
            if protocols
            else []
        )
        description = (
            "По последнему протоколу"
            if not selected
            else (
                "По последнему протоколу №"
                f'{selected[0]["number"]} от {selected[0]["date"]}'
            )
        )
    elif period == "За последний год":
        year_ago = today.year - 1
        start_date = today.replace(
            year=year_ago,
            day=min(today.day, calendar.monthrange(year_ago, today.month)[1]),
        )
        selected = [
            item
            for item in protocols
            if item["parsed_date"] is not None
            and start_date <= item["parsed_date"] <= today
        ]
        description = (
            f"За последний год · {start_date:%d.%m.%Y} — "
            f"{today:%d.%m.%Y}"
        )
    elif period == "С начала года":
        start_date = today.replace(month=1, day=1)
        selected = [
            item
            for item in protocols
            if item["parsed_date"] is not None
            and start_date <= item["parsed_date"] <= today
        ]
        description = (
            f"С начала года · {start_date:%d.%m.%Y} — "
            f"{today:%d.%m.%Y}"
        )
    elif period == "За выбранный период":
        if start_date is None or end_date is None or start_date > end_date:
            raise ValueError(
                "Укажите обе корректные даты в формате ДД.ММ.ГГГГ "
                "и проверьте, что начальная дата не позже конечной."
            )
        selected = [
            item
            for item in protocols
            if item["parsed_date"] is not None
            and start_date <= item["parsed_date"] <= end_date
        ]
        description = (
            f"За период · {start_date:%d.%m.%Y} — "
            f"{end_date:%d.%m.%Y}"
        )
    elif period == "За все время":
        selected = protocols
        description = "За все время"
    else:
        raise ValueError("Выбран неизвестный период аналитики.")
    return selected, description


def _deduplicate_analytics_basis_tasks(protocols):
    deduplicated_tasks = []
    seen_tasks = set()
    for protocol in sorted(protocols, key=lambda item: item["id"], reverse=True):
        for task in protocol["snapshot"].get("basis_tasks", []):
            if not isinstance(task, dict):
                continue
            identity = (
                re.sub(
                    r"\s+",
                    " ",
                    str(task.get("content") or "").strip(),
                ).casefold(),
                re.sub(
                    r"\s+",
                    " ",
                    str(task.get("organization") or "").strip(),
                ).casefold(),
                re.sub(
                    r"\s+",
                    " ",
                    str(task.get("responsible") or "").strip(),
                ).casefold(),
            )
            if identity in seen_tasks:
                continue
            seen_tasks.add(identity)
            deduplicated_tasks.append(dict(task))
    return deduplicated_tasks


def _analytics_protocol_completion_statistics(protocols):
    statistics = []
    for protocol in sorted(
        protocols,
        key=lambda item: (
            item["parsed_date"] or datetime.min.date(),
            item["id"],
        ),
    ):
        tasks = protocol["snapshot"].get("basis_tasks", [])
        task_count = len(tasks)
        completed_count = 0
        for task in tasks:
            status_lines = str(task.get("status") or "").splitlines()
            status = status_lines[0].strip() if status_lines else ""
            if status == "Выполнено":
                completed_count += 1
        statistics.append(
            (
                str(protocol["number"] or "—"),
                str(protocol["date"] or "—"),
                task_count,
                completed_count,
                (
                    f"{completed_count * 100 / task_count:.1f}%"
                    .replace(".0%", "%")
                    if task_count
                    else "—"
                ),
            )
        )
    return statistics


def _analytics_pie_legend_positions(height, row_index):
    label_y = height - 28 - row_index * 42
    return label_y, label_y - 13


CONTRACTOR_EXPORT_HEADERS = (
    "ИНН",
    "Наименование организации",
    "Должность руководителя",
    "ФИО руководителя",
    "Основание полномочий",
    "Email",
    "Номер договора",
    "Дата договора",
    "Предмет договора",
    "Юридический адрес",
    "Прочие ответственные лица",
)
PROTOCOL_BASIS_TABLE_HEADERS = (
    "№ п/п",
    "Содержание поручения",
    "Ответственный",
    "Срок",
    "Статус",
)
PROTOCOL_TASK_TABLE_HEADERS = (
    "№ п/п",
    "Содержание поручения",
    "Ответственный исполнитель (Ф.И.О.) / организация",
    "Срок выполнения",
)
PROTOCOL_APPENDIX_TABLE_HEADERS = (
    "№ п/п",
    "Содержание поручения",
    "Ответственный исполнитель (Ф.И.О.) / Организация",
    "Срок выполнения",
)
PROTOCOL_BASIS_TABLE_WIDTHS = (6, 30, 35, 13, 16)
PROTOCOL_TASK_TABLE_WIDTHS = (7, 36, 40, 17)
PROTOCOL_APPENDIX_ALL_CONTRACTORS_WIDTHS = (7, 43, 27, 23)
PROTOCOL_WORKBOOK_COLUMN_COUNT = 100
PROTOCOL_WORKBOOK_WIDE_COLUMN_COUNT = 18

COLORS = {
    "window": "#111827",
    "sidebar": "#0B1220",
    "sidebar_text": "#F8FAFC",
    "sidebar_muted": "#94A3B8",
    "surface": "#1A2435",
    "surface_alt": "#202B3D",
    "border": "#334155",
    "text": "#F1F5F9",
    "muted": "#A6B0C0",
    "accent": "#7C9CF5",
    "accent_hover": "#94ACF7",
}
ANALYTICS_STATUS_PALETTE_INDEX = {
    "Выполнено": 3,
    "Не выполнено": 2,
    "В работе": 1,
    "На проверке": 0,
}

def _resource_path(relative_path):
    base_path = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
    return base_path / relative_path


def _application_data_path():
    if getattr(sys, "frozen", False):
        local_app_data = os.environ.get(
            "LOCALAPPDATA",
            str(Path.home() / "AppData" / "Local"),
        )
        data_path = Path(local_app_data) / "Sablin's FieldNote"
        data_path.mkdir(parents=True, exist_ok=True)
        database_path = data_path / "fieldnote.db"
        bundled_database = _resource_path("fieldnote-template.db")
        if not database_path.exists() and bundled_database.exists():
            shutil.copy2(bundled_database, database_path)
        return data_path
    return Path(__file__).resolve().parent


APPLICATION_DATA_PATH = _application_data_path()
DB_PATH = APPLICATION_DATA_PATH / "fieldnote.db"
API_KEY_PATH = APPLICATION_DATA_PATH / ".dadata_api_key"
TELEGRAM_SETTINGS_PATH = APPLICATION_DATA_PATH / ".telegram_settings"
PROTOCOL_DRAFT_PATH = APPLICATION_DATA_PATH / ".protocol_draft.json"
FEEDBACK_EMAIL = "sablin.artem@mail.ru"
LICENSE_ACCEPTANCE_KEY = "license_accepted"
LICENSE_ACCEPTANCE_PATH = Path(
    os.environ.get(
        "LOCALAPPDATA",
        str(Path.home() / "AppData" / "Local"),
    )
) / f"Sablin's FieldNote.license-accepted-{APP_VERSION}"
LICENSE_TEXT = """MIT License

Copyright (c) 2026 Саблин Артем Эрикович

Permission is hereby granted, free of charge, to any person obtaining a copy
of this software and associated documentation files (the "Software"), to deal
in the Software without restriction, including without limitation the rights
to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
copies of the Software, and to permit persons to whom the Software is
furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in all
copies or substantial portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
SOFTWARE."""
CLAIM_TEMPLATE_FIELDS = {
    "claim_date": "Дата формирования претензии",
    "organization_name": "Полное наименование нашей организации",
    "organization_short_name": "Краткое наименование нашей организации",
    "organization_inn": "ИНН нашей организации",
    "organization_kpp": "КПП нашей организации",
    "organization_ogrn": "ОГРН нашей организации",
    "organization_address": "Юридический адрес нашей организации",
    "object_name": "Наименование объекта из справочника",
    "contractor_name": "Наименование подрядчика",
    "contractor_inn": "ИНН подрядчика",
    "contractor_address": "Юридический адрес подрядчика",
    "contractor_email": "Email подрядчика",
    "contractor_director_position_dative": (
        "Должность руководителя подрядчика в дательном падеже"
    ),
    "contractor_director_full_name_dative": (
        "ФИО руководителя подрядчика в дательном падеже (Иванову И.И.)"
    ),
    "contract_sentence": "Фраза о выбранном договоре или договорах",
    "claim_fine_amount": "Сумма штрафа за невыполненные поручения",
    "claim_total_fine_amount": "Общая сумма штрафов",
    "absence_dates": "Даты протоколов совещаний, на которых подрядчик отсутствовал",
    "absence_fine_amount": "Сумма штрафа за непосещение совещаний",
    "absence_fine_rate": "Размер штрафа за одно непосещение совещания",
    "protocol_numbers": "Номера выбранных протоколов",
    "protocol_dates": "Даты выбранных протоколов",
    "meeting_dates": "Даты совещаний",
    "absence_details": "Протоколы, на которых подрядчик отсутствовал",
    "absence_protocols": "Номера протоколов с отсутствием подрядчика",
    "claim_protocol_references": (
        "Протоколы по невыполнению и непосещению совещаний"
    ),
    "unfulfilled_items": "Таблица невыполненных поручений",
    "unfulfilled_count": "Количество невыполненных пунктов",
}


def _capitalize_first_letter(text):
    for index, character in enumerate(text):
        if character.isalpha():
            return text[:index] + character.upper() + text[index + 1:]
    return text


def _format_claim_organization_name(value):
    text = str(value or "").strip().lower()
    if not text:
        return ""

    legal_forms = re.compile(
        r"(?<!\w)(ооо|пао|оао|зао|ао|ип|фгуп|муп|гуп|нко)(?!\w)",
        flags=re.IGNORECASE,
    )
    text = legal_forms.sub(lambda match: match.group().upper(), text)
    text = re.sub(
        r"([«„\"“])([а-яё])",
        lambda match: match.group(1) + match.group(2).upper(),
        text,
    )
    text = _capitalize_first_letter(text)
    text = re.sub(
        r"^(ООО|ПАО|ОАО|ЗАО|АО|ИП|ФГУП|МУП|ГУП|НКО)(\s+)([а-яё])",
        lambda match: (
            match.group(1) + match.group(2) + match.group(3).upper()
        ),
        text,
    )
    return text


def _format_claim_address(value):
    text = str(value or "").strip()
    letters = [character for character in text if character.isalpha()]
    if not letters or not (
        all(character.isupper() for character in letters)
        or all(character.islower() for character in letters)
    ):
        return text

    text = text.lower()
    address_parts = re.compile(
        r"(?<![а-яё])(г|город|ул|улица|д|дом|корп|корпус|стр|строение|"
        r"кв|квартира|офис|проспект|пр-кт|пер|переулок|площадь|пл|"
        r"шоссе|ш|наб|набережная|б-р|район|р-н|область|обл|край|"
        r"республика|респ|село|с|посёлок|поселок|пос|деревня|д|"
        r"территория|тер)\.?\s+([а-яё])",
        flags=re.IGNORECASE,
    )
    text = address_parts.sub(
        lambda match: match.group(0)[:-1] + match.group(2).upper(),
        text,
    )
    abbreviated_address = re.match(
        r"^(г|ул|д|корп|стр|кв|пр-кт|пер|пл|ш|наб|р-н|обл|респ|пос|тер)\.",
        text,
    )
    if not abbreviated_address:
        text = _capitalize_first_letter(text)
    return text


def _format_claim_director_full_name_dative(value):
    text = str(value or "").strip()
    if not text:
        return ""

    compact = re.sub(r"\s+", " ", text)
    compact = re.sub(r"[,]", " ", compact)
    compact = re.sub(r"\.+", ".", compact)
    parts = compact.strip().split()
    if not parts:
        return ""

    lower_parts = [re.sub(r"[^\wА-Яа-яЁё]", "", part).casefold()
                   for part in parts]

    if len(parts) >= 3:
        surname = parts[0]
        given_name = parts[1]
        patronymic = parts[2]
    elif len(parts) == 2:
        if re.fullmatch(r"[А-Яа-яЁё]\.?", parts[0]):
            surname = parts[1].strip(".")
            given_name = ""
            patronymic = ""
        elif re.fullmatch(r"[А-Яа-яЁё]\.?[А-Яа-яЁё]*\.?", parts[1]):
            surname = parts[0]
            given_name = parts[1]
            patronymic = ""
        else:
            surname = parts[0]
            given_name = parts[1]
            patronymic = ""
    else:
        surname = parts[0]
        given_name = ""
        patronymic = ""

    given_initial = ""
    patronymic_initial = ""
    if given_name:
        given_initial = re.sub(r"[^А-Яа-яЁё]", "", given_name)[:1].upper()
    if patronymic:
        patronymic_initial = re.sub(
            r"[^А-Яа-яЁё]",
            "",
            patronymic,
        )[:1].upper()

    if not given_initial and len(parts) >= 2:
        for part in parts[1:]:
            letters = re.findall(r"[А-Яа-яЁё]", part)
            if letters:
                if not given_initial:
                    given_initial = letters[0].upper()
                elif not patronymic_initial:
                    patronymic_initial = letters[0].upper()

    is_female = bool(
        patronymic and patronymic.casefold().endswith(("на", "вна"))
    ) or surname.casefold().endswith(
        ("ова", "ева", "ёва", "ина", "ына", "ая", "яя", "ская", "цкая")
    )

    surname_lower = surname.casefold()
    if is_female:
        if surname_lower.endswith(("ова", "ева", "ёва", "ина", "ына")):
            dative_surname = surname[:-1] + "ой"
        elif surname_lower.endswith(("ая", "яя")):
            dative_surname = surname[:-2] + (
                "ой" if surname_lower.endswith("ая") else "ей"
            )
        elif surname_lower.endswith(("ская", "цкая")):
            dative_surname = surname[:-1] + "ой"
        elif surname_lower.endswith("а"):
            dative_surname = surname[:-1] + "ой"
        elif surname_lower.endswith("я"):
            dative_surname = surname[:-1] + "ой"
        elif surname_lower.endswith("ь"):
            dative_surname = surname + "и"
        else:
            dative_surname = surname + "ой"
    else:
        if surname_lower.endswith(("ов", "ев", "ёв", "ин", "ын")):
            dative_surname = surname + "у"
        elif surname_lower.endswith("ий"):
            dative_surname = surname[:-2] + "ому"
        elif surname_lower.endswith("ый"):
            dative_surname = surname[:-2] + "ому"
        elif surname_lower.endswith("ой"):
            dative_surname = surname[:-2] + "ому"
        elif surname_lower.endswith("ь"):
            dative_surname = surname[:-1] + "ю"
        elif surname_lower.endswith("й"):
            dative_surname = surname[:-1] + "ю"
        elif surname_lower.endswith(("ых", "их")):
            dative_surname = surname[:-1] + "м"
        else:
            dative_surname = surname + "у"

    dative_surname = _capitalize_first_letter(dative_surname)
    if given_initial and patronymic_initial:
        return f"{dative_surname} {given_initial}.{patronymic_initial}."
    if given_initial:
        return f"{dative_surname} {given_initial}."
    return dative_surname


def _format_claim_director_position_dative(value):
    text = str(value or "").strip().casefold()
    if not text:
        return ""

    role_forms = {
        "директор": "директору",
        "гендиректор": "гендиректору",
        "руководитель": "руководителю",
        "председатель": "председателю",
        "предприниматель": "предпринимателю",
        "заместитель": "заместителю",
        "начальник": "начальнику",
        "управляющий": "управляющему",
        "президент": "президенту",
        "врач": "врачу",
        "бухгалтер": "бухгалтеру",
        "инженер": "инженеру",
        "исполнитель": "исполнителю",
        "представитель": "представителю",
        "ликвидатор": "ликвидатору",
        "учредитель": "учредителю",
        "ректор": "ректору",
        "декан": "декану",
        "менеджер": "менеджеру",
        "мастер": "мастеру",
        "прораб": "прорабу",
        "заведующий": "заведующему",
        "командир": "командиру",
        "глава": "главе",
    }

    words = list(re.finditer(r"[а-яё]+", text))
    for index, word in enumerate(words):
        inflected_role = role_forms.get(word.group())
        if not inflected_role:
            continue
        text = (
            text[:word.start()]
            + inflected_role
            + text[word.end():]
        )
        if index:
            adjective = words[index - 1]
            adjective_text = adjective.group()
            if adjective_text.endswith(("ый", "ой")):
                inflected_adjective = adjective_text[:-2] + "ому"
            elif adjective_text.endswith("кий"):
                inflected_adjective = adjective_text[:-3] + "кому"
            elif adjective_text.endswith("ий"):
                inflected_adjective = adjective_text[:-2] + "ему"
            else:
                inflected_adjective = ""
            if inflected_adjective:
                text = (
                    text[:adjective.start()]
                    + inflected_adjective
                    + text[adjective.end():]
                )
        return _capitalize_first_letter(text)
    return _capitalize_first_letter(text)


def _format_claim_contract_sentence(
    contracts,
):
    descriptions = []
    for contract in contracts:
        parts = []
        number = str(contract.get("number") or "").strip()
        date = str(contract.get("date") or "").strip()
        subject = str(contract.get("subject") or "").strip()
        if number:
            parts.append(f"№{number}")
        if date:
            parts.append(f"от {date}")
        if subject:
            parts.append(f"({subject})")
        if parts:
            descriptions.append(" ".join(parts))

    if not descriptions:
        return ""
    if len(descriptions) == 1:
        contract_list = descriptions[0]
        verb = "заключен договор подряда"
    else:
        contract_list = (
            ", ".join(descriptions[:-1]) + " и " + descriptions[-1]
        )
        verb = "заключены договоры подряда"
    return f"{verb} {contract_list}".rstrip().rstrip(".")


def _claim_selected_contract_date(
    selected_contracts,
    unfulfilled_groups=(),
):
    contract_dates = [
        parsed_date
        for contract in selected_contracts
        if (
            parsed_date := _parse_claim_date(contract.get("date"))
        ) is not None
    ]
    if contract_dates:
        return max(contract_dates)

    task_contract_dates = [
        contract_date
        for group in unfulfilled_groups
        if (
            contract_date := _claim_contract_date(
                group.get("contract", ""),
                selected_contracts,
            )
        ) is not None
    ]
    return max(task_contract_dates) if task_contract_dates else None


def _parse_claim_date(value):
    text = str(value or "").strip()
    for date_format in ("%d.%m.%Y", "%d/%m/%Y"):
        try:
            return datetime.strptime(text, date_format).date()
        except ValueError:
            continue
    return None


def _parse_claim_amount(value):
    normalized = str(value or "").replace("\u00a0", "").replace(" ", "")
    try:
        return Decimal(normalized.replace(",", ".")) if normalized else None
    except InvalidOperation:
        return None


def _claim_fine_rate(settings, contract_date, setting_prefix):
    current_amount = _parse_claim_amount(settings.get(setting_prefix))
    if current_amount is None:
        raise ValueError("Не задан текущий размер штрафа.")
    if settings.get(f"{setting_prefix}_adjusted") != "1":
        return current_amount

    effective_date = _parse_claim_date(
        settings.get(f"{setting_prefix}_effective_date")
    )
    if effective_date is None:
        raise ValueError(
            "Не задана корректная дата изменения размера штрафа."
        )
    if contract_date is None:
        raise ValueError("Не удалось определить дату договора.")
    if contract_date < effective_date:
        previous_amount = _parse_claim_amount(
            settings.get(f"{setting_prefix}_previous")
        )
        if previous_amount is None:
            raise ValueError("Не задан прошлый размер штрафа.")
        return previous_amount
    return current_amount


def _russian_integer_words(value):
    units = (
        "",
        "один",
        "два",
        "три",
        "четыре",
        "пять",
        "шесть",
        "семь",
        "восемь",
        "девять",
        "десять",
        "одиннадцать",
        "двенадцать",
        "тринадцать",
        "четырнадцать",
        "пятнадцать",
        "шестнадцать",
        "семнадцать",
        "восемнадцать",
        "девятнадцать",
    )
    tens = (
        "",
        "",
        "двадцать",
        "тридцать",
        "сорок",
        "пятьдесят",
        "шестьдесят",
        "семьдесят",
        "восемьдесят",
        "девяносто",
    )
    hundreds = (
        "",
        "сто",
        "двести",
        "триста",
        "четыреста",
        "пятьсот",
        "шестьсот",
        "семьсот",
        "восемьсот",
        "девятьсот",
    )
    scales = (
        (1_000_000_000_000, ("триллион", "триллиона", "триллионов")),
        (1_000_000_000, ("миллиард", "миллиарда", "миллиардов")),
        (1_000_000, ("миллион", "миллиона", "миллионов")),
        (1_000, ("тысяча", "тысячи", "тысяч")),
    )

    def plural_form(number, forms):
        remainder = number % 100
        if remainder % 10 == 1 and remainder != 11:
            return forms[0]
        if (
            1 < remainder % 10 < 5
            and not 11 < remainder < 15
        ):
            return forms[1]
        return forms[2]

    def under_thousand(number, feminine=False):
        words = []
        hundred = number // 100
        if hundred:
            words.append(hundreds[hundred])
        remainder = number % 100
        if remainder < 20:
            if remainder == 1 and feminine:
                words.append("одна")
            elif remainder == 2 and feminine:
                words.append("две")
            elif remainder:
                words.append(units[remainder])
        else:
            words.append(tens[remainder // 10])
            if remainder % 10:
                words.append(units[remainder % 10])
        return " ".join(words)

    number = int(value)
    if number == 0:
        return "ноль"
    words = []
    for scale, forms in scales:
        chunk = number // scale
        if not chunk:
            continue
        number %= scale
        words.append(under_thousand(chunk, scale == 1_000))
        words.append(plural_form(chunk, forms))
    if number:
        words.append(under_thousand(number))
    return " ".join(words)


def _format_claim_fine_amount(amount):
    amount = Decimal(amount).quantize(Decimal("0.01"))
    rubles = int(amount)
    kopecks = int((amount - rubles) * 100)
    ruble_form = (
        "рубль"
        if rubles % 10 == 1 and rubles % 100 != 11
        else "рубля"
        if 1 < rubles % 10 < 5 and not 10 < rubles % 100 < 20
        else "рублей"
    )
    kopeck_form = (
        "копейка"
        if kopecks % 10 == 1 and kopecks % 100 != 11
        else "копейки"
        if 1 < kopecks % 10 < 5 and not 10 < kopecks % 100 < 20
        else "копеек"
    )
    rubles_text = f"{rubles:,}".replace(",", " ")
    return (
        f"{rubles_text} ({_russian_integer_words(rubles)}) {ruble_form} "
        f"{kopecks:02d} {kopeck_form}"
    )


def _parse_claim_formatted_amount(value):
    match = re.match(r"([\d ]+)", str(value or "").strip())
    if not match:
        return Decimal("0")
    return Decimal(match.group(1).replace(" ", ""))


def _claim_contract_number_matches(contract_text, contract_number):
    normalized_contract = re.sub(
        r"\s+",
        " ",
        str(contract_text or ""),
    ).strip().casefold()
    normalized_number = str(contract_number or "").strip().casefold()
    normalized_number = normalized_number.removeprefix("№").strip()
    if not normalized_number:
        return False
    return re.search(
        rf"(?<!\w){re.escape(normalized_number)}(?!\w)",
        normalized_contract,
    ) is not None


def _claim_contract_date(contract_text, selected_contracts):
    normalized_contract = re.sub(r"\s+", " ", contract_text).strip().casefold()
    if not normalized_contract:
        if len(selected_contracts) == 1:
            selected_date = _parse_claim_date(
                selected_contracts[0].get("date")
            )
            if selected_date is not None:
                return selected_date
        return None

    for contract in selected_contracts:
        if _claim_contract_number_matches(
            normalized_contract,
            contract.get("number"),
        ):
            selected_date = _parse_claim_date(contract.get("date"))
            if selected_date is not None:
                return selected_date
    if len(selected_contracts) == 1:
        selected_date = _parse_claim_date(selected_contracts[0].get("date"))
        if selected_date is not None:
            return selected_date

    date_match = re.search(
        r"(?<!\d)(\d{1,2}[./]\d{1,2}[./]\d{4})(?!\d)",
        normalized_contract,
    )
    if date_match:
        return _parse_claim_date(date_match.group(1))
    return None


def _calculate_claim_fine(settings, selected_contracts, unfulfilled_groups):
    total = Decimal("0")
    for group in unfulfilled_groups:
        contract_date = _claim_contract_date(
            group["contract"],
            selected_contracts,
        )
        rate = _claim_fine_rate(
            settings,
            contract_date,
            "fine_task_delay",
        )
        total += rate * group["count"]
    return _format_claim_fine_amount(total)


def _claim_absence_dates(absences):
    dates = []
    for label in absences:
        if " от " not in label:
            continue
        date = label.rsplit(" от ", 1)[1].strip().replace("/", ".")
        if _parse_claim_date(date) is not None and date not in dates:
            dates.extend([date + "г."])
    return ", ".join(dates)


def _calculate_claim_absence_fine(
    settings,
    selected_contracts,
    absences,
    unfulfilled_groups=(),
):
    if not absences:
        return ""
    contract_date = _claim_selected_contract_date(
        selected_contracts,
        unfulfilled_groups,
    )
    rate = _claim_fine_rate(
        settings,
        contract_date,
        "fine_meeting_absence",
    )
    return _format_claim_fine_amount(rate * len(absences))


def _calculate_claim_absence_fine_rate(
    settings,
    selected_contracts,
    unfulfilled_groups=(),
):
    contract_date = _claim_selected_contract_date(
        selected_contracts,
        unfulfilled_groups,
    )
    rate = _claim_fine_rate(
        settings,
        contract_date,
        "fine_meeting_absence",
    )
    return _format_claim_fine_amount(rate)


def _calculate_claim_total_fine_amount(
    task_fine_amount,
    absence_fine_amount,
):
    return _format_claim_fine_amount(
        _parse_claim_formatted_amount(task_fine_amount)
        + _parse_claim_formatted_amount(absence_fine_amount)
    )


def _format_claim_protocol_references(
    selected_protocols,
    unfulfilled_groups,
    absences,
):
    referenced_ids = {
        str(protocol["id"])
        for protocol in selected_protocols
        if any(
            re.search(
                rf"№{re.escape(str(protocol['number'] or '').strip())}"
                r"(?:\s|$)",
                reference,
            )
            for group in unfulfilled_groups
            for reference in group["references"]
        )
    }
    referenced_ids.update(
        str(protocol["id"])
        for protocol in selected_protocols
        if any(
            re.search(
                rf"№{re.escape(str(protocol['number'] or '').strip())}"
                r"(?:\s|$)",
                label,
            )
            for label in absences
        )
    )

    references = []
    for protocol in selected_protocols:
        if str(protocol["id"]) not in referenced_ids:
            continue
        number = str(protocol.get("number") or "—").strip()
        date = str(protocol.get("date") or "").strip()
        reference = f"- Протокол производственного совещания №{number}"
        if date:
            reference += f" от {date}г."
        references.append(f"{reference} - 1экз.")
    return "\n".join(references)


def _iter_docx_paragraphs(document):
    def paragraphs_in_table(table):
        for row in table.rows:
            for cell in row.cells:
                yield from cell.paragraphs
                for nested_table in cell.tables:
                    yield from paragraphs_in_table(nested_table)

    yield from document.paragraphs
    for table in document.tables:
        yield from paragraphs_in_table(table)
    for section in document.sections:
        for part in (
            section.header,
            section.footer,
            section.first_page_header,
            section.first_page_footer,
            section.even_page_header,
            section.even_page_footer,
        ):
            yield from part.paragraphs
            for table in part.tables:
                yield from paragraphs_in_table(table)


def _iter_docx_container_paragraphs(container):
    for block in container.iter_inner_content():
        if isinstance(block, DocxParagraph):
            yield block
        elif isinstance(block, DocxTable):
            for row in block.rows:
                for cell in row.cells:
                    yield from _iter_docx_container_paragraphs(cell)


def _process_claim_template_conditionals(document, conditions):
    containers = [document]
    for section in document.sections:
        containers.extend(
            (
                section.header,
                section.footer,
                section.first_page_header,
                section.first_page_footer,
                section.even_page_header,
                section.even_page_footer,
            )
        )

    opening_tag = re.compile(r"\{%\s*if\s+([a-z_]+)\s*%\}")
    closing_tag = re.compile(r"\{%\s*endif\s*%\}")
    for container in containers:
        paragraphs = list(_iter_docx_container_paragraphs(container))
        active_conditions = [True]
        paragraphs_to_remove = []
        for paragraph in paragraphs:
            text = paragraph.text.strip()
            opening_match = opening_tag.fullmatch(text)
            if opening_match:
                condition_name = opening_match.group(1)
                if condition_name not in conditions:
                    raise ValueError(
                        f"Неизвестное условие шаблона: {condition_name}. "
                        "Используйте {% if include_nonperformance %} или "
                        "{% if include_absence %}, а также "
                        "{% if include_nonperformance_and_absence %}."
                    )
                active_conditions.append(
                    active_conditions[-1] and conditions[condition_name]
                )
                paragraphs_to_remove.append(paragraph)
            elif closing_tag.fullmatch(text):
                if len(active_conditions) == 1:
                    raise ValueError(
                        "В шаблоне найден {% endif %} без открывающего "
                        "{% if ... %}."
                    )
                active_conditions.pop()
                paragraphs_to_remove.append(paragraph)
            elif "{%" in text or "%}" in text:
                raise ValueError(
                    "Размещайте {% if ... %} и {% endif %} каждый "
                    "в отдельном абзаце шаблона Word."
                )
            elif not active_conditions[-1]:
                paragraphs_to_remove.append(paragraph)

        if len(active_conditions) != 1:
            raise ValueError(
                "В шаблоне отсутствует закрывающий {% endif %}."
            )
        for paragraph in paragraphs_to_remove:
            paragraph._p.getparent().remove(paragraph._p)


def _docx_template_fields(document):
    fields = set()
    for paragraph in _iter_docx_paragraphs(document):
        fields.update(
            match.group(1).strip()
            for match in re.finditer(r"\{\{([^{}]+)\}\}", paragraph.text)
        )
    return fields


def _replace_docx_paragraph_fields(paragraph, values):
    runs = paragraph.runs
    run_ranges = []
    offset = 0
    for run in runs:
        run_ranges.append((offset, offset + len(run.text)))
        offset += len(run.text)

    matches = [
        match
        for match in re.finditer(r"\{\{([^{}]+)\}\}", paragraph.text)
        if match.group(1).strip() in values
    ]
    for match in reversed(matches):
        start = match.start()
        end = match.end()

        def locate(character_offset):
            for index, (run_start, run_end) in enumerate(run_ranges):
                if run_start <= character_offset < run_end:
                    return index, character_offset - run_start
            raise ValueError("Не удалось сопоставить поле шаблона с текстом Word.")

        first_index, first_offset = locate(start)
        last_index, last_offset = locate(end - 1)
        replacement = str(values[match.group(1).strip()] or "")
        if first_index == last_index:
            run = runs[first_index]
            local_end = last_offset + 1
            run.text = (
                run.text[:first_offset]
                + replacement
                + run.text[local_end:]
            )
        else:
            runs[first_index].text = (
                runs[first_index].text[:first_offset] + replacement
            )
            for index in range(first_index + 1, last_index):
                runs[index].text = ""
            runs[last_index].text = runs[last_index].text[last_offset + 1:]


def _replace_claim_protocol_reference_field(paragraph, value):
    lines = str(value or "").splitlines()
    if not lines:
        _replace_docx_paragraph_fields(
            paragraph,
            {"claim_protocol_references": ""},
        )
        return

    _replace_docx_paragraph_fields(
        paragraph,
        {"claim_protocol_references": lines[0]},
    )
    if len(lines) == 1:
        return

    source_run = paragraph.runs[0] if paragraph.runs else None
    source_run_properties = (
        deepcopy(source_run._element.rPr)
        if source_run is not None and source_run._element.rPr is not None
        else None
    )
    current_paragraph = paragraph._p
    for line in lines[1:]:
        new_paragraph = deepcopy(paragraph._p)
        for child in list(new_paragraph):
            if child.tag != qn("w:pPr"):
                new_paragraph.remove(child)
        run = OxmlElement("w:r")
        if source_run_properties is not None:
            run.append(deepcopy(source_run_properties))
        text = OxmlElement("w:t")
        if line.startswith(" ") or line.endswith(" "):
            text.set(qn("xml:space"), "preserve")
        text.text = line
        run.append(text)
        new_paragraph.append(run)
        current_paragraph.addnext(new_paragraph)
        current_paragraph = new_paragraph


def _insert_claim_unfulfilled_table(document, paragraph, groups):
    headers = (
        "Номер поручения и протокола",
        "Содержание поручения",
        "Срок выполнения",
        "Договор подряда",
    )
    table = document.add_table(rows=1, cols=len(headers))
    table.style = "Table Grid"
    table.autofit = False

    section = document.sections[0]
    container_width = getattr(paragraph._parent, "width", None)
    if not container_width:
        container_width = (
                section.page_width
                - section.left_margin
                - section.right_margin
        )
    column_widths = [
        int(container_width * fraction)
        for fraction in (0.25, 0.34, 0.15, 0.26)
    ]
    for column, width in zip(table.columns, column_widths):
        column.width = width

    for row in table.rows:
        for cell, width in zip(row.cells, column_widths):
            cell.width = width
    for cell, title in zip(table.rows[0].cells, headers):
        cell.text = title
        for cell_paragraph in cell.paragraphs:
            cell_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for run in cell_paragraph.runs:
                run.font.name = "Times New Roman"
                run.font.size = Pt(10)
                run._element.rPr.rFonts.set(
                    qn("w:eastAsia"),
                    "Times New Roman",
                )

    for group in groups:
        row = table.add_row()
        values = (
            "\n".join(group["references"]),
            group["content"],
            group["due_date"],
            group["contract"],
        )
        for index, (cell, value, width) in enumerate(
            zip(row.cells, values, column_widths)
        ):
            cell.width = width
            cell.text = value
            for cell_paragraph in cell.paragraphs:
                for run in cell_paragraph.runs:
                    run.font.name = "Times New Roman"
                    run.font.size = Pt(10)
                    run._element.rPr.rFonts.set(
                        qn("w:eastAsia"),
                        "Times New Roman",
                    )
                if index == 2:
                    cell_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
                elif index == 0:
                    cell_paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT

    table._tbl.getparent().remove(table._tbl)
    if (
        paragraph.text.strip() == "{{unfulfilled_items}}"
        and not paragraph._p.getparent().tag.endswith("}tc")
    ):
        paragraph._p.getparent().replace(paragraph._p, table._tbl)
    else:
        paragraph._p.addnext(table._tbl)


def _claim_protocol_incidents(
    protocols,
    contractor_name,
    include_absence,
    include_nonperformance,
):
    contractor_key = contractor_name.strip().casefold()
    absences = []
    unfulfilled_groups = []
    groups_by_identity = {}
    for protocol in protocols:
        snapshot = protocol["snapshot"]
        protocol_label = (
            f'Протокол №{protocol["number"]} от {protocol["date"]}'
        )
        if include_absence:
            absent_organizations = snapshot.get("absent_organizations", [])
            if not isinstance(absent_organizations, list) or any(
                not isinstance(name, str) for name in absent_organizations
            ):
                raise ValueError(
                    f"{protocol_label}: список отсутствовавших организаций "
                    "имеет неверный формат."
                )
            if any(
                name.strip().casefold() == contractor_key
                for name in absent_organizations
            ):
                absences.append(protocol_label)

        if include_nonperformance:
            tasks = snapshot.get("basis_tasks", [])
            if not isinstance(tasks, list) or any(
                not isinstance(task, dict) for task in tasks
            ):
                raise ValueError(
                    f"{protocol_label}: таблица невыполненных задач "
                    "имеет неверный формат."
                )
            for task in tasks:
                status = str(task.get("status") or "").splitlines()
                if (
                    str(task.get("organization") or "").strip().casefold()
                    == contractor_key
                    and status
                    and status[0].strip() == "Не выполнено"
                ):
                    content = str(task.get("content") or "").strip()
                    due_date = str(task.get("due_date") or "").strip()
                    contract = _claim_task_contract(task)
                    identity = tuple(
                        re.sub(r"\s+", " ", value).strip()
                        for value in (content, due_date, contract)
                    )
                    group = groups_by_identity.get(identity)
                    if group is None:
                        group = {
                            "references": [],
                            "content": content,
                            "due_date": due_date,
                            "contract": contract,
                            "count": 0,
                        }
                        groups_by_identity[identity] = group
                        unfulfilled_groups.append(group)
                    group["count"] += 1
                    reference = _claim_task_protocol_reference(
                        protocol,
                        task,
                    )
                    if reference not in group["references"]:
                        group["references"].append(reference)
    return absences, unfulfilled_groups


def _claim_batch_targets(
    protocols,
    contractor_names,
    include_absence,
    include_nonperformance,
):
    targets = []
    for contractor_name in contractor_names:
        relevant_protocols = []
        for protocol in protocols:
            absences, unfulfilled_groups = _claim_protocol_incidents(
                [protocol],
                contractor_name,
                include_absence,
                include_nonperformance,
            )
            if absences or unfulfilled_groups:
                relevant_protocols.append(protocol)

        if not relevant_protocols:
            continue

        absences, unfulfilled_groups = _claim_protocol_incidents(
            relevant_protocols,
            contractor_name,
            include_absence,
            include_nonperformance,
        )
        targets.append(
            {
                "contractor_name": contractor_name,
                "protocols": relevant_protocols,
                "absences": absences,
                "unfulfilled_items": unfulfilled_groups,
            }
        )
    return targets


def _claim_available_contractor_names(
    contractor_names,
    our_organization_names,
):
    excluded_names = {
        str(name or "").strip().casefold()
        for name in our_organization_names
        if str(name or "").strip()
    }
    candidates = {
        str(name or "").strip()
        for name in contractor_names
        if str(name or "").strip()
    }
    return tuple(
        sorted(
            (
                name
                for name in candidates
                if name.casefold() not in excluded_names
            ),
            key=lambda name: (name.casefold(), name),
        )
    )


def _claim_batch_contracts(contracts, unfulfilled_items, absences):
    if absences:
        return list(contracts)
    if not unfulfilled_items:
        return []
    if len(contracts) == 1:
        return list(contracts)

    selected_contracts = []
    for contract in contracts:
        if any(
            _claim_contract_number_matches(
                group.get("contract"),
                contract.get("number"),
            )
            for group in unfulfilled_items
        ):
            selected_contracts.append(contract)
    return selected_contracts


def _claim_contractor_contract_rows(connection, contractor_name):
    contractor = connection.execute(
        """
        SELECT id, contract_number, contract_date, contract_subject
        FROM contractors
        WHERE organization_name = ? AND is_our_organization = 0
        ORDER BY id
        LIMIT 1
        """,
        (contractor_name,),
    ).fetchone()
    if not contractor:
        return []

    contractor_id, number, date, subject = contractor
    contract_rows = []
    if number or date or subject:
        contract_rows.append(
            (f"legacy:{contractor_id}", number, date, subject)
        )
    contract_rows.extend(
        (f"contract:{contract_id}", contract_number, contract_date, contract_subject)
        for contract_id, contract_number, contract_date, contract_subject
        in connection.execute(
            """
            SELECT id, contract_number, contract_date, contract_subject
            FROM contractor_contracts
            WHERE contractor_id = ?
            ORDER BY sort_order, id
            """,
            (contractor_id,),
        ).fetchall()
        if contract_number or contract_date or contract_subject
    )

    unique_rows = []
    seen_details = set()
    for key, number, date, subject in contract_rows:
        details = tuple(
            str(value or "").strip()
            for value in (number, date, subject)
        )
        if details in seen_details:
            continue
        seen_details.add(details)
        unique_rows.append((key, *details))
    return unique_rows


def _build_contractor_claim_document(
    contractor_name,
    selected_protocols,
    include_absence,
    include_nonperformance,
    selected_contracts,
    template_path,
):
    absences, unfulfilled_items = _claim_protocol_incidents(
        selected_protocols,
        contractor_name,
        include_absence,
        include_nonperformance,
    )
    document = Document(str(template_path))
    _process_claim_template_conditionals(
        document,
        {
            "include_nonperformance": (
                include_nonperformance and bool(unfulfilled_items)
            ),
            "include_absence": include_absence and bool(absences),
            "include_nonperformance_and_absence": (
                include_nonperformance
                and include_absence
                and bool(unfulfilled_items)
                and bool(absences)
            ),
        },
    )
    found_fields = _docx_template_fields(document)
    unknown_fields = sorted(found_fields.difference(CLAIM_TEMPLATE_FIELDS))
    if unknown_fields:
        raise ValueError(
            "В шаблоне найдены неизвестные поля: "
            + ", ".join(f"{{{{{field}}}}}" for field in unknown_fields)
            + ". Проверьте список доступных полей."
        )

    with closing(sqlite3.connect(DB_PATH)) as connection:
        settings = dict(
            connection.execute(
                """
                SELECT key, value
                FROM object_settings
                WHERE key IN (
                    'our_org_name', 'our_org_short_name',
                    'our_org_inn', 'our_org_kpp', 'our_org_ogrn',
                    'our_org_address', 'object_name',
                    'fine_task_delay',
                    'fine_task_delay_adjusted',
                    'fine_task_delay_effective_date',
                    'fine_task_delay_previous',
                    'fine_meeting_absence',
                    'fine_meeting_absence_adjusted',
                    'fine_meeting_absence_effective_date',
                    'fine_meeting_absence_previous'
                )
                """
            ).fetchall()
        )
        contractor_columns = {
            row[1]
            for row in connection.execute(
                "PRAGMA table_info(contractors)"
            )
        }
        if "director_full_name" in contractor_columns:
            contractor = connection.execute(
                """
                SELECT inn, email, legal_address, director_position,
                       director_full_name
                FROM contractors
                WHERE organization_name = ?
                ORDER BY id
                LIMIT 1
                """,
                (contractor_name,),
            ).fetchone()
        else:
            contractor = connection.execute(
                """
                SELECT inn, email, legal_address, director_position
                FROM contractors
                WHERE organization_name = ?
                ORDER BY id
                LIMIT 1
                """,
                (contractor_name,),
            ).fetchone()

    protocols_text = [
        f'№{protocol["number"] or "—"}'
        for protocol in selected_protocols
    ]
    dates_text = [
        protocol["date"] or "—"
        for protocol in selected_protocols
    ]
    if unfulfilled_items:
        for paragraph in list(_iter_docx_paragraphs(document)):
            if re.search(
                r"\{\{\s*unfulfilled_items\s*\}\}",
                paragraph.text,
            ):
                _insert_claim_unfulfilled_table(
                    document,
                    paragraph,
                    unfulfilled_items,
                )
    task_fine_amount = _calculate_claim_fine(
        settings,
        selected_contracts,
        unfulfilled_items,
    )
    absence_fine_amount = _calculate_claim_absence_fine(
        settings,
        selected_contracts,
        absences,
        unfulfilled_items,
    )
    absence_fine_rate = (
        _calculate_claim_absence_fine_rate(
            settings,
            selected_contracts,
            unfulfilled_items,
        )
        if absences
        else ""
    )
    director_full_name = (
        contractor[4]
        if contractor and len(contractor) > 4
        else ""
    )
    director_full_name_dative = _format_claim_director_full_name_dative(
        director_full_name
    )
    values = {
        "claim_date": datetime.now().strftime("%d.%m.%Y"),
        "organization_name": _format_claim_organization_name(
            settings.get("our_org_name", "")
        ),
        "organization_short_name": settings.get(
            "our_org_short_name",
            "",
        ),
        "organization_inn": settings.get("our_org_inn", ""),
        "organization_kpp": settings.get("our_org_kpp", ""),
        "organization_ogrn": settings.get("our_org_ogrn", ""),
        "organization_address": _format_claim_address(
            settings.get("our_org_address", "")
        ),
        "object_name": settings.get("object_name", ""),
        "contractor_name": contractor_name,
        "contractor_inn": contractor[0] if contractor else "",
        "contractor_email": contractor[1] if contractor else "",
        "contractor_address": _format_claim_address(
            contractor[2] if contractor else ""
        ),
        "contractor_director_position_dative": (
            _format_claim_director_position_dative(contractor[3])
            if contractor
            else ""
        ),
        "contractor_director_full_name_dative": director_full_name_dative,
        "contract_sentence": _format_claim_contract_sentence(
            selected_contracts,
        ),
        "claim_fine_amount": task_fine_amount,
        "claim_total_fine_amount": _calculate_claim_total_fine_amount(
            task_fine_amount,
            absence_fine_amount,
        ),
        "absence_fine_amount": absence_fine_amount,
        "absence_fine_rate": absence_fine_rate,
        "protocol_numbers": "; ".join(protocols_text),
        "protocol_dates": "; ".join(dates_text),
        "meeting_dates": "; ".join(dates_text),
        "absence_details": "\n".join(
            f"{label}: подрядчик отсутствовал на совещании."
            for label in absences
        ),
        "absence_protocols": "; ".join(
            label.split(" от ", 1)[0]
            for label in absences
        ),
        "absence_dates": _claim_absence_dates(absences),
        "claim_protocol_references": _format_claim_protocol_references(
            selected_protocols,
            unfulfilled_items,
            absences,
        ),
        "unfulfilled_items": "",
        "unfulfilled_count": sum(
            group["count"] for group in unfulfilled_items
        ),
    }
    for paragraph in _iter_docx_paragraphs(document):
        if re.search(
            r"\{\{\s*claim_protocol_references\s*\}\}",
            paragraph.text,
        ):
            _replace_claim_protocol_reference_field(
                paragraph,
                values["claim_protocol_references"],
            )
        else:
            _replace_docx_paragraph_fields(paragraph, values)
    return document


def _claim_batch_output_path(output_dir, contractor_name, reserved_names):
    contractor_part = re.sub(
        r'[<>:/\\|?*\x00-\x1f]',
        "-",
        contractor_name,
    ).replace('"', "").strip(" .-")
    contractor_part = (contractor_part or "подрядчик")[:150].strip(" .-")
    stem = (
        f'Претензия {contractor_part} '
        f'от {datetime.now():%d.%m.%Y}г'
    )
    path = Path(output_dir) / f"{stem}.docx"
    suffix = 2
    while path.exists() or path.name.casefold() in reserved_names:
        path = Path(output_dir) / f"{stem} ({suffix}).docx"
        suffix += 1
    reserved_names.add(path.name.casefold())
    return path


def _claim_task_contract(task):
    contract = str(task.get("contract") or "").strip()
    if contract:
        return re.sub(r"\s+", " ", contract)

    responsible_lines = str(task.get("responsible") or "").splitlines()
    for line in responsible_lines:
        line = re.sub(r"\s+", " ", line).strip()
        if line.startswith("№"):
            return line
    return str(task.get("contract_subject") or "").strip()


def _claim_task_protocol_reference(protocol, task):
    task_index_value = task.get("index")
    task_index = (
        str(task_index_value).strip()
        if task_index_value is not None
        else ""
    )
    try:
        task_index = str(int(task_index) + 1)
    except ValueError:
        task_index = task_index or "—"

    protocol_number = str(protocol.get("number") or "—").strip()
    if not protocol_number.startswith("№"):
        protocol_number = f"№{protocol_number}"
    reference = f"п.{task_index} {protocol_number}"
    protocol_date = str(protocol.get("date") or "").strip()
    if protocol_date:
        reference += f" от {protocol_date} г."
    return reference


def _protocol_analytics_data(snapshot, settings=None, contractors=None):
    def get_items(key):
        items = snapshot.get(key, [])
        if not isinstance(items, list) or any(
            not isinstance(item, dict) for item in items
        ):
            raise ValueError(
                f"Раздел «{key}» протокола имеет неверный формат."
            )
        return items

    def value_or_default(value, default="—"):
        return str(value or "").strip() or default

    if not isinstance(snapshot, dict):
        raise ValueError("Данные протокола имеют неверный формат.")

    settings = settings or {}
    contractors = contractors or {}
    raw_basis_tasks = get_items("basis_tasks")
    basis_tasks = (
        get_items("analytics_basis_tasks")
        if "analytics_basis_tasks" in snapshot
        else raw_basis_tasks
    )
    absent_organizations = snapshot.get("absent_organizations", [])
    if not isinstance(absent_organizations, list) or any(
        not isinstance(name, str) for name in absent_organizations
    ):
        raise ValueError("Список отсутствовавших организаций имеет неверный формат.")

    def parse_date(value):
        for date_format in ("%d.%m.%Y", "%d/%m/%Y", "%Y-%m-%d"):
            try:
                return datetime.strptime(
                    str(value or "").strip(),
                    date_format,
                ).date()
            except ValueError:
                continue
        return None

    def parse_amount(value):
        normalized = str(value or "").replace("\u00a0", "").replace(" ", "")
        try:
            return Decimal(normalized.replace(",", ".")) if normalized else None
        except InvalidOperation:
            return None

    def get_profile(organization):
        organization_key = organization.strip().casefold()
        return next(
            (
                profile
                for name, profile in contractors.items()
                if name.strip().casefold() == organization_key
            ),
            None,
        )

    def get_contract_date(task, profile):
        if not profile:
            return None
        responsible_lines = {
            line.strip().casefold()
            for line in str(task.get("responsible") or "").splitlines()
        }
        contract = str(task.get("contract") or "").strip().casefold()
        for entry in profile.get("contracts", []):
            number = str(entry.get("number") or "").strip()
            if number and (
                number.casefold() == contract
                or number.casefold() in responsible_lines
            ):
                return parse_date(entry.get("date"))
        return parse_date(profile.get("contract_date"))

    def get_fine_rate(setting_prefix, contract_date):
        current_amount = parse_amount(settings.get(setting_prefix, ""))
        if current_amount is None:
            return None, "не задан текущий размер штрафа"
        if settings.get(f"{setting_prefix}_adjusted") != "1":
            return current_amount, ""
        effective_date = parse_date(
            settings.get(f"{setting_prefix}_effective_date")
        )
        if effective_date is None:
            return None, "не задана корректная дата изменения штрафа"
        if contract_date is None:
            return None, "не удалось определить дату договора"
        if contract_date < effective_date:
            previous_amount = parse_amount(
                settings.get(f"{setting_prefix}_previous")
            )
            if previous_amount is None:
                return None, "не задан прошлый размер штрафа"
            return previous_amount, ""
        return current_amount, ""

    status_counts = {}
    category_counts = {
        "Исполнительная документация": 0,
        "Строительно-монтажные работы": 0,
    }
    contractor_metrics = {}
    fine_metrics = {}
    task_rows = []
    shift_values = []
    unresolved_fines = []
    for index, task in enumerate(basis_tasks, start=1):
        organization = value_or_default(
            task.get("organization"),
            "Не указана",
        )
        content = str(task.get("content") or "").strip()
        status_lines = str(task.get("status") or "").splitlines()
        status = value_or_default(
            status_lines[0] if status_lines else "",
            "Не указан",
        )
        status_counts[status] = status_counts.get(status, 0) + 1
        category = (
            "Исполнительная документация"
            if _classify_telegram_work_type(
                _telegram_contract_subject(task)
            ) == TELEGRAM_WORK_TYPE_NAMES[0]
            else "Строительно-монтажные работы"
        )
        category_counts[category] += 1

        new_due_date = ""
        for line_index, line in enumerate(status_lines):
            if "новый срок" in line.casefold():
                new_due_date = (
                    line.split(":", 1)[1].strip()
                    if ":" in line and line.split(":", 1)[1].strip()
                    else (
                        status_lines[line_index + 1].strip()
                        if line_index + 1 < len(status_lines)
                        else ""
                    )
                )
                break
        initial_date = parse_date(task.get("due_date"))
        revised_date = parse_date(new_due_date)
        shifted_days = (
            (revised_date - initial_date).days
            if initial_date and revised_date
            else None
        )
        if shifted_days is not None:
            shift_values.append(shifted_days)

        contractor_metrics.setdefault(
            organization,
            {
                "active": 0,
                "not_completed": 0,
                "shifted_count": 0,
                "shifted_days": 0,
            },
        )
        if status != "Выполнено":
            contractor_metrics[organization]["active"] += 1
        if shifted_days is not None:
            contractor_metrics[organization]["shifted_count"] += 1
            contractor_metrics[organization]["shifted_days"] += shifted_days

        fine_metrics.setdefault(
            organization,
            {
                "absence_count": 0,
                "not_completed_count": 0,
                "absence_fine": Decimal("0"),
                "task_fine": Decimal("0"),
                "issues": [],
            },
        )
        task_fine_text = "—"
        if status == "Не выполнено":
            contractor_metrics[organization]["not_completed"] += 1
            profile = get_profile(organization)
            if profile and profile.get("is_our_organization"):
                task_fine_text = "Не применяется к своей организации"
            else:
                rate, issue = get_fine_rate(
                    "fine_task_delay",
                    get_contract_date(task, profile),
                )
                if rate is None:
                    task_fine_text = "Не рассчитано"
                else:
                    task_fine_text = f"{rate:,.2f} ₽".replace(",", " ")
        task_rows.append(
            (
                index,
                value_or_default(content),
                organization,
                value_or_default(task.get("due_date"), "Не указан"),
                status,
                value_or_default(new_due_date, "—"),
                f"{shifted_days:+d} дн." if shifted_days is not None else "—",
                category,
                task_fine_text,
            )
        )

    for task in raw_basis_tasks:
        organization = value_or_default(
            task.get("organization"),
            "Не указана",
        )
        status = value_or_default(
            str(task.get("status") or "").splitlines()[0],
            "Не указан",
        )
        if status != "Не выполнено":
            continue
        metrics = fine_metrics.setdefault(
            organization,
            {
                "absence_count": 0,
                "not_completed_count": 0,
                "absence_fine": Decimal("0"),
                "task_fine": Decimal("0"),
                "issues": [],
            },
        )
        metrics["not_completed_count"] += 1
        profile = get_profile(organization)
        if profile and profile.get("is_our_organization"):
            continue
        rate, issue = get_fine_rate(
            "fine_task_delay",
            get_contract_date(task, profile),
        )
        if rate is None:
            metrics["issues"].append(issue)
            unresolved_fines.append(f"{organization}: {issue}")
        else:
            metrics["task_fine"] += rate

    for organization in dict.fromkeys(
        name.strip() for name in absent_organizations if name.strip()
    ):
        profile = get_profile(organization)
        if profile and profile.get("is_our_organization"):
            continue
        metrics = fine_metrics.setdefault(
            organization,
            {
                "absence_count": 0,
                "not_completed_count": 0,
                "absence_fine": Decimal("0"),
                "task_fine": Decimal("0"),
                "issues": [],
            },
        )
        metrics["absence_count"] += 1
        rate, issue = get_fine_rate(
            "fine_meeting_absence",
            get_contract_date({}, profile),
        )
        if rate is None:
            metrics["issues"].append(issue)
            unresolved_fines.append(f"{organization}: {issue}")
        else:
            metrics["absence_fine"] += rate

    contractor_rows = sorted(
        (
            (
                name,
                metrics["active"],
                metrics["not_completed"],
                metrics["shifted_count"],
                (
                    round(
                        metrics["shifted_days"] / metrics["shifted_count"],
                        1,
                    )
                    if metrics["shifted_count"]
                    else 0
                ),
            )
            for name, metrics in contractor_metrics.items()
        ),
        key=lambda row: (-row[2], -row[1], -row[3], row[0].casefold()),
    )
    expected_statuses = (
        "Выполнено",
        "Не выполнено",
        "В работе",
        "На проверке",
    )
    status_rows = [
        (status, status_counts.pop(status, 0))
        for status in expected_statuses
    ]
    status_rows.extend(
        sorted(status_counts.items(), key=lambda item: item[0].casefold())
    )
    status_rows.sort(key=lambda row: row[1], reverse=True)
    fine_rows = []
    total_fines = Decimal("0")
    for organization, metrics in sorted(
        fine_metrics.items(),
        key=lambda item: (
            -(item[1]["absence_fine"] + item[1]["task_fine"]),
            item[0].casefold(),
        ),
    ):
        total = metrics["absence_fine"] + metrics["task_fine"]
        total_fines += total
        fine_rows.append(
            (
                organization,
                metrics["absence_count"],
                f'{metrics["absence_fine"]:,.2f} ₽'.replace(",", " "),
                metrics["not_completed_count"],
                f'{metrics["task_fine"]:,.2f} ₽'.replace(",", " "),
                f"{total:,.2f} ₽".replace(",", " "),
                ", ".join(dict.fromkeys(metrics["issues"])) or "—",
            )
        )
    average_shift_days = (
        sum(shift_values) / len(shift_values) if shift_values else 0
    )
    completed_task_count = sum(
        1 for row in task_rows if row[4] == "Выполнено"
    )
    task_count = len(basis_tasks)
    completion_percentage = (
        completed_task_count * 100 / task_count if task_count else 0
    )
    return {
        "task_rows": task_rows,
        "contractor_rows": contractor_rows,
        "fine_rows": fine_rows,
        "category_rows": list(category_counts.items()),
        "status_rows": status_rows,
        "task_count": task_count,
        "completed_task_count": completed_task_count,
        "completion_percentage": completion_percentage,
        "active_task_count": sum(
            1 for row in task_rows if row[4] != "Выполнено"
        ),
        "not_completed_count": sum(
            1 for row in task_rows if row[4] == "Не выполнено"
        ),
        "average_shift_days": average_shift_days,
        "average_shift_months": average_shift_days / 30.44,
        "shifted_task_count": len(shift_values),
        "total_fines": total_fines,
        "fines_complete": not unresolved_fines,
        "unresolved_fines": list(dict.fromkeys(unresolved_fines)),
    }


def _load_protocol_analytics_data(snapshot):
    with sqlite3.connect(DB_PATH) as connection:
        settings = dict(
            connection.execute(
                "SELECT key, value FROM object_settings"
            ).fetchall()
        )
        contractor_records = connection.execute(
            """
            SELECT id, organization_name, contract_number,
                   contract_date, is_our_organization
            FROM contractors
            """
        ).fetchall()
        additional_contracts = connection.execute(
            """
            SELECT contractor_id, contract_number, contract_date
            FROM contractor_contracts
            """
        ).fetchall()
    contractors = {}
    contractors_by_id = {}
    for (
        contractor_id,
        organization,
        contract_number,
        contract_date,
        is_our_organization,
    ) in contractor_records:
        profile = {
            "id": contractor_id,
            "contract_date": contract_date,
            "is_our_organization": bool(is_our_organization),
            "contracts": (
                [{"number": contract_number, "date": contract_date}]
                if contract_number or contract_date
                else []
            ),
        }
        contractors[organization] = profile
        contractors_by_id[contractor_id] = profile
    for contractor_id, contract_number, contract_date in additional_contracts:
        profile = contractors_by_id.get(contractor_id)
        if profile is not None:
            profile["contracts"].append(
                {
                    "number": contract_number,
                    "date": contract_date,
                }
            )
    return _protocol_analytics_data(
        snapshot,
        settings=settings,
        contractors=contractors,
    )


def _is_valid_inn(value):
    if not value.isdigit():
        return False
    if len(value) == 10:
        weights = (2, 4, 10, 3, 5, 9, 4, 6, 8)
        checksum = sum(int(digit) * weight for digit, weight in zip(value, weights))
        return checksum % 11 % 10 == int(value[-1])
    if len(value) == 12:
        first_weights = (7, 2, 4, 10, 3, 5, 9, 4, 6, 8)
        first_checksum = sum(
            int(digit) * weight
            for digit, weight in zip(value[:10], first_weights)
        ) % 11 % 10
        second_weights = (3, 7, 2, 4, 10, 3, 5, 9, 4, 6, 8)
        second_checksum = sum(
            int(digit) * weight
            for digit, weight in zip(value[:11], second_weights)
        ) % 11 % 10
        return (
            first_checksum == int(value[-2])
            and second_checksum == int(value[-1])
        )
    return False


def _fetch_dadata_response(api_request):
    for attempt in range(3):
        try:
            with _urlopen_with_dns_fallback(
                api_request,
                timeout=20,
            ) as response:
                return "success", json.loads(response.read().decode("utf-8"))
        except error.HTTPError as exception:
            return (
                "http_error",
                f"Сервис вернул HTTP {exception.code}: {exception.reason}",
            )
        except (
            error.URLError,
            TimeoutError,
            OSError,
            UnicodeDecodeError,
            ValueError,
        ) as exception:
            if attempt < 2:
                time.sleep(attempt + 1)
                continue
            return (
                "request_error",
                _connection_error_message("Dadata", exception),
            )


def _connection_error_message(service, exception, secret=""):
    reason = (
        exception.reason
        if isinstance(exception, error.URLError)
        else exception
    )
    details = str(reason).strip()
    if secret:
        details = details.replace(secret, "[скрыт]")
    if not details:
        details = type(reason).__name__
    details = details[:300]
    timeout_failure = (
        isinstance(reason, TimeoutError)
        or isinstance(reason, socket.timeout)
        or "timed out" in details.casefold()
        or "timeout" in details.casefold()
    )
    dns_failure = (
        isinstance(reason, socket.gaierror)
        or "getaddrinfo failed" in details.casefold()
        or "11001" in details
    )
    if timeout_failure:
        return (
            f"Не удалось подключиться к {service}: истекло время ожидания "
            "ответа сервера. Проверьте Kaspersky или другой сетевой фильтр, "
            "разрешите исходящие HTTPS-соединения к домену этого сервиса, "
            "проверьте VPN, прокси и доступность сети.\n"
            f"Причина: {details}"
        )
    if dns_failure:
        return (
            f"Не удалось подключиться к {service}: не удалось определить "
            "адрес сервера через DNS. Проверьте интернет-соединение, "
            "DNS-настройки Windows, корпоративный прокси и VPN.\n"
            "Если в Kaspersky выключена сетевой доступ для приложения "
            "Sablin's Field Note.exe, разрешите сетевую активность для "
            "этого приложения и доменов suggestions.dadata.ru и "
            "api.telegram.org. Не отключайте защиту Касперского целиком.\n"
            f"Причина: {details}"
        )
    return (
        f"Не удалось подключиться к {service}. Проверьте интернет-соединение, "
        "настройки прокси и брандмауэра. При корпоративном подключении "
        "корневой сертификат центра сертификации должен быть установлен "
        "в системном хранилище Windows.\n"
        f"Причина: {details}"
    )


def _create_telegram_analytics_image(analytics):
    font_path = _windows_font_path("arial.ttf")
    bold_font_path = _windows_font_path("arialbd.ttf")

    image_width = 1600
    margin = 48
    available_width = image_width - margin * 2
    row_height = 58
    antirating_rows = [
        row for row in analytics["contractor_rows"] if row[1]
    ][:10]
    image_height = (
        48
        + 38
        + 22
        + 142
        + 32
        + 42
        + 50
        + max(1, len(antirating_rows)) * row_height
        + 38
    )
    image = Image.new("RGB", (image_width, image_height), "#FFFFFF")
    draw = ImageDraw.Draw(image)
    title_font = ImageFont.truetype(str(bold_font_path), 30)
    section_font = ImageFont.truetype(str(bold_font_path), 24)
    metric_font = ImageFont.truetype(str(bold_font_path), 27)
    label_font = ImageFont.truetype(str(font_path), 17)
    table_header_font = ImageFont.truetype(str(bold_font_path), 16)
    table_cell_font = ImageFont.truetype(str(font_path), 18)
    table_rank_font = ImageFont.truetype(str(bold_font_path), 18)

    y = 44
    draw.text(
        (margin, y),
        "Сводные данные по исполнительской дисциплине",
        fill="#172554",
        font=title_font,
    )
    y += 60

    total_fines = f'{analytics["total_fines"]:,.2f} ₽'.replace(",", " ")
    if not analytics["fines_complete"]:
        total_fines += "*"
    completion_percentage = (
        f'{analytics["completion_percentage"]:.1f}%'.replace(".0%", "%")
    )
    metrics = (
        ("Всего задач", str(analytics["task_count"])),
        ("Процент выполнения", completion_percentage),
        ("Актуальные задачи", str(analytics["active_task_count"])),
        (
            "Средний сдвиг срока",
            f'{analytics["average_shift_days"]:.1f} дн. / '
            f'{analytics["average_shift_months"]:.1f} мес.',
        ),
        ("Возможные штрафы", total_fines),
    )
    card_gap = 12
    card_width = (available_width - card_gap * 4) // 5
    card_height = 136
    for index, (label, value) in enumerate(metrics):
        x = margin + index * (card_width + card_gap)
        draw.rounded_rectangle(
            (x, y, x + card_width, y + card_height),
            radius=12,
            fill="#EEF2F8",
            outline="#CBD5E1",
            width=2,
        )
        value_font = (
            ImageFont.truetype(str(bold_font_path), 22)
            if len(value) > 18
            else metric_font
        )
        draw.text(
            (x + 16, y + 34),
            value,
            fill="#263A5A",
            font=value_font,
        )
        draw.text(
            (x + 16, y + 91),
            label,
            fill="#475569",
            font=label_font,
        )

    y += card_height + 34
    draw.text(
        (margin, y),
        "Антирейтинг подрядчиков · нагрузка и срывы · топ-10",
        fill="#263A5A",
        font=section_font,
    )
    y += 42

    column_widths = (60, 660, 205, 185, 185, 209)
    headers = (
        "№",
        "Подрядчик",
        "Актуальные задачи",
        "Не выполнено",
        "Сдвинуто сроков",
        "Средний сдвиг, дн.",
    )
    x = margin
    header_height = 50
    for width, label in zip(column_widths, headers):
        draw.rectangle(
            (x, y, x + width, y + header_height),
            fill="#263A5A",
            outline="#CBD5E1",
            width=1,
        )
        draw.text(
            (x + (width - draw.textbbox((0, 0), label, font=table_header_font)[2]) // 2,
             y + (header_height - 19) // 2),
            label,
            fill="#FFFFFF",
            font=table_header_font,
        )
        x += width
    y += header_height

    if not antirating_rows:
        draw.rectangle(
            (margin, y, image_width - margin, y + row_height),
            fill="#F8FAFC",
            outline="#CBD5E1",
            width=1,
        )
        draw.text(
            (margin + 18, y + 18),
            "Нет актуальных задач",
            fill="#475569",
            font=table_cell_font,
        )
    else:
        tint_failure = "#F0DBE1"
        tint_shift = "#F1E3C8"
        tint_clear = "#E2EEE8"
        tint_workload = "#E2E9F7"
        for index, row in enumerate(antirating_rows, start=1):
            name, active, not_completed, shifted_count, average_shift = row
            original_name = str(name)
            name = original_name
            maximum_name_width = column_widths[1] - 28
            while (
                name
                and draw.textbbox((0, 0), name, font=table_cell_font)[2]
                > maximum_name_width
            ):
                name = name[:-1]
            if name != original_name:
                name = name.rstrip() + "…"
            values = (
                str(index),
                name,
                str(active),
                str(not_completed),
                str(shifted_count),
                f"{average_shift:.1f}" if shifted_count else "—",
            )
            backgrounds = (
                "#FFFFFF" if index % 2 else "#F8FAFC",
                "#FFFFFF" if index % 2 else "#F8FAFC",
                tint_workload,
                tint_failure if not_completed else tint_clear,
                tint_shift if shifted_count else tint_clear,
                (
                    tint_failure
                    if average_shift > 30
                    else tint_shift
                    if average_shift > 0
                    else tint_clear
                ),
            )
            x = margin
            for column, (width, value, background) in enumerate(
                zip(column_widths, values, backgrounds)
            ):
                draw.rectangle(
                    (x, y, x + width, y + row_height),
                    fill=background,
                    outline="#CBD5E1",
                    width=1,
                )
                font = table_rank_font if column == 0 else table_cell_font
                bounds = draw.textbbox((0, 0), value, font=font)
                if column == 1:
                    draw.text(
                        (x + 14, y + (row_height - (bounds[3] - bounds[1])) // 2),
                        value,
                        fill="#1E293B",
                        font=font,
                    )
                else:
                    draw.text(
                        (
                            x + (width - (bounds[2] - bounds[0])) // 2,
                            y + (row_height - (bounds[3] - bounds[1])) // 2,
                        ),
                        value,
                        fill="#1E293B",
                        font=font,
                    )
                x += width
            y += row_height

    output = BytesIO()
    image.save(output, format="PNG", optimize=True)
    return output.getvalue()


def _telegram_api_request(bot_token, method, payload, content_type):
    api_request = request.Request(
        f"https://api.telegram.org/bot{bot_token}/{method}",
        data=payload,
        headers={"Content-Type": content_type},
    )
    for attempt in range(3):
        try:
            with _urlopen_with_dns_fallback(
                api_request,
                timeout=20,
            ) as response:
                response_body = response.read()
            break
        except error.HTTPError as exception:
            try:
                result = json.loads(exception.read().decode("utf-8"))
            except (UnicodeDecodeError, ValueError):
                result = {}
            description = (
                result.get("description")
                if isinstance(result, dict)
                else None
            )
            if description:
                description = str(description).replace(bot_token, "[скрыт]")
                return "error", f"Telegram: {description}"
            return "error", f"Telegram вернул HTTP {exception.code}."
        except (
            error.URLError,
            TimeoutError,
            OSError,
            HTTPException,
        ) as exception:
            if attempt < 2:
                time.sleep(attempt + 1)
                continue
            return (
                "error",
                _connection_error_message(
                    "Telegram",
                    exception,
                    bot_token,
                ),
            )

    try:
        result = json.loads(response_body.decode("utf-8"))
    except (UnicodeDecodeError, ValueError):
        return "error", "Telegram вернул ответ в неизвестном формате."
    if not isinstance(result, dict):
        return "error", "Telegram вернул ответ в неизвестном формате."
    if not result.get("ok"):
        description = str(result.get("description") or "неизвестная ошибка")
        description = description.replace(bot_token, "[скрыт]")
        return "error", f"Telegram: {description}"
    return "success", result.get("result")


TELEGRAM_WORK_TYPE_NAMES = (
    "Проектно-изыскательские и документальные работы (ПИР и ИД)",
    "Лифты и вертикальный транспорт",
    "Наружные инженерные сети (НВК, ТС, НЭС)",
    "Внутренние инженерные сети (ОВиК, ВК, ЭОМ, СС, АПС)",
    "Фасадные, кровельные работы и остекление (тепловой контур)",
    "Отделочные работы (черновая и чистовая)",
    "Общестроительные работы (нулевой цикл, монолит, кладка, МК)",
    "Благоустройство территории и дорожные работы",
    "Вспомогательные, подготовительные работы и аренда спецтехники",
    "Навигация и мебель",
)


def _telegram_contract_subject(task):
    if "contract_subject" in task:
        return str(task.get("contract_subject") or "").strip()

    def subject_from_contract_text(value):
        for line in str(value or "").splitlines():
            line = line.strip()
            subject_start = line.find(" (")
            if (
                line.startswith("№")
                and subject_start > 0
                and line.endswith(")")
            ):
                return line[subject_start + 2:-1].strip()
        return ""

    subject = str(task.get("contract_subject") or "").strip()
    if subject:
        return subject
    contract = str(task.get("contract") or "").strip()
    subject = subject_from_contract_text(contract)
    if subject:
        return subject
    if contract and not contract.startswith("№"):
        return contract
    return subject_from_contract_text(task.get("responsible"))


def _classify_telegram_work_type(subject):
    text = re.sub(r"\s+", " ", str(subject or "").casefold())
    text = text.replace("ё", "е")

    def has(pattern):
        return re.search(pattern, text) is not None

    def nearby(first_pattern, second_pattern, distance=2):
        words = text.split()
        return any(
            re.search(second_pattern, words[neighbor]) is not None
            for index, word in enumerate(words)
            if re.search(first_pattern, word) is not None
            for neighbor in range(
                max(0, index - distance),
                min(len(words), index + distance + 1),
            )
        )

    if has(
        r"проектир|проектн|изыскан|геодез|геолог|экспертиз|смет|"
        r"обследован|авторск|надзор|исполнительн|документац|паспортизац|"
        r"\bпир\b"
    ) or (
        has(r"рабоч")
        and has(r"документ|чертеж")
    ):
        return TELEGRAM_WORK_TYPE_NAMES[0]
    if has(r"лифт|эскалатор|подъемник|траволатор") or (
        has(r"шахт")
        and nearby(r"шахт", r"лифт|эскалатор|подъемник")
    ):
        return TELEGRAM_WORK_TYPE_NAMES[1]

    outer_networks = has(
        r"наружн|внеплощадочн|внутриплощадочн|теплотрасс|теплосет|"
        r"ливнев|дренаж|колодц|коллектор|врезк|транше"
    ) or has(r"\b(?:гнб|нвк|тс|нэс)\b|\bлос\b") or (
        has(r"\b(?:ктп|ртп|тп)\b")
        and not has(r"металлоконструкц")
    )
    if (
        outer_networks
        or nearby(r"канализац", r"наружн|бытов")
        or nearby(r"водопровод", r"наружн")
    ):
        return TELEGRAM_WORK_TYPE_NAMES[2]

    if has(
        r"отоплен|вентиляц|кондиционир|холодоснабж|\b(?:итп|цтп)\b|"
        r"котельн|воздуховод|радиатор|теплоснабж|дымоудален|аспирац|"
        r"водоснабж|водоотведен|канализац|сантехн|насосн|водомер|"
        r"трубопровод|электр|освещ|силов|кабельн|проводк|щитов|"
        r"\b(?:вру|грщ)\b|заземлен|молниезащит|светильник|слаботоч|"
        r"подсветк|пожарн|сигнализац|\b(?:апс|апт)\b|\bсоуэ\b|"
        r"пожаротушен|скуд|видеонаблюден|домофон|интернет|"
        r"\bwi[\s-]?fi\b|\bвай[\s-]?фай\b|\bскс\b|связ|"
        r"автоматизац|диспетчеризац|аскуэ|\b(?:овик|вк|эом|сс)\b"
    ):
        return TELEGRAM_WORK_TYPE_NAMES[3]

    roof_work = has(r"кровл|кровельн|водосточ|парапет|наплавляем|фальц") or (
        has(r"мембран")
        and has(r"кровл")
    )
    facade_work = has(
        r"фасад|козырек|козырьк|утеплен|остеклен|окн|оконн|"
        r"витраж|светопрозрач|балкон|лоджи"
    )
    if roof_work or facade_work or (
        has(r"керамогранит")
        and has(r"фасад")
    ) or (
        has(r"штукатур")
        and has(r"фасад|мокрый")
    ):
        return TELEGRAM_WORK_TYPE_NAMES[4]

    if has(
        r"штукатур|шпатлев|шпаклев|стяжк|гипсокартон|отделк|"
        r"отделочн|покраск|окраск|малярн|обои|обойн|плитк|плиточн|"
        r"керамогранит|ламинат|линолеум|паркет|ковролин|топпинг|"
        r"потолк|армстронг|грильято|двер|фурнитур|плинтус|"
        r"\b(?:гкл|гвл)\b"
    ) or (
        has(r"наливн")
        and has(r"пол")
    ) or (
        has(r"перегородк")
        and has(r"\b(?:гкл|гвл)\b|гипсокартон|панел")
    ):
        return TELEGRAM_WORK_TYPE_NAMES[5]

    earthworks = has(
        r"землян|котлован|свайн|свай|шпунт|фундамент|ростверк|"
        r"гидроизоляц|подземн"
    ) or (
        has(r"разработк")
        and has(r"грунт")
    ) or (
        has(r"обратн")
        and has(r"засыпк")
    ) or (
        has(r"нулев")
        and has(r"цикл")
    )
    structural_work = has(
        r"монолит|бетон|армир|арматур|опалуб|перекрыт|колонн|"
        r"пилон|диафрагм|кладк|кирпич|газобетон|пеноблок|"
        r"керамзитобетон|пазогребн|каменн|металлоконструкц|"
        r"ферм|балок|ангар|каркас"
    ) or has(r"\b(?:пгп|мк|кмд|жби)\b") or (
        has(r"сборн")
        and has(r"железобетон")
    ) or (
        has(r"лестничн")
        and nearby(r"лестничн", r"марш")
    )
    if earthworks or structural_work:
        return TELEGRAM_WORK_TYPE_NAMES[6]

    if has(
        r"благоустройств|озеленен|асфальт|дорожн|тротуар|брусчатк|"
        r"бордюр|бортов|поребрик|газон|шлагбаум|разметк"
    ) or has(r"\bмаф\b"):
        return TELEGRAM_WORK_TYPE_NAMES[7]

    if (
        has(r"посадк")
        and nearby(r"посадк", r"дерев|кустар|растен")
    ) or (
        has(r"детск|спортивн")
        and nearby(r"детск|спортивн", r"площадк")
    ) or (
        has(r"огражден")
        and nearby(r"огражден", r"территор|забор|площадк")
    ):
        return TELEGRAM_WORK_TYPE_NAMES[7]

    auxiliary_work = has(
        r"демонтаж|снос|вывоз|утилизац|клининг|уборк|механизм|"
        r"охран|пусконалад"
    ) or has(r"\bпнр\b")
    rental_or_temporary_work = (
        has(r"аренд")
        and nearby(r"аренд", r"техник|кран|лес|механизм|оборудован")
    ) or (
        has(r"башенн")
        and nearby(r"башенн", r"кран")
    ) or (
        has(r"бытов")
        and nearby(r"бытов", r"городк")
    ) or (
        has(r"временн")
        and nearby(r"временн", r"дорог|сет|огражден")
    ) or (
        has(r"\bлес\w*\b")
        and has(r"строительн|инвентарн|фасад|монтаж|аренд")
    )
    if auxiliary_work or rental_or_temporary_work:
        return TELEGRAM_WORK_TYPE_NAMES[8]
    if has(r"навигац|мебел"):
        return TELEGRAM_WORK_TYPE_NAMES[9]
    return None


def _telegram_work_type_counts(snapshot):
    if not isinstance(snapshot, dict):
        raise ValueError("Данные протокола имеют неверный формат.")
    tasks = snapshot.get("basis_tasks", [])
    if not isinstance(tasks, list) or any(
        not isinstance(task, dict) for task in tasks
    ):
        raise ValueError("Список задач протокола имеет неверный формат.")

    counts = dict.fromkeys(TELEGRAM_WORK_TYPE_NAMES, 0)
    for task in tasks:
        status = str(task.get("status") or "").splitlines()
        if status and status[0].strip().casefold() == "выполнено":
            continue
        work_type = _classify_telegram_work_type(
            _telegram_contract_subject(task)
        )
        if work_type is not None:
            counts[work_type] += 1
    return sorted(
        (
            (name, count)
            for name, count in counts.items()
            if count
        ),
        key=lambda item: -item[1],
    )


def _send_telegram_analytics(bot_token, chat_id, message, analytics):
    image_bytes = _create_telegram_analytics_image(analytics)
    message_result = _telegram_api_request(
        bot_token,
        "sendMessage",
        urlencode({"chat_id": chat_id, "text": message}).encode("utf-8"),
        "application/x-www-form-urlencoded",
    )
    if message_result[0] != "success":
        return "error", f"Не удалось отправить сообщение. {message_result[1]}"

    boundary = "----FieldNote" + uuid.uuid4().hex
    boundary_bytes = boundary.encode("ascii")
    photo_payload = b"".join(
        (
            b"--" + boundary_bytes + b"\r\n",
            b'Content-Disposition: form-data; name="chat_id"\r\n\r\n',
            chat_id.encode("utf-8") + b"\r\n",
            b"--" + boundary_bytes + b"\r\n",
            (
                b'Content-Disposition: form-data; name="photo"; '
                b'filename="analytics.png"\r\n'
            ),
            b"Content-Type: image/png\r\n\r\n",
            image_bytes,
            b"\r\n--" + boundary_bytes + b"--\r\n",
        )
    )
    photo_result = _telegram_api_request(
        bot_token,
        "sendPhoto",
        photo_payload,
        f"multipart/form-data; boundary={boundary}",
    )
    if photo_result[0] != "success":
        return (
            "partial",
            "Текст отправлен, но изображение отправить не удалось. "
            + photo_result[1],
        )
    return "success", "Аналитика отправлена в Telegram."


def _split_protocol_signatory(value):
    signatory = str(value).strip()
    match = re.fullmatch(
        r"(.*?)\s+\((Действующий на основании .+)\)",
        signatory,
    )
    if not match:
        return signatory, ""
    return match.group(1).strip(), match.group(2).strip()


def _protocol_basis_previous_details(task):
    status = str(task.get("previous_status") or "").strip()
    if not status:
        return ""
    details = [f"ранее: {status}"]
    previous_due_date = str(
        task.get("previous_due_date")
        or ""
    ).strip()
    if not previous_due_date and status in ("Не выполнено", "В работе"):
        initial_due_date = str(
            task.get("initial_due_date")
            or ""
        ).strip()
        due_date = str(task.get("due_date") or "").strip()
        if due_date and due_date != initial_due_date:
            previous_due_date = due_date
    if previous_due_date:
        details.append(f"Новый срок: {previous_due_date}")
    return f"({'; '.join(details)})"


def _protocol_acknowledgment_parts(acknowledgment):
    signatory_names = []
    authorities = []
    for value in acknowledgment.get("signatories", []):
        if not value:
            continue
        name, authority = _split_protocol_signatory(value)
        if name:
            signatory_names.append(name)
        if authority:
            if re.match(
                r"^Действующий на основании приказ(?:а)?(?=\s|№|$)",
                authority,
                flags=re.IGNORECASE,
            ):
                authority = re.sub(
                    r"^Действующий на основании приказ(?:а)?(?=\s|№|$)",
                    "Действующий на основании приказа",
                    authority,
                    count=1,
                    flags=re.IGNORECASE,
                )
            authorities.append(f"({authority})")
    signature = (
        "____________________________/ "
        f"{'; '.join(signatory_names)}/"
        if signatory_names
        else "____________________________/"
    )
    return signature, "\n".join(authorities)


def _protocol_acknowledgment_block(acknowledgment):
    signature, authority = _protocol_acknowledgment_parts(acknowledgment)
    lines = [acknowledgment.get("organization", ""), signature]
    if authority:
        lines.extend(authority.splitlines())
    return "\n".join(lines)


def _format_protocol_appendix_organizations(task):
    if task.get("all_contractors"):
        return "Подрядчикам"

    organizations = []
    for contractor in task.get("contractors", []):
        if isinstance(contractor, dict):
            name = str(contractor.get("organization", "")).strip()
            responsible_person = str(
                contractor.get("responsible_person", "")
            ).strip()
            if name and responsible_person:
                organizations.append(f"{name}\n{responsible_person}")
            elif name:
                organizations.append(name)
        else:
            name = str(contractor).strip()
            if name:
                organizations.append(name)

    return "\n".join(organizations)


def _protocol_basis_table_title(snapshot):
    basis_number = str(snapshot.get("basis_protocol_number") or "").strip()
    basis_date = str(snapshot.get("basis_protocol_date") or "").strip()
    if not (basis_number or basis_date):
        return ""
    return (
        "ЗАДАЧИ ПО ПРОТОКОЛУ "
        f"№{basis_number or '—'} от {basis_date or '—'}:"
    )


def _protocol_has_no_new_tasks(snapshot):
    has_basis = snapshot.get("has_protocol_basis")
    if has_basis is None:
        has_basis = bool(
            snapshot.get("basis_protocol_number")
            or snapshot.get("basis_protocol_date")
        )
    return bool(has_basis) and not snapshot.get("tasks")


def _protocol_resolution_title(snapshot):
    if _protocol_has_no_new_tasks(snapshot):
        protocol_date = str(snapshot.get("protocol_date") or "").strip()
        date_prefix = f"{protocol_date}г. " if protocol_date else ""
        return f"{date_prefix}НОВЫЕ ЗАДАЧИ ОТСУТСТВУЮТ"
    return snapshot.get("resolution_title", "ПОСТАНОВИЛИ:")


def _strip_protocol_object_quotes(value):
    return str(value).strip().strip(" \t\r\n«»\"“”'‘’")


def _format_protocol_meeting_text(value):
    text = " ".join(str(value).split())
    prefix, separator, object_name = text.partition("на объекте:")
    if not separator:
        return text
    object_name = _strip_protocol_object_quotes(object_name)
    return f"{prefix}{separator} {object_name}".rstrip()


class JustifiedParagraph(tk.Canvas):
    def __init__(self, parent, font, **options):
        self.foreground = options.pop(
            "foreground",
            PROTOCOL_PREVIEW_FOREGROUND,
        )
        self.horizontal_padding = options.pop("horizontal_padding", 0)
        self.vertical_padding = options.pop("vertical_padding", 0)
        super().__init__(
            parent,
            background=PROTOCOL_PREVIEW_BACKGROUND,
            borderwidth=0,
            highlightthickness=0,
            height=1,
            **options,
        )
        self._font = tkfont.Font(root=parent, font=font)
        self._base_font_size = self._font.cget("size")
        self._text = ""
        self._last_width = None
        self.bind("<Configure>", self._on_configure)

    def set_zoom(self, zoom):
        self._font.configure(
            size=max(6, round(self._base_font_size * zoom))
        )
        self._last_width = None
        self.after_idle(self._render)

    def set_text(self, value):
        self._text = " ".join(str(value).split())
        self._last_width = None
        self.after_idle(self._render)

    def _on_configure(self, event):
        if event.width != self._last_width:
            self._render(event.width)

    def _render(self, width=None):
        if not self.winfo_exists():
            return
        width = max(1, width or self.winfo_width())
        if width <= 1:
            return
        self._last_width = width
        text_width = max(1, width - 2 * self.horizontal_padding)
        self.delete("all")
        words = self._text.split()
        lines = []
        current_line = []
        for word in words:
            candidate = " ".join(current_line + [word])
            if current_line and self._font.measure(candidate) > text_width:
                lines.append(current_line)
                current_line = [word]
            else:
                current_line.append(word)
        if current_line:
            lines.append(current_line)

        line_height = self._font.metrics("linespace")
        height = (
            max(line_height, line_height * len(lines))
            + 2 * self.vertical_padding
        )
        if self.winfo_reqheight() != height:
            self.configure(height=height)
        for row, line in enumerate(lines):
            y = self.vertical_padding + row * line_height
            if row == len(lines) - 1 or len(line) < 2:
                self.create_text(
                    self.horizontal_padding,
                    y,
                    text=" ".join(line),
                    anchor="nw",
                    font=self._font,
                    fill=self.foreground,
                )
                continue
            word_widths = [self._font.measure(word) for word in line]
            space_width = (
                text_width - sum(word_widths)
            ) / (len(line) - 1)
            x = self.horizontal_padding
            for word, word_width in zip(line, word_widths):
                self.create_text(
                    x,
                    y,
                    text=word,
                    anchor="nw",
                    font=self._font,
                    fill=self.foreground,
                )
                x += word_width + space_width


class _DataBlob(ctypes.Structure):
    _fields_ = [
        ("cbData", ctypes.c_uint32),
        ("pbData", ctypes.POINTER(ctypes.c_byte)),
    ]


def _protect_api_key(value):
    return _protect_local_secret(
        value,
        "Sablin's FieldNote Dadata API key",
    )


def _unprotect_api_key(value):
    return _unprotect_local_secret(value)


def _protect_local_secret(value, description):
    return _transform_local_secret(
        value,
        protect=True,
        description=description,
    )


def _unprotect_local_secret(value):
    return _transform_local_secret(value, protect=False)


def _transform_local_secret(value, protect, description=None):
    if not hasattr(ctypes, "WinDLL"):
        raise OSError("Шифрование ключа доступно только в Windows.")

    from ctypes import wintypes

    input_buffer = ctypes.create_string_buffer(value)
    input_blob = _DataBlob(
        len(value),
        ctypes.cast(input_buffer, ctypes.POINTER(ctypes.c_byte)),
    )
    output_blob = _DataBlob()
    crypt32 = ctypes.WinDLL("Crypt32.dll", use_last_error=True)
    kernel32 = ctypes.WinDLL("Kernel32.dll", use_last_error=True)

    if protect:
        transform = crypt32.CryptProtectData
        transform.argtypes = [
            ctypes.POINTER(_DataBlob),
            wintypes.LPCWSTR,
            ctypes.POINTER(_DataBlob),
            ctypes.c_void_p,
            ctypes.c_void_p,
            wintypes.DWORD,
            ctypes.POINTER(_DataBlob),
        ]
        succeeded = transform(
            ctypes.byref(input_blob),
            description,
            None,
            None,
            None,
            1,
            ctypes.byref(output_blob),
        )
        description = None
    else:
        transform = crypt32.CryptUnprotectData
        description = wintypes.LPWSTR()
        transform.argtypes = [
            ctypes.POINTER(_DataBlob),
            ctypes.POINTER(wintypes.LPWSTR),
            ctypes.POINTER(_DataBlob),
            ctypes.c_void_p,
            ctypes.c_void_p,
            wintypes.DWORD,
            ctypes.POINTER(_DataBlob),
        ]
        succeeded = transform(
            ctypes.byref(input_blob),
            ctypes.byref(description),
            None,
            None,
            None,
            1,
            ctypes.byref(output_blob),
        )

    if not succeeded:
        error = ctypes.get_last_error()
        raise OSError(
            error,
            "Не удалось обработать данные средствами Windows.",
        )

    try:
        return ctypes.string_at(output_blob.pbData, output_blob.cbData)
    finally:
        kernel32.LocalFree.argtypes = [ctypes.c_void_p]
        kernel32.LocalFree.restype = ctypes.c_void_p
        kernel32.LocalFree(output_blob.pbData)
        if description:
            kernel32.LocalFree(description)


def _position_tooltip(tooltip, x, y, anchor_y=None):
    screen_width = tooltip.winfo_screenwidth()
    screen_height = tooltip.winfo_screenheight()
    max_label_width = max(1, screen_width - 24)
    for child in tooltip.winfo_children():
        if not isinstance(child, tk.Label):
            continue
        try:
            wraplength = int(float(child.cget("wraplength")))
        except (tk.TclError, TypeError, ValueError):
            continue
        if not wraplength or wraplength > max_label_width:
            child.configure(wraplength=max_label_width)

    tooltip.update_idletasks()
    tooltip_width = tooltip.winfo_reqwidth()
    tooltip_height = tooltip.winfo_reqheight()
    x = min(max(4, x), max(4, screen_width - tooltip_width - 4))
    if y + tooltip_height > screen_height - 4 and anchor_y is not None:
        y = anchor_y - tooltip_height - 4
    y = min(max(4, y), max(4, screen_height - tooltip_height - 4))
    tooltip.geometry(f"+{x}+{y}")


class FieldHint(tk.Label):
    def __init__(self, parent, text, hint, **kwargs):
        kwargs.setdefault("background", COLORS["surface"])
        kwargs.setdefault("foreground", COLORS["text"])
        kwargs.setdefault("font", ("Segoe UI", 10))
        super().__init__(parent, text=text, **kwargs)
        self.hint = hint
        self.bind("<Enter>", self._show_hint)
        self.bind("<Leave>", self._hide_hint)
        self.tooltip = None

    def _show_hint(self, _event):
        if self.tooltip:
            return
        x = self.winfo_rootx() + 24
        y = self.winfo_rooty() + 24
        self.tooltip = tk.Toplevel(self)
        self.tooltip.wm_overrideredirect(True)
        self.tooltip.configure(background=COLORS["border"])
        tk.Label(
            self.tooltip,
            text=self.hint,
            background=COLORS["border"],
            foreground=COLORS["text"],
            font=("Segoe UI", 9),
            padx=10,
            pady=7,
            justify="left",
        ).pack()
        _position_tooltip(
            self.tooltip,
            x,
            y,
            anchor_y=self.winfo_rooty(),
        )

    def _hide_hint(self, _event):
        if self.tooltip:
            self.tooltip.destroy()
            self.tooltip = None


class _ThemedMessageBox:
    def showinfo(self, title, message, parent=None):
        return parent._show_app_message(title, message, "info")

    def showwarning(
        self,
        title,
        message,
        parent=None,
        warning_key=None,
    ):
        return parent._show_app_message(
            title,
            message,
            "warning",
            warning_key=warning_key,
        )

    def showerror(self, title, message, parent=None):
        return parent._show_app_message(title, message, "error")

    def askyesno(
        self,
        title,
        message,
        parent=None,
        yes_text="Да",
        no_text="Нет",
    ):
        return parent._show_app_message(
            title,
            message,
            "confirmation",
            yes_text=yes_text,
            no_text=no_text,
        )


messagebox = _ThemedMessageBox()


class FieldNoteApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Sablin's FieldNote")
        icon_path = _resource_path("assets/app.ico")
        if icon_path.exists():
            self.iconbitmap(default=str(icon_path))
        self.geometry(f"{WINDOW_WIDTH}x{WINDOW_HEIGHT}")
        self.minsize(980, 680)
        self.state("zoomed")
        self.configure(background=COLORS["window"])
        self._transparent_window_icon = None
        self._pending_field_saves = {}
        self._background_results = queue.Queue()
        self._background_executor = ThreadPoolExecutor(max_workers=4)
        self._closing = False
        self._active_message_dialog = None
        self._dismissed_warning_keys = set()
        self._protocol_preview_render_generation = 0
        self._protocol_analytics_render_generation = 0
        self._protocol_draft_save_after = None
        self._protocol_draft_restoring = False
        self._protocol_draft_suppressed = False
        self._protocol_draft_error_reported = False
        self._protocol_current_step = "general"
        self._organization_lookup_in_progress = set()
        self._organization_warning_inn = None
        self._contractor_lookup_in_progress = set()
        self._contractor_warning_lookup_keys = set()
        self._full_text_tooltip = None
        self._full_text_tooltip_widget = None
        self._full_text_tooltip_text = None
        self.protocol_current_snapshot = None
        self.protocol_current_id = None
        self.protocol_basis_id = None
        self.protocol_basis_snapshot = None
        self.protocol_basis_number = ""
        self.protocol_basis_date = ""
        self.protocol_basis_task_manual_mode = False
        self._protocol_basis_task_scroll_position = None
        self._protocol_basis_task_align_after = None
        self._protocol_basis_task_sync_after = None
        self.protocol("WM_DELETE_WINDOW", self._close_application)

        try:
            self.tk.call("tk", "scaling", 1.25)
        except tk.TclError:
            pass

        self._configure_styles()
        self._init_database()
        self.withdraw()
        if self._license_accepted():
            self._build_layout()
            self.deiconify()
            self.after_idle(self._restore_protocol_draft)
        else:
            self.after_idle(self._ensure_license_accepted)
        self.after(50, self._process_background_results)
        self.bind_all("<Control-KeyPress>", self._paste_from_keyboard)
        self.bind_all("<Control-KeyRelease>", lambda _event: None)
        self.bind_all("<Shift-KeyPress-Insert>", self._paste_from_keyboard)
        self.bind_all(
            "<KeyRelease>",
            self._on_protocol_draft_activity,
            add="+",
        )
        self.bind_all(
            "<ButtonRelease-1>",
            self._on_protocol_draft_activity,
            add="+",
        )
        self.bind_all(
            "<<ComboboxSelected>>",
            self._on_protocol_draft_activity,
            add="+",
        )
        self.bind_all(
            "<<DateSelected>>",
            self._on_protocol_draft_activity,
            add="+",
        )
        self.bind_all("<MouseWheel>", self._on_mousewheel)
        self.bind_all("<Button-4>", self._on_mousewheel)
        self.bind_all("<Button-5>", self._on_mousewheel)
        self.bind_all(
            "<Enter>",
            self._show_clipped_text_tooltip,
            add="+",
        )
        self.bind_all(
            "<Leave>",
            self._hide_clipped_text_tooltip,
            add="+",
        )
        self.bind_all(
            "<Motion>",
            self._show_clipped_text_tooltip_for_dropdown_item,
            add="+",
        )
        self.bind_all(
            "<Button-1>",
            self._close_date_picker_on_outside_click,
            add="+",
        )
        self.after(100, self._darken_system_title_bar)

    def _paste_from_keyboard(self, event):
        widget = event.widget
        if not getattr(widget, "_fieldnote_paste_callback", None):
            widget = self.focus_get()
        if widget is None:
            return None

        key = event.keysym.lower()
        keycode = getattr(event, "keycode", None)
        if event.keysym == "Insert" or keycode == 86 or key in ("v", "м"):
            callback = getattr(widget, "_fieldnote_paste_callback", None)
            if callback:
                callback()
                return "break"
        if keycode == 65 or key in ("a", "ф"):
            if self._select_all_focused_text(widget):
                return "break"
        elif keycode == 67 or key in ("c", "с"):
            if self._copy_focused_text(widget):
                return "break"
        return None

    def _copy_selected_text(self, event):
        widget = event.widget
        if not widget.tag_ranges(tk.SEL):
            return "break"
        selected_text = widget.get(tk.SEL_FIRST, tk.SEL_LAST)
        widget.clipboard_clear()
        widget.clipboard_append(selected_text)
        return "break"

    def _show_clipped_text_tooltip(self, event):
        widget = event.widget
        widget_path = str(widget)
        if widget_path != self._full_text_tooltip_widget:
            self._hide_clipped_text_tooltip()
        if isinstance(widget, str):
            try:
                widget_class = self.tk.call("winfo", "class", widget)
                if widget_class != "Listbox":
                    return
                text = self.tk.call(
                    widget,
                    "get",
                    self.tk.call(widget, "nearest", event.y),
                )
                widget_font = self.tk.call(widget, "cget", "-font")
                available_width = (
                    int(self.tk.call("winfo", "width", widget)) - 12
                )
                widget_x = int(self.tk.call("winfo", "rootx", widget))
                widget_y = int(self.tk.call("winfo", "rooty", widget))
                widget_height = int(
                    self.tk.call("winfo", "height", widget)
                )
                widget_path = widget
            except tk.TclError:
                return
        elif isinstance(widget, ttk.Combobox):
            text = widget.get()
            widget_font = widget.cget("font")
            available_width = widget.winfo_width() - 32
            widget_x = widget.winfo_rootx()
            widget_y = widget.winfo_rooty()
            widget_height = widget.winfo_height()
            widget_path = str(widget)
        elif isinstance(widget, (ttk.Entry, tk.Entry)):
            text = widget.get()
            widget_font = widget.cget("font")
            available_width = widget.winfo_width() - 16
            widget_x = widget.winfo_rootx()
            widget_y = widget.winfo_rooty()
            widget_height = widget.winfo_height()
            widget_path = str(widget)
        elif isinstance(widget, tk.Listbox):
            text = widget.get(widget.nearest(event.y))
            widget_font = widget.cget("font")
            available_width = widget.winfo_width() - 12
            widget_x = widget.winfo_rootx()
            widget_y = widget.winfo_rooty()
            widget_height = widget.winfo_height()
            widget_path = str(widget)
        else:
            return

        if not text or not text.strip():
            if widget_path == self._full_text_tooltip_widget:
                self._hide_clipped_text_tooltip()
            return

        try:
            measured_font = tkfont.Font(root=self, font=widget_font)
            if (
                available_width <= 0
                or measured_font.measure(text) <= available_width
            ):
                if widget_path == self._full_text_tooltip_widget:
                    self._hide_clipped_text_tooltip()
                return
        except tk.TclError:
            return

        if (
            self._full_text_tooltip
            and widget_path == self._full_text_tooltip_widget
            and text == self._full_text_tooltip_text
        ):
            return
        self._hide_clipped_text_tooltip()
        tooltip = tk.Toplevel(self)
        tooltip.wm_overrideredirect(True)
        tooltip.configure(background=COLORS["border"])
        tk.Label(
            tooltip,
            text=text,
            background=COLORS["surface_alt"],
            foreground=COLORS["text"],
            font=("Segoe UI", 9),
            padx=10,
            pady=7,
            justify="left",
            anchor="w",
            wraplength=480,
        ).pack(padx=1, pady=1)
        x = widget_x + 12
        y = widget_y + widget_height + 4
        _position_tooltip(
            tooltip,
            x,
            y,
            anchor_y=widget_y,
        )
        self._full_text_tooltip = tooltip
        self._full_text_tooltip_widget = widget_path
        self._full_text_tooltip_text = text

    def _show_clipped_text_tooltip_for_dropdown_item(self, event):
        widget = event.widget
        if isinstance(widget, tk.Listbox):
            self._show_clipped_text_tooltip(event)
            return
        if not isinstance(widget, str):
            return
        try:
            widget_class = self.tk.call("winfo", "class", widget)
        except tk.TclError:
            return
        if widget_class == "Listbox":
            self._show_clipped_text_tooltip(event)

    def _hide_clipped_text_tooltip(self, event=None):
        if (
            event is not None
            and str(event.widget) != self._full_text_tooltip_widget
        ):
            return
        if self._full_text_tooltip:
            self._full_text_tooltip.destroy()
            self._full_text_tooltip = None
            self._full_text_tooltip_widget = None
            self._full_text_tooltip_text = None

    @staticmethod
    def _select_all_focused_text(widget):
        if isinstance(widget, tk.Text):
            widget.tag_add("sel", "1.0", "end-1c")
            widget.mark_set("insert", "end-1c")
            return True
        if hasattr(widget, "selection_range"):
            widget.selection_range(0, tk.END)
            return True
        return False

    def _copy_focused_text(self, widget):
        if isinstance(widget, tk.Text):
            selection = widget.tag_ranges("sel")
            if not selection:
                return False
            text = widget.get(selection[0], selection[1])
        elif (
            hasattr(widget, "selection_present")
            and widget.selection_present()
        ):
            start = widget.index("sel.first")
            end = widget.index("sel.last")
            text = widget.get()[start:end]
        else:
            return False

        self.clipboard_clear()
        self.clipboard_append(text)
        return True

    def _schedule_field_save(self, widget, callback):
        pending = self._pending_field_saves.get(widget)
        if pending:
            self.after_cancel(pending[0])
        after_id = self.after(300, self._run_field_save, widget)
        self._pending_field_saves[widget] = (after_id, callback)

    def _run_field_save(self, widget):
        pending = self._pending_field_saves.pop(widget, None)
        if pending and widget.winfo_exists():
            pending[1]()

    def _flush_field_save(self, widget, callback=None):
        pending = self._pending_field_saves.pop(widget, None)
        if pending:
            self.after_cancel(pending[0])
            callback = pending[1]
        if callback and widget.winfo_exists():
            callback()

    def _cancel_field_save(self, widget):
        pending = self._pending_field_saves.pop(widget, None)
        if pending:
            self.after_cancel(pending[0])

    def _flush_pending_field_saves(self):
        for widget in tuple(self._pending_field_saves):
            self._flush_field_save(widget)

    def _run_in_background(self, worker, callback):
        future = self._background_executor.submit(worker)
        future.add_done_callback(
            lambda completed: self._background_results.put(
                (callback, completed.result())
            )
        )

    def _process_background_results(self):
        if self._closing:
            return
        while True:
            try:
                callback, result = self._background_results.get_nowait()
            except queue.Empty:
                break
            callback(result)
        if self.winfo_exists():
            self.after(50, self._process_background_results)

    def _on_mousewheel(self, event):
        widget = event.widget
        scroll_canvas = None
        while widget is not None:
            if widget is getattr(self, "object_canvas", None):
                scroll_canvas = self.object_canvas
                break
            if widget is getattr(self, "contractors_canvas", None):
                scroll_canvas = self.contractors_canvas
                break
            if widget is getattr(self, "protocol_canvas", None):
                scroll_canvas = self.protocol_canvas
                break
            if widget is getattr(self, "protocol_appendix_canvas", None):
                scroll_canvas = self.protocol_appendix_canvas
                break
            if widget is getattr(self, "protocol_basis_task_canvas", None):
                scroll_canvas = self.protocol_basis_task_canvas
                break
            if widget is getattr(self, "protocol_preview_canvas", None):
                scroll_canvas = self.protocol_preview_canvas
                break
            if widget is getattr(self, "protocol_database_canvas", None):
                scroll_canvas = self.protocol_database_canvas
                break
            if widget is getattr(self, "protocol_analytics_canvas", None):
                scroll_canvas = self.protocol_analytics_canvas
                break
            if widget is getattr(self, "settings_canvas", None):
                scroll_canvas = self.settings_canvas
                break
            if widget in getattr(self, "protocol_attendance_canvases", ()):
                scroll_canvas = widget
                break
            widget = getattr(widget, "master", None)
        if scroll_canvas is None:
            return None

        if (
            scroll_canvas is getattr(self, "protocol_preview_canvas", None)
            and getattr(event, "state", 0) & 0x4
        ):
            return self._zoom_protocol_preview(event)

        if scroll_canvas in (
            getattr(self, "protocol_canvas", None),
            getattr(self, "protocol_appendix_canvas", None),
            getattr(self, "protocol_basis_task_canvas", None),
            getattr(self, "protocol_preview_canvas", None),
            getattr(self, "protocol_database_canvas", None),
            getattr(self, "protocol_analytics_canvas", None),
        ):
            bounds = scroll_canvas.bbox("all")
            if (
                bounds is None
                or bounds[3] <= scroll_canvas.winfo_height() + 1
            ):
                scroll_canvas.yview_moveto(0)
                return "break"

        if getattr(event, "num", None) == 4:
            scroll_units = -1
        elif getattr(event, "num", None) == 5:
            scroll_units = 1
        else:
            scroll_units = int(-event.delta / 120)
            if scroll_units == 0 and event.delta:
                scroll_units = -1 if event.delta > 0 else 1
        if scroll_canvas is self.contractors_canvas:
            scroll_units *= 3
        scroll_canvas.yview_scroll(scroll_units, "units")
        return "break"

    def _scroll_contractors_horizontally(self, *args):
        self.contractors_canvas.xview(*args)
        self.contractors_header_canvas.xview(*args)

    def _update_contractors_scrollregion(self):
        scrollregion = self.contractors_canvas.bbox("all")
        self.contractors_canvas.configure(scrollregion=scrollregion)
        header_bbox = self.contractors_header_canvas.bbox("all")
        if scrollregion is None:
            header_scrollregion = (0, 0, 0, 0)
        elif header_bbox is None:
            header_scrollregion = (scrollregion[0], 0, scrollregion[2], 0)
        else:
            header_scrollregion = (
                scrollregion[0],
                header_bbox[1],
                scrollregion[2],
                header_bbox[3],
            )
        self.contractors_header_canvas.configure(
            scrollregion=header_scrollregion
        )

    def _expand_contract_number_column(self, value):
        required_width = tkfont.Font(
            self,
            font=("Segoe UI", 10),
        ).measure(value) + 56
        current_width = self._contractor_contract_column_widths[0]
        if required_width <= current_width:
            return

        self._contractor_contract_column_widths = (
            required_width,
            *self._contractor_contract_column_widths[1:],
        )
        self.contractors_header_row.grid_columnconfigure(
            7,
            minsize=required_width,
        )
        for label in self.contractors_header_row.grid_slaves(row=0, column=7):
            label.configure(wraplength=required_width - 16)
        for contractor_row in self.contractors_rows.winfo_children():
            if contractor_row.winfo_manager() == "grid":
                contractor_row.grid_columnconfigure(
                    7,
                    minsize=required_width,
                )
        for contract_frame in self._contractor_contract_frames.values():
            if not contract_frame.winfo_exists():
                continue
            contract_frame.grid_columnconfigure(
                0,
                minsize=required_width,
                weight=1,
            )
            for contract_line in contract_frame.winfo_children():
                if isinstance(contract_line, ttk.Frame):
                    contract_line.grid_columnconfigure(
                        0,
                        minsize=required_width,
                        weight=1,
                    )
        self.after_idle(self._update_contractors_scrollregion)

    def _configure_styles(self):
        style = ttk.Style(self)
        style.theme_use("clam")
        self.option_add("*TCombobox*Listbox.background", COLORS["surface_alt"])
        self.option_add("*TCombobox*Listbox.foreground", COLORS["text"])
        self.option_add(
            "*TCombobox*Listbox.selectBackground",
            COLORS["accent"],
        )
        self.option_add(
            "*TCombobox*Listbox.selectForeground",
            "#0B1220",
        )

        style.configure("App.TFrame", background=COLORS["window"])
        style.configure("Sidebar.TFrame", background=COLORS["sidebar"])
        style.configure("Surface.TFrame", background=COLORS["surface"])
        style.configure("Brand.TLabel",
                        background=COLORS["sidebar"],
                        foreground=COLORS["sidebar_text"],
                        font=("Segoe UI", 14, "bold"))
        style.configure("PageTitle.TLabel",
                        background=COLORS["window"],
                        foreground=COLORS["text"],
                        font=("Segoe UI", 24, "bold"))
        style.configure("PageSubtitle.TLabel",
                        background=COLORS["window"],
                        foreground=COLORS["muted"],
                        font=("Segoe UI", 10))
        style.configure("Section.TLabel",
                        background=COLORS["surface"],
                        foreground=COLORS["text"],
                        font=("Segoe UI", 12, "bold"))
        style.configure("EmptyTitle.TLabel",
                        background=COLORS["surface"],
                        foreground=COLORS["text"],
                        font=("Segoe UI", 15, "bold"))
        style.configure("EmptyText.TLabel",
                        background=COLORS["surface"],
                        foreground=COLORS["muted"],
                        font=("Segoe UI", 10),
                        justify="center")
        style.configure("Dark.TEntry",
                        fieldbackground=COLORS["surface_alt"],
                        foreground=COLORS["text"],
                        background=COLORS["surface_alt"],
                        bordercolor=COLORS["border"],
                        lightcolor=COLORS["border"],
                        darkcolor=COLORS["border"],
                        insertcolor=COLORS["text"],
                        padding=(10, 8))
        style.map("Dark.TEntry",
                  bordercolor=[("focus", COLORS["accent"])],
                  lightcolor=[("focus", COLORS["accent"])],
                  fieldbackground=[
                      ("readonly", COLORS["surface_alt"]),
                      ("disabled", COLORS["surface"]),
                  ],
                  foreground=[
                      ("readonly", COLORS["text"]),
                      ("disabled", COLORS["muted"]),
                  ],
                  background=[
                      ("readonly", COLORS["surface_alt"]),
                      ("disabled", COLORS["surface"]),
                  ])
        style.configure(
            "Dark.TSpinbox",
            fieldbackground=COLORS["surface_alt"],
            foreground=COLORS["text"],
            background=COLORS["surface_alt"],
            bordercolor=COLORS["border"],
            lightcolor=COLORS["border"],
            darkcolor=COLORS["border"],
            arrowcolor=COLORS["muted"],
            insertcolor=COLORS["text"],
            padding=(6, 8),
        )
        style.map(
            "Dark.TSpinbox",
            bordercolor=[("focus", COLORS["accent"])],
            lightcolor=[("focus", COLORS["accent"])],
        )
        style.configure(
            "Dark.TCombobox",
            fieldbackground=COLORS["surface_alt"],
            foreground=COLORS["text"],
            background=COLORS["surface_alt"],
            bordercolor=COLORS["border"],
            lightcolor=COLORS["border"],
            darkcolor=COLORS["border"],
            arrowcolor=COLORS["muted"],
        )
        style.map(
            "Dark.TCombobox",
            fieldbackground=[
                ("readonly", COLORS["surface_alt"]),
                ("disabled", COLORS["surface"]),
            ],
            foreground=[
                ("readonly", COLORS["text"]),
                ("disabled", COLORS["muted"]),
            ],
            bordercolor=[("focus", COLORS["accent"])],
        )
        style.configure(
            "FieldNote.Vertical.TScrollbar",
            background=COLORS["surface_alt"],
            troughcolor=COLORS["window"],
            bordercolor=COLORS["border"],
            arrowcolor=COLORS["muted"],
            darkcolor=COLORS["surface_alt"],
            lightcolor=COLORS["surface_alt"],
            relief="flat",
            width=12,
        )
        style.configure(
            "TScrollbar",
            background=COLORS["surface_alt"],
            troughcolor=COLORS["window"],
            bordercolor=COLORS["border"],
            arrowcolor=COLORS["muted"],
            darkcolor=COLORS["surface_alt"],
            lightcolor=COLORS["surface_alt"],
            relief="flat",
            width=12,
        )
        style.map(
            "TScrollbar",
            background=[
                ("pressed", COLORS["accent_hover"]),
                ("active", COLORS["accent"]),
            ],
            arrowcolor=[("active", COLORS["text"])],
        )
        style.map(
            "FieldNote.Vertical.TScrollbar",
            background=[
                ("pressed", COLORS["accent_hover"]),
                ("active", COLORS["accent"]),
            ],
            arrowcolor=[("active", COLORS["text"])],
        )
        style.configure(
            "FieldNote.Horizontal.TScrollbar",
            background=COLORS["surface_alt"],
            troughcolor=COLORS["window"],
            bordercolor=COLORS["border"],
            arrowcolor=COLORS["muted"],
            darkcolor=COLORS["surface_alt"],
            lightcolor=COLORS["surface_alt"],
            relief="flat",
            width=12,
        )
        style.map(
            "FieldNote.Horizontal.TScrollbar",
            background=[
                ("pressed", COLORS["accent_hover"]),
                ("active", COLORS["accent"]),
            ],
            arrowcolor=[("active", COLORS["text"])],
        )

    def _darken_system_title_bar(self, window=None):
        if not hasattr(ctypes, "windll"):
            return
        window = window or self
        get_parent = ctypes.windll.user32.GetParent
        get_parent.argtypes = [ctypes.c_void_p]
        get_parent.restype = ctypes.c_void_p
        hwnd = get_parent(window.winfo_id())
        value = ctypes.c_int(1)
        set_window_attribute = ctypes.windll.dwmapi.DwmSetWindowAttribute
        set_window_attribute.argtypes = [
            ctypes.c_void_p,
            ctypes.c_uint,
            ctypes.c_void_p,
            ctypes.c_uint,
        ]
        for attribute in (20, 19):
            set_window_attribute(
                hwnd,
                attribute,
                ctypes.byref(value),
                ctypes.sizeof(value),
            )
        if self._transparent_window_icon is None:
            mask_size = 32 * 32 // 8
            and_mask = (ctypes.c_ubyte * mask_size)(*([0xFF] * mask_size))
            xor_mask = (ctypes.c_ubyte * mask_size)(*([0] * mask_size))
            create_icon = ctypes.windll.user32.CreateIcon
            create_icon.argtypes = [
                ctypes.c_void_p,
                ctypes.c_int,
                ctypes.c_int,
                ctypes.c_ubyte,
                ctypes.c_ubyte,
                ctypes.POINTER(ctypes.c_ubyte),
                ctypes.POINTER(ctypes.c_ubyte),
            ]
            create_icon.restype = ctypes.c_void_p
            self._transparent_window_icon = create_icon(
                None,
                32,
                32,
                1,
                1,
                and_mask,
                xor_mask,
            )
            if not self._transparent_window_icon:
                raise OSError("Не удалось создать прозрачный значок окна.")
        send_message = ctypes.windll.user32.SendMessageW
        send_message.argtypes = [
            ctypes.c_void_p,
            ctypes.c_uint,
            ctypes.c_size_t,
            ctypes.c_ssize_t,
        ]
        send_message.restype = ctypes.c_ssize_t
        send_message(
            hwnd,
            0x0080,
            1,
            self._transparent_window_icon,
        )
        send_message(
            hwnd,
            0x0080,
            0,
            self._transparent_window_icon,
        )

    def _close_application(self):
        self._closing = True
        self._flush_pending_field_saves()
        self._save_protocol_draft(force=True)
        icon_handle = self._transparent_window_icon
        self.destroy()
        if icon_handle:
            destroy_icon = ctypes.windll.user32.DestroyIcon
            destroy_icon.argtypes = [ctypes.c_void_p]
            destroy_icon.restype = ctypes.c_int
            destroy_icon(icon_handle)

    def _license_accepted(self):
        if LICENSE_ACCEPTANCE_PATH.is_file():
            return True
        return False

    @staticmethod
    def _save_license_acceptance():
        LICENSE_ACCEPTANCE_PATH.parent.mkdir(parents=True, exist_ok=True)
        temporary_path = LICENSE_ACCEPTANCE_PATH.with_name(
            LICENSE_ACCEPTANCE_PATH.name + ".tmp"
        )
        temporary_path.write_text("accepted", encoding="utf-8")
        temporary_path.replace(LICENSE_ACCEPTANCE_PATH)

    def _ensure_license_accepted(self):
        self.update_idletasks()
        self.deiconify()
        self.update()
        if self._license_accepted():
            self._build_layout()
            self.after_idle(self._restore_protocol_draft)
            return
        self._show_license_agreement()

    def _build_license_dialog_chrome(self, dialog, on_close):
        dialog.overrideredirect(True)
        dialog.configure(background=COLORS["border"])

        shell = tk.Frame(
            dialog,
            background=COLORS["border"],
            padx=1,
            pady=1,
        )
        shell.pack(fill="both", expand=True)
        title_bar = tk.Frame(
            shell,
            background=COLORS["sidebar"],
            height=40,
        )
        title_bar.pack(fill="x")
        title_bar.pack_propagate(False)
        title = tk.Label(
            title_bar,
            text="Лицензия MIT",
            background=COLORS["sidebar"],
            foreground=COLORS["sidebar_text"],
            font=("Segoe UI", 10, "bold"),
            anchor="w",
        )
        title.pack(side="left", fill="both", expand=True, padx=14)
        tk.Button(
            title_bar,
            text="×",
            command=on_close,
            background=COLORS["sidebar"],
            foreground=COLORS["sidebar_muted"],
            activebackground=COLORS["surface_alt"],
            activeforeground=COLORS["text"],
            borderwidth=0,
            relief="flat",
            font=("Segoe UI", 14),
            width=4,
            cursor="hand2",
        ).pack(side="right", fill="y")
        body = tk.Frame(shell, background=COLORS["window"])
        body.pack(fill="both", expand=True)

        drag_position = {}

        def start_move(event):
            drag_position["x"] = event.x_root - dialog.winfo_x()
            drag_position["y"] = event.y_root - dialog.winfo_y()

        def move_window(event):
            if drag_position:
                dialog.geometry(
                    f"+{event.x_root - drag_position['x']}"
                    f"+{event.y_root - drag_position['y']}"
                )

        for widget in (title_bar, title):
            widget.bind("<ButtonPress-1>", start_move)
            widget.bind("<B1-Motion>", move_window)
        return body

    def _show_license_agreement(self):
        dialog = tk.Toplevel(self)
        dialog.title("Лицензия MIT")
        dialog.overrideredirect(True)
        dialog.configure(background=COLORS["border"])
        window_width = 720
        window_height = 620
        x = max(0, (dialog.winfo_screenwidth() - window_width) // 2)
        y = max(0, (dialog.winfo_screenheight() - window_height) // 2)
        dialog.geometry(
            f"{window_width}x{window_height}+{x}+{y}"
        )
        dialog.minsize(620, 480)
        dialog.transient(self)
        dialog.grab_set()

        def close_license():
            dialog.destroy()
            self.destroy()

        dialog.protocol("WM_DELETE_WINDOW", close_license)
        content_parent = self._build_license_dialog_chrome(
            dialog,
            close_license,
        )
        dialog.state("normal")
        dialog.geometry(
            f"{window_width}x{window_height}+{x}+{y}"
        )
        dialog.update()
        dialog.update_idletasks()
        dialog.deiconify()
        dialog.lift()
        dialog.focus_force()
        dialog.attributes("-topmost", True)
        dialog.after(
            300,
            lambda: dialog.attributes("-topmost", False),
        )

        content = tk.Frame(content_parent, background=COLORS["window"])
        content.pack(fill="both", expand=True, padx=24, pady=20)
        content.columnconfigure(0, weight=1)
        content.rowconfigure(0, weight=0)

        heading = tk.Label(
            content,
            text="MIT LICENSE",
            background=COLORS["window"],
            foreground=COLORS["text"],
            font=("Segoe UI", 13, "bold"),
            anchor="w",
        )
        heading.grid(row=0, column=0, sticky="ew", pady=(0, 14))
        content.rowconfigure(1, weight=1)

        text_frame = tk.Frame(
            content,
            background=COLORS["surface"],
            highlightbackground=COLORS["border"],
            highlightthickness=1,
        )
        text_frame.grid(row=1, column=0, sticky="nsew")
        text_frame.columnconfigure(0, weight=1)
        text_frame.rowconfigure(0, weight=1)

        license_text = tk.Text(
            text_frame,
            background=COLORS["surface"],
            foreground=COLORS["text"],
            font=("Segoe UI", 10),
            relief="flat",
            borderwidth=0,
            padx=18,
            pady=16,
            wrap="word",
        )
        license_text.grid(row=0, column=0, sticky="nsew")
        license_text.insert("1.0", LICENSE_TEXT)
        license_text.configure(
            state="disabled",
            selectbackground=COLORS["accent"],
            selectforeground="#0B1220",
            cursor="arrow",
        )
        scrollbar = ttk.Scrollbar(
            text_frame,
            orient="vertical",
            command=license_text.yview,
            style="FieldNote.Vertical.TScrollbar",
        )
        scrollbar.grid(row=0, column=1, sticky="ns")
        license_text.configure(yscrollcommand=scrollbar.set)

        checkbox_var = tk.BooleanVar(value=False)
        checkbox = tk.Checkbutton(
            content,
            text="Я ознакомился и принимаю условия лицензии MIT",
            variable=checkbox_var,
            background=COLORS["window"],
            foreground=COLORS["text"],
            activebackground=COLORS["window"],
            activeforeground=COLORS["text"],
            selectcolor=COLORS["surface_alt"],
            disabledforeground=COLORS["muted"],
            font=("Segoe UI", 10),
            anchor="w",
            borderwidth=0,
            highlightthickness=0,
            cursor="hand2",
        )
        checkbox.grid(row=2, column=0, sticky="w", pady=(14, 10))

        actions = tk.Frame(content, background=COLORS["window"])
        actions.grid(row=3, column=0, sticky="e")
        acceptance_error = tk.Label(
            content,
            text="",
            background=COLORS["window"],
            foreground="#F87171",
            font=("Segoe UI", 9),
            anchor="w",
            justify="left",
            wraplength=660,
        )
        acceptance_error.grid(row=4, column=0, sticky="ew", pady=(8, 0))

        accept_button = tk.Button(
            actions,
            text="Принять",
            state="disabled",
            background=COLORS["accent"],
            foreground="#0B1220",
            activebackground=COLORS["accent_hover"],
            activeforeground="#0B1220",
            disabledforeground=COLORS["muted"],
            borderwidth=0,
            relief="flat",
            font=("Segoe UI", 9, "bold"),
            padx=18,
            pady=9,
            cursor="hand2",
        )
        accept_button.pack(side="left")

        def accept():
            if not checkbox_var.get():
                return
            try:
                self._save_license_acceptance()
            except OSError as error:
                acceptance_error.configure(
                    text=f"Не удалось сохранить согласие: {error}"
                )
                return
            dialog.destroy()
            self._build_layout()
            self.after_idle(self._restore_protocol_draft)

        accept_button.configure(command=accept)

        def decline():
            dialog.destroy()
            self.destroy()

        tk.Button(
            actions,
            text="Отклонить",
            command=decline,
            background=COLORS["surface_alt"],
            foreground=COLORS["text"],
            activebackground=COLORS["border"],
            activeforeground=COLORS["text"],
            borderwidth=0,
            relief="flat",
            font=("Segoe UI", 9),
            padx=18,
            pady=9,
            cursor="hand2",
        ).pack(side="left", padx=(10, 0))

        def toggle_accept(_event=None):
            accept_button.configure(
                state="normal" if checkbox_var.get() else "disabled"
            )

        checkbox.configure(command=toggle_accept)
        dialog.bind("<Return>", lambda _event: accept() if checkbox_var.get() else None)

    def _show_license_from_settings(self):
        dialog = tk.Toplevel(self)
        dialog.title("Лицензия MIT")
        dialog.overrideredirect(True)
        dialog.configure(background=COLORS["border"])
        dialog.geometry("720x620")
        dialog.minsize(620, 480)
        dialog.transient(self)
        content_parent = self._build_license_dialog_chrome(
            dialog,
            dialog.destroy,
        )
        content = tk.Frame(content_parent, background=COLORS["window"])
        content.pack(fill="both", expand=True, padx=24, pady=20)
        content.columnconfigure(0, weight=1)
        content.rowconfigure(0, weight=1)
        text_frame = tk.Frame(
            content,
            background=COLORS["surface"],
            highlightbackground=COLORS["border"],
            highlightthickness=1,
        )
        text_frame.grid(row=0, column=0, sticky="nsew")
        text_frame.columnconfigure(0, weight=1)
        text_frame.rowconfigure(0, weight=1)
        license_text = tk.Text(
            text_frame,
            background=COLORS["surface"],
            foreground=COLORS["text"],
            font=("Segoe UI", 10),
            relief="flat",
            borderwidth=0,
            padx=18,
            pady=16,
            wrap="word",
        )
        license_text.grid(row=0, column=0, sticky="nsew")
        license_text.insert("1.0", LICENSE_TEXT)
        license_text.configure(
            state="disabled",
            selectbackground=COLORS["accent"],
            selectforeground="#0B1220",
            cursor="arrow",
        )
        scrollbar = ttk.Scrollbar(
            text_frame,
            orient="vertical",
            command=license_text.yview,
            style="FieldNote.Vertical.TScrollbar",
        )
        scrollbar.grid(row=0, column=1, sticky="ns")
        license_text.configure(yscrollcommand=scrollbar.set)
        tk.Button(
            content,
            text="Закрыть",
            command=dialog.destroy,
            background=COLORS["surface_alt"],
            foreground=COLORS["text"],
            activebackground=COLORS["border"],
            activeforeground=COLORS["text"],
            borderwidth=0,
            relief="flat",
            font=("Segoe UI", 9),
            padx=18,
            pady=9,
            cursor="hand2",
        ).grid(row=1, column=0, sticky="e", pady=(14, 0))
        dialog.update_idletasks()
        x = self.winfo_rootx() + (
            self.winfo_width() - dialog.winfo_width()
        ) // 2
        y = self.winfo_rooty() + (
            self.winfo_height() - dialog.winfo_height()
        ) // 2
        dialog.geometry(f"+{max(0, x)}+{max(0, y)}")
        dialog.lift()
        dialog.focus_force()
        dialog.grab_set()
        dialog.attributes("-topmost", True)
        dialog.after(
            300,
            lambda: (
                dialog.attributes("-topmost", False)
                if dialog.winfo_exists()
                else None
            ),
        )

    def _is_protocol_draft_widget(self, widget):
        if not isinstance(widget, (tk.Misc, str)):
            return False
        try:
            current = widget
            while current is not None and current is not self:
                if current in (
                    self.protocol_step_one,
                    self.protocol_step_basis_tasks,
                    self.protocol_step_two,
                    self.protocol_step_appendix,
                    self.protocol_step_three,
                    self.protocol_step_preview,
                ):
                    return True
                current = getattr(current, "master", None)
        except (tk.TclError, KeyError, AttributeError):
            return False
        return False

    def _on_protocol_draft_activity(self, event):
        if self._is_protocol_draft_widget(event.widget):
            self._schedule_protocol_draft_save()

    def _schedule_protocol_draft_save(self):
        if (
            self._protocol_draft_restoring
            or self._protocol_draft_suppressed
            or self.protocol_current_id is not None
        ):
            return
        if self._protocol_draft_save_after is not None:
            self.after_cancel(self._protocol_draft_save_after)
        self._protocol_draft_save_after = self.after(
            350,
            self._save_protocol_draft,
        )

    def _protocol_draft_has_data(self, draft):
        general = draft.get("general", {})
        task_has_data = lambda task: any(
            value
            for key, value in task.items()
            if key not in ("index", "all_contractors", "next_meeting")
        )
        return any(
            (
                general.get("protocol_number"),
                general.get("protocol_date"),
                general.get("next_meeting_date"),
                general.get("previous_number"),
                general.get("previous_date"),
                draft.get("basis_snapshot"),
                any(task_has_data(task) for task in draft.get("basis_tasks", [])),
                any(
                    task_has_data(task)
                    for task in draft.get("current_tasks", [])
                ),
                any(
                    task_has_data(task)
                    for task in draft.get("appendix_tasks", [])
                ),
                draft.get("absent_organizations"),
                draft.get("current_snapshot"),
            )
        )

    def _serialize_protocol_draft(self):
        basis_tasks = []
        for row_data in self.protocol_basis_task_row_data:
            if self.protocol_basis_task_manual_mode:
                basis_tasks.append(
                    self._serialize_protocol_manual_basis_task(row_data)
                )
            else:
                task = dict(row_data["task"])
                task["_entry_status"] = row_data["status_var"].get()
                task["_entry_new_due_date"] = self._get_protocol_date_value(
                    row_data["new_due_date_entry"]
                )
                task["_entry_next_meeting"] = (
                    row_data["next_meeting_var"].get()
                )
                basis_tasks.append(task)

        current_tasks = []
        for row_data in self.protocol_rows:
            current_tasks.append(
                {
                    "content": self._get_widget_value(
                        row_data["content_entry"]
                    ),
                    "organization": row_data["organization_var"].get(),
                    "responsible": row_data["responsible_var"].get(),
                    "due_date": self._get_protocol_date_value(
                        row_data["due_date_entry"]
                    ),
                    "contract": row_data["contract_var"].get(),
                    "next_meeting": row_data["next_meeting_var"].get(),
                }
            )

        appendix_tasks = []
        for row_data in self.protocol_appendix_rows:
            appendix_tasks.append(
                {
                    "content": self._get_widget_value(
                        row_data["content_entry"]
                    ),
                    "all_contractors": (
                        row_data["all_contractors_var"].get()
                    ),
                    "selected_contractors": sorted(
                        row_data["selected_contractors"]
                    ),
                    "responsible_by_contractor": dict(
                        row_data["responsible_by_contractor"]
                    ),
                }
            )

        return {
            "version": 1,
            "step": self._protocol_current_step,
            "general": {
                "protocol_number": self.protocol_number_entry.get(),
                "protocol_date": self._get_protocol_date_value(
                    self.protocol_date_entry
                ),
                "next_meeting_date": self._get_protocol_date_value(
                    self.next_meeting_date_entry
                ),
                "meeting_hour": self.meeting_hour_var.get(),
                "meeting_minute": self.meeting_minute_var.get(),
                "today": self.protocol_today_var.get(),
                "manual_basis": self.protocol_manual_basis_var.get(),
                "previous_number": self.protocol_previous_number_entry.get(),
                "previous_date": self._get_protocol_date_value(
                    self.protocol_previous_date_entry
                ),
                "task_sort": self.protocol_task_sort_var.get(),
            },
            "basis_id": self.protocol_basis_id,
            "basis_snapshot": self.protocol_basis_snapshot,
            "basis_number": self.protocol_basis_number,
            "basis_date": self.protocol_basis_date,
            "basis_manual_mode": self.protocol_basis_task_manual_mode,
            "basis_tasks": basis_tasks,
            "current_tasks": current_tasks,
            "appendix_tasks": appendix_tasks,
            "absent_organizations": sorted(
                self.protocol_absent_organizations
            ),
            "current_snapshot": (
                self.protocol_current_snapshot
                if self.protocol_current_id is None
                else None
            ),
        }

    def _save_protocol_draft(self, force=False):
        if self._protocol_draft_save_after is not None:
            self.after_cancel(self._protocol_draft_save_after)
            self._protocol_draft_save_after = None
        if (
            self._protocol_draft_restoring
            or self._protocol_draft_suppressed
            or self.protocol_current_id is not None
        ):
            return
        draft = self._serialize_protocol_draft()
        if not self._protocol_draft_has_data(draft):
            if PROTOCOL_DRAFT_PATH.exists():
                try:
                    PROTOCOL_DRAFT_PATH.unlink()
                except OSError as error:
                    messagebox.showerror(
                        "Не удалось удалить черновик протокола",
                        str(error),
                        parent=self,
                    )
            return
        temporary_path = PROTOCOL_DRAFT_PATH.with_name(
            PROTOCOL_DRAFT_PATH.name + ".tmp"
        )
        try:
            temporary_path.write_text(
                json.dumps(draft, ensure_ascii=False, separators=(",", ":")),
                encoding="utf-8",
            )
            temporary_path.replace(PROTOCOL_DRAFT_PATH)
            self._protocol_draft_error_reported = False
        except (OSError, TypeError, ValueError) as error:
            if force or not self._protocol_draft_error_reported:
                messagebox.showerror(
                    "Не удалось сохранить черновик протокола",
                    str(error),
                    parent=self,
                )
                self._protocol_draft_error_reported = True

    def _restore_protocol_draft(self):
        try:
            draft_text = PROTOCOL_DRAFT_PATH.read_text(encoding="utf-8")
        except FileNotFoundError:
            return
        except OSError as error:
            messagebox.showerror(
                "Не удалось прочитать черновик протокола",
                str(error),
                parent=self,
            )
            return
        try:
            draft = json.loads(draft_text)
        except (TypeError, ValueError) as error:
            messagebox.showerror(
                "Не удалось восстановить черновик протокола",
                str(error),
                parent=self,
            )
            return
        if (
            not isinstance(draft, dict)
            or draft.get("version") != 1
            or not isinstance(draft.get("general"), dict)
        ):
            messagebox.showerror(
                "Не удалось восстановить черновик протокола",
                "Файл черновика имеет неверный формат.",
                parent=self,
            )
            return

        self._protocol_draft_restoring = True
        self._protocol_draft_suppressed = True
        try:
            self._clear_protocol_form(clear_draft=False)
            general = draft["general"]
            self.protocol_number_entry.configure(state="normal")
            self.protocol_number_entry.delete(0, tk.END)
            self.protocol_number_entry.insert(
                0,
                str(general.get("protocol_number") or ""),
            )
            self._restore_protocol_date_entry(
                self.protocol_date_entry,
                general.get("protocol_date"),
            )
            self._restore_protocol_date_entry(
                self.next_meeting_date_entry,
                general.get("next_meeting_date"),
            )
            self.meeting_hour_var.set(
                str(general.get("meeting_hour") or "09")
            )
            self.meeting_minute_var.set(
                str(general.get("meeting_minute") or "00")
            )
            self.protocol_today_var.set(bool(general.get("today")))
            self.protocol_manual_basis_var.set(
                bool(general.get("manual_basis"))
            )
            self.protocol_previous_number_entry.delete(0, tk.END)
            self.protocol_previous_number_entry.insert(
                0,
                str(general.get("previous_number") or ""),
            )
            self._restore_protocol_date_entry(
                self.protocol_previous_date_entry,
                general.get("previous_date"),
            )
            if general.get("manual_basis"):
                self.protocol_manual_basis_fields.grid()
                self.protocol_task_sort_frame.pack(side="right")
            else:
                self.protocol_manual_basis_fields.grid_remove()

            self.protocol_basis_id = draft.get("basis_id")
            basis_snapshot = draft.get("basis_snapshot")
            self.protocol_basis_snapshot = (
                basis_snapshot if isinstance(basis_snapshot, dict) else None
            )
            self.protocol_basis_number = str(
                draft.get("basis_number") or ""
            )
            self.protocol_basis_date = str(draft.get("basis_date") or "")
            self.protocol_basis_task_manual_mode = bool(
                draft.get("basis_manual_mode")
            )
            if self.protocol_basis_id is not None:
                self.protocol_number_entry.configure(state="readonly")
            if self.protocol_basis_snapshot is not None:
                self.protocol_basis_label.configure(
                    text=self._protocol_display_name(
                        self.protocol_basis_number,
                        self.protocol_basis_date,
                    )
                )
                self.protocol_task_sort_var.set(
                    str(
                        general.get("task_sort")
                        or "По алфавитному порядку"
                    )
                )
                self.protocol_task_sort_frame.pack(side="right")
            else:
                self.protocol_basis_label.configure(text="")
                self.protocol_task_sort_frame.pack_forget()

            basis_tasks = draft.get("basis_tasks", [])
            if isinstance(basis_tasks, list):
                self._render_protocol_basis_tasks(
                    tasks=basis_tasks,
                    manual_mode=self.protocol_basis_task_manual_mode,
                )

            current_tasks = draft.get("current_tasks", [])
            for row_data in self.protocol_rows:
                row_data["frame"].destroy()
            self.protocol_rows.clear()
            if isinstance(current_tasks, list):
                for task in current_tasks:
                    if not isinstance(task, dict):
                        continue
                    self._add_protocol_row()
                    row_data = self.protocol_rows[-1]
                    row_data["content_entry"].insert(
                        "1.0",
                        str(task.get("content") or ""),
                    )
                    row_data["organization_var"].set(
                        str(task.get("organization") or "")
                    )
                    self._protocol_organization_changed(
                        row_data,
                        preserve_selection=True,
                    )
                    row_data["responsible_var"].set(
                        str(task.get("responsible") or "")
                    )
                    row_data["contract_var"].set(
                        str(task.get("contract") or "")
                    )
                    self._restore_protocol_date_entry(
                        row_data["due_date_entry"],
                        task.get("due_date"),
                    )
                    row_data["next_meeting_var"].set(
                        bool(task.get("next_meeting"))
                    )
            if not self.protocol_rows:
                self._add_protocol_row()

            appendix_tasks = draft.get("appendix_tasks", [])
            for row_data in self.protocol_appendix_rows:
                row_data["frame"].destroy()
            self.protocol_appendix_rows.clear()
            if isinstance(appendix_tasks, list):
                for task in appendix_tasks:
                    if not isinstance(task, dict):
                        continue
                    self._add_protocol_appendix_row()
                    row_data = self.protocol_appendix_rows[-1]
                    row_data["content_entry"].insert(
                        "1.0",
                        str(task.get("content") or ""),
                    )
                    row_data["all_contractors_var"].set(
                        bool(task.get("all_contractors"))
                    )
                    selected = task.get("selected_contractors", [])
                    row_data["selected_contractors"] = (
                        set(selected)
                        if isinstance(selected, list)
                        else set()
                    )
                    responsible = task.get(
                        "responsible_by_contractor",
                        {},
                    )
                    row_data["responsible_by_contractor"] = (
                        {
                            str(name): str(value)
                            for name, value in responsible.items()
                        }
                        if isinstance(responsible, dict)
                        else {}
                    )
                    self._update_protocol_appendix_contractor_label(
                        row_data
                    )
            if not self.protocol_appendix_rows:
                self._add_protocol_appendix_row()

            absent = draft.get("absent_organizations", [])
            self.protocol_absent_organizations = (
                set(absent) if isinstance(absent, list) else set()
            )
            self._render_protocol_attendance()

            current_snapshot = draft.get("current_snapshot")
            if isinstance(current_snapshot, dict):
                self.protocol_current_snapshot = current_snapshot
                self._render_protocol_snapshot(current_snapshot)
            else:
                self.protocol_current_snapshot = None

            step = str(draft.get("step") or "general")
            if step == "preview" and self.protocol_current_snapshot:
                self._show_protocol_preview_page(is_saved=False)
            else:
                self._show_protocol_step(step)
        finally:
            self._protocol_draft_restoring = False
            self._protocol_draft_suppressed = False

    @staticmethod
    def _restore_protocol_date_entry(entry, value):
        entry.delete(0, tk.END)
        if value:
            entry.insert(0, str(value).replace(".", "/"))
            entry.configure(foreground=COLORS["text"])
        else:
            FieldNoteApp._restore_protocol_date_placeholder(entry)

    def _init_database(self):
        with sqlite3.connect(DB_PATH) as connection:
            connection.execute(
                """
                CREATE TABLE IF NOT EXISTS object_settings (
                    key TEXT PRIMARY KEY,
                    value TEXT NOT NULL
                )
                """
            )
            connection.execute(
                """
                CREATE TABLE IF NOT EXISTS responsible_persons (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    position TEXT NOT NULL,
                    organization TEXT NOT NULL,
                    full_name TEXT NOT NULL,
                    sort_order INTEGER NOT NULL
                )
                """
            )
            connection.execute(
                """
                CREATE TABLE IF NOT EXISTS contractors (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    inn TEXT NOT NULL,
                    organization_name TEXT NOT NULL,
                    director_position TEXT NOT NULL,
                    director_full_name TEXT NOT NULL,
                    director_basis TEXT NOT NULL DEFAULT '',
                    email TEXT NOT NULL,
                    contract_number TEXT NOT NULL,
                    contract_date TEXT NOT NULL,
                    contract_subject TEXT NOT NULL,
                    legal_address TEXT NOT NULL,
                    sort_order INTEGER NOT NULL,
                    last_lookup_inn TEXT NOT NULL,
                    updated_at TEXT NOT NULL
                )
                """
            )
            contractor_columns = {
                row[1]
                for row in connection.execute(
                    "PRAGMA table_info(contractors)"
                )
            }
            if "director_basis" not in contractor_columns:
                connection.execute(
                    """
                    ALTER TABLE contractors
                    ADD COLUMN director_basis TEXT NOT NULL DEFAULT ''
                    """
                )
            if "is_our_organization" not in contractor_columns:
                connection.execute(
                    """
                    ALTER TABLE contractors
                    ADD COLUMN is_our_organization INTEGER NOT NULL DEFAULT 0
                    """
                )
            connection.execute(
                """
                CREATE TABLE IF NOT EXISTS contractor_responsible_persons (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    contractor_id INTEGER NOT NULL,
                    position TEXT NOT NULL DEFAULT '',
                    full_name TEXT NOT NULL,
                    authority_document TEXT NOT NULL,
                    email TEXT NOT NULL DEFAULT '',
                    sort_order INTEGER NOT NULL
                )
                """
            )
            responsible_person_columns = {
                row[1]
                for row in connection.execute(
                    "PRAGMA table_info(contractor_responsible_persons)"
                )
            }
            if "position" not in responsible_person_columns:
                connection.execute(
                    """
                    ALTER TABLE contractor_responsible_persons
                    ADD COLUMN position TEXT NOT NULL DEFAULT ''
                    """
                )
            if "email" not in responsible_person_columns:
                connection.execute(
                    """
                    ALTER TABLE contractor_responsible_persons
                    ADD COLUMN email TEXT NOT NULL DEFAULT ''
                    """
                )
            connection.execute(
                """
                CREATE TABLE IF NOT EXISTS contractor_contracts (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    contractor_id INTEGER NOT NULL,
                    contract_number TEXT NOT NULL,
                    contract_date TEXT NOT NULL,
                    contract_subject TEXT NOT NULL,
                    sort_order INTEGER NOT NULL
                )
                """
            )
            connection.execute(
                """
                CREATE TABLE IF NOT EXISTS protocols (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    protocol_number TEXT NOT NULL,
                    protocol_date TEXT NOT NULL,
                    snapshot_json TEXT NOT NULL,
                    created_at TEXT NOT NULL
                )
                """
            )

    def _load_setting(self, key):
        with sqlite3.connect(DB_PATH) as connection:
            row = connection.execute(
                "SELECT value FROM object_settings WHERE key = ?",
                (key,),
            ).fetchone()
        return row[0] if row else ""

    def _save_setting(self, key, value):
        with sqlite3.connect(DB_PATH) as connection:
            connection.execute(
                """
                INSERT INTO object_settings (key, value) VALUES (?, ?)
                ON CONFLICT(key) DO UPDATE SET value = excluded.value
                """,
                (key, value),
            )

    def _build_layout(self):
        self.columnconfigure(1, weight=1)
        self.rowconfigure(0, weight=1)

        sidebar = ttk.Frame(self, style="Sidebar.TFrame", width=248)
        sidebar.grid(row=0, column=0, sticky="ns")
        sidebar.grid_propagate(False)

        brand = ttk.Frame(sidebar, style="Sidebar.TFrame")
        brand.pack(fill="x", padx=24, pady=(28, 36))
        ttk.Label(
            brand,
            text="Sablin's FieldNote",
            style="Brand.TLabel",
        ).pack(anchor="w")
        tk.Frame(sidebar, height=1, bg=COLORS["border"]).pack(fill="x", padx=20)

        nav = ttk.Frame(sidebar, style="Sidebar.TFrame")
        nav.pack(fill="x", padx=12, pady=18)
        self.empty_page_nav_buttons = {}
        for page_name, label in (
            ("create_protocol", "Создать протокол"),
            ("protocol_database", "База протоколов"),
            ("analytics", "Аналитика"),
            ("claims", "Претензии"),
        ):
            button = tk.Button(
                nav,
                text=label,
                command=lambda name=page_name: self._show_page(name),
                background=COLORS["sidebar"],
                foreground=COLORS["sidebar_muted"],
                activebackground=COLORS["sidebar"],
                activeforeground=COLORS["sidebar_text"],
                anchor="w",
                relief="flat",
                borderwidth=0,
                padx=12,
                pady=11,
                font=("Segoe UI", 10),
                cursor="hand2",
            )
            button.pack(fill="x", pady=(0, 4))
            self.empty_page_nav_buttons[page_name] = button

        self.reference_nav_button = tk.Button(
            nav,
            text="Справочник",
            command=lambda: self._show_page("reference"),
            background="#2A3857",
            foreground="#FFFFFF",
            activebackground="#2A3857",
            activeforeground="#FFFFFF",
            anchor="w",
            relief="flat",
            borderwidth=0,
            padx=12,
            pady=11,
            font=("Segoe UI", 10, "bold"),
            cursor="hand2",
        )
        self.reference_nav_button.pack(fill="x")
        self.settings_nav_button = tk.Button(
            nav,
            text="Настройки",
            command=lambda: self._show_page("settings"),
            background=COLORS["sidebar"],
            foreground=COLORS["sidebar_muted"],
            activebackground=COLORS["sidebar"],
            activeforeground=COLORS["sidebar_text"],
            anchor="w",
            relief="flat",
            borderwidth=0,
            padx=12,
            pady=11,
            font=("Segoe UI", 10),
            cursor="hand2",
        )
        self.settings_nav_button.pack(fill="x", pady=(4, 0))
        self.navigation_buttons = {
            **self.empty_page_nav_buttons,
            "reference": self.reference_nav_button,
            "settings": self.settings_nav_button,
        }
        tk.Label(
            sidebar,
            text=f"Версия {APP_VERSION}",
            background=COLORS["sidebar"],
            foreground=COLORS["sidebar_muted"],
            font=("Segoe UI", 9),
            anchor="w",
        ).pack(side="bottom", fill="x", padx=24, pady=(0, 20))

        main = ttk.Frame(self, style="App.TFrame")
        main.grid(row=0, column=1, sticky="nsew")
        main.columnconfigure(0, weight=1)
        main.rowconfigure(2, weight=1)

        header = ttk.Frame(main, style="App.TFrame")
        self.reference_header = header
        header.grid(row=0, column=0, sticky="ew", padx=32, pady=(26, 18))
        ttk.Label(header, text="Справочник", style="PageTitle.TLabel").pack(anchor="w")
        ttk.Label(
            header,
            text="Базовые данные для подготовки протоколов",
            style="PageSubtitle.TLabel",
        ).pack(anchor="w", pady=(4, 0))

        tabs = ttk.Frame(main, style="App.TFrame")
        self.reference_tabs = tabs
        tabs.grid(row=1, column=0, sticky="ew", padx=32)

        self.object_tab = tk.Frame(tabs, background=COLORS["window"])
        self.contractors_tab = tk.Frame(tabs, background=COLORS["window"])
        self.object_tab.pack(side="left")
        self.contractors_tab.pack(side="left", padx=(24, 0))

        self.object_tab_label = tk.Label(
            self.object_tab,
            text="Общие данные по объекту",
            background=COLORS["window"],
            foreground=COLORS["accent"],
            font=("Segoe UI", 10, "bold"),
            padx=4,
            pady=9,
            cursor="hand2",
        )
        self.object_tab_label.pack(side="left")
        self.object_tab_underline = tk.Frame(
            self.object_tab,
            height=3,
            background=COLORS["accent"],
        )
        self.object_tab_underline.pack(fill="x")

        self.contractors_tab_label = tk.Label(
            self.contractors_tab,
            text="Список подрядчиков",
            background=COLORS["window"],
            foreground=COLORS["muted"],
            font=("Segoe UI", 10, "bold"),
            padx=4,
            pady=9,
            cursor="hand2",
        )
        self.contractors_tab_label.pack(side="left")
        self.contractors_tab_underline = tk.Frame(
            self.contractors_tab,
            height=3,
            background=COLORS["window"],
        )
        self.contractors_tab_underline.pack(fill="x")

        content = ttk.Frame(main, style="App.TFrame")
        self.reference_content = content
        content.grid(row=2, column=0, sticky="nsew", padx=32, pady=(14, 32))

        card = tk.Frame(
            content,
            background=COLORS["surface"],
            highlightbackground=COLORS["border"],
            highlightthickness=1,
        )
        card.pack(fill="both", expand=True)
        card.columnconfigure(0, weight=1)
        card.rowconfigure(0, weight=1)

        self.object_page = ttk.Frame(card, style="Surface.TFrame")
        self.contractors_page = ttk.Frame(card, style="Surface.TFrame")

        self._build_object_page()
        self._build_contractors_page()
        self._build_settings_page(main)
        protocol_analytics_page = self._build_protocol_analytics_page(main)
        self.empty_pages = {
            "create_protocol": self._build_protocol_page(
                main,
            ),
            "protocol_database": self._build_protocol_database_page(main),
            "protocol_analytics": protocol_analytics_page,
            "analytics": protocol_analytics_page,
            "claims": self._build_claims_page(main),
        }

        self.object_tab_label.bind("<Button-1>", lambda _event: self._show_tab("object"))
        self.object_tab.bind("<Button-1>", lambda _event: self._show_tab("object"))
        self.contractors_tab_label.bind("<Button-1>", lambda _event: self._show_tab("contractors"))
        self.contractors_tab.bind("<Button-1>", lambda _event: self._show_tab("contractors"))
        self._show_page("create_protocol")
        self._show_tab("object")

    def _show_app_message(
        self,
        title,
        message,
        kind,
        yes_text="Да",
        no_text="Нет",
        warning_key=None,
    ):
        if self._active_message_dialog is not None:
            return False
        warning_identity = (kind, title, message, warning_key)
        if (
            kind == "warning"
            and warning_identity in self._dismissed_warning_keys
        ):
            return False

        dialog = tk.Toplevel(self)
        self._active_message_dialog = dialog
        dialog.title(title)
        dialog.configure(background=COLORS["window"])
        dialog.resizable(False, False)
        dialog.transient(self)
        confirmed = False

        accent = {
            "info": COLORS["accent"],
            "warning": "#FBBF24",
            "error": "#F87171",
            "confirmation": "#FBBF24",
        }[kind]
        content = tk.Frame(
            dialog,
            background=COLORS["surface"],
            highlightbackground=COLORS["border"],
            highlightthickness=1,
            padx=22,
            pady=20,
        )
        content.pack(fill="both", expand=True, padx=1, pady=1)
        tk.Label(
            content,
            text=title,
            background=COLORS["surface"],
            foreground=accent,
            font=("Segoe UI", 11, "bold"),
            anchor="w",
            justify="left",
            wraplength=480,
        ).pack(fill="x")
        if message:
            tk.Label(
                content,
                text=message,
                background=COLORS["surface"],
                foreground=COLORS["text"],
                font=("Segoe UI", 10),
                anchor="w",
                justify="left",
                wraplength=480,
            ).pack(fill="x", pady=(10, 18))
        if kind == "confirmation":
            def close_confirmation(result):
                nonlocal confirmed
                confirmed = result
                dialog.destroy()

            is_delete_confirmation = yes_text == "Удалить"
            actions = tk.Frame(content, background=COLORS["surface"])
            actions.pack(anchor="e")
            tk.Button(
                actions,
                text=no_text,
                command=lambda: close_confirmation(False),
                background=COLORS["surface_alt"],
                foreground=COLORS["text"],
                activebackground=COLORS["border"],
                activeforeground=COLORS["text"],
                borderwidth=0,
                relief="flat",
                font=("Segoe UI", 9),
                padx=18,
                pady=8,
                cursor="hand2",
            ).pack(side="left", padx=(0, 8))
            tk.Button(
                actions,
                text=yes_text,
                command=lambda: close_confirmation(True),
                background=(
                    COLORS["surface_alt"]
                    if is_delete_confirmation
                    else COLORS["accent"]
                ),
                foreground=(
                    "#FCA5A5" if is_delete_confirmation else "#0B1220"
                ),
                activebackground=(
                    COLORS["border"]
                    if is_delete_confirmation
                    else COLORS["accent_hover"]
                ),
                activeforeground=(
                    "#FECACA" if is_delete_confirmation else "#0B1220"
                ),
                borderwidth=0,
                relief="flat",
                font=(
                    ("Segoe UI", 9)
                    if is_delete_confirmation
                    else ("Segoe UI", 9, "bold")
                ),
                padx=8 if is_delete_confirmation else 18,
                pady=5 if is_delete_confirmation else 8,
                cursor="hand2",
            ).pack(side="left")
        else:
            tk.Button(
                content,
                text="Понятно",
                command=dialog.destroy,
                background=COLORS["accent"],
                foreground="#0B1220",
                activebackground=COLORS["accent_hover"],
                activeforeground="#0B1220",
                borderwidth=0,
                relief="flat",
                font=("Segoe UI", 9, "bold"),
                padx=18,
                pady=8,
                cursor="hand2",
            ).pack(anchor="e")
        dialog.bind("<Return>", lambda _event: dialog.destroy())
        dialog.bind("<Escape>", lambda _event: dialog.destroy())
        dialog.protocol("WM_DELETE_WINDOW", dialog.destroy)
        dialog.update_idletasks()
        x = self.winfo_rootx() + (self.winfo_width() - dialog.winfo_reqwidth()) // 2
        y = self.winfo_rooty() + (self.winfo_height() - dialog.winfo_reqheight()) // 2
        dialog.geometry(f"+{max(0, x)}+{max(0, y)}")
        self._darken_system_title_bar(dialog)
        dialog.grab_set()
        dialog.focus_set()
        try:
            self.wait_window(dialog)
            return confirmed
        finally:
            if self._active_message_dialog is dialog:
                self._active_message_dialog = None
            if kind == "warning":
                self._dismissed_warning_keys.add(warning_identity)

    @staticmethod
    def _widget_is_within(widget, parent):
        while widget is not None:
            if widget == parent:
                return True
            widget = getattr(widget, "master", None)
        return False

    def _close_date_picker_on_outside_click(self, event):
        popup = getattr(self, "_date_picker_popup", None)
        if not popup or not popup.winfo_exists():
            return
        def close_if_outside():
            if getattr(self, "_date_picker_popup", None) is not popup:
                return
            clicked_in_popup = self._widget_is_within(event.widget, popup)
            if clicked_in_popup:
                return
            popup.destroy()
            self._date_picker_popup = None
            self._date_picker_entry = None

        self.after_idle(close_if_outside)

    def _build_empty_page(self, parent, title):
        page = ttk.Frame(parent, style="App.TFrame")
        page.grid(
            row=0,
            column=0,
            rowspan=3,
            sticky="nsew",
        )
        page.columnconfigure(0, weight=1)
        page.rowconfigure(1, weight=1)

        header = ttk.Frame(page, style="App.TFrame")
        header.grid(row=0, column=0, sticky="ew", padx=32, pady=(26, 18))
        ttk.Label(
            header,
            text=title,
            style="PageTitle.TLabel",
        ).pack(anchor="w")
        content = tk.Frame(
            page,
            background=COLORS["surface"],
            highlightbackground=COLORS["border"],
            highlightthickness=1,
        )
        content.grid(
            row=1,
            column=0,
            sticky="nsew",
            padx=32,
            pady=(14, 32),
        )
        page.grid_remove()
        return page

    def _build_claims_page(self, parent):
        page = ttk.Frame(parent, style="App.TFrame")
        page.grid(
            row=0,
            column=0,
            rowspan=3,
            sticky="nsew",
        )
        page.columnconfigure(0, weight=1)
        page.rowconfigure(1, weight=1)

        header = ttk.Frame(page, style="App.TFrame")
        header.grid(row=0, column=0, sticky="ew", padx=32, pady=(26, 18))
        ttk.Label(
            header,
            text="Претензии",
            style="PageTitle.TLabel",
        ).pack(anchor="w")
        ttk.Label(
            header,
            text=(
                "Подготовьте претензию одному подрядчику или всем "
                "подрядчикам по выбранным протоколам."
            ),
            style="PageSubtitle.TLabel",
        ).pack(anchor="w", pady=(4, 0))

        content = tk.Frame(
            page,
            background=COLORS["surface"],
            highlightbackground=COLORS["border"],
            highlightthickness=1,
        )
        content.grid(
            row=1,
            column=0,
            sticky="nsew",
            padx=32,
            pady=(14, 32),
        )
        content.columnconfigure(0, weight=1)
        content.rowconfigure(0, weight=1)

        form = ttk.Frame(content, style="Surface.TFrame", padding=20)
        form.grid(row=0, column=0, sticky="nsew")
        form.columnconfigure(1, weight=1)
        ttk.Label(
            form,
            text="Режим",
            style="Section.TLabel",
        ).grid(row=0, column=0, sticky="w", padx=(0, 12), pady=(0, 8))
        mode_frame = ttk.Frame(form, style="Surface.TFrame")
        mode_frame.grid(row=0, column=1, sticky="w", pady=(0, 8))
        self.claim_mode_var = tk.StringVar(value="contractor")
        for column, (value, text) in enumerate(
            (
                ("contractor", "По подрядчику"),
                ("protocols", "По протоколам — все подрядчики"),
            )
        ):
            tk.Radiobutton(
                mode_frame,
                text=text,
                variable=self.claim_mode_var,
                value=value,
                command=self._on_claim_mode_changed,
                background=COLORS["surface"],
                foreground=COLORS["text"],
                activebackground=COLORS["surface"],
                activeforeground=COLORS["text"],
                selectcolor=COLORS["surface_alt"],
                font=("Segoe UI", 9),
                anchor="w",
            ).grid(row=0, column=column, sticky="w", padx=(0, 18))

        self.claim_contractor_label = ttk.Label(
            form,
            text="Подрядчик",
            style="Section.TLabel",
        )
        self.claim_contractor_label.grid(
            row=1,
            column=0,
            sticky="w",
            padx=(0, 12),
            pady=(0, 8),
        )
        self.claim_contractor_combo = ttk.Combobox(
            form,
            style="Dark.TCombobox",
        )
        self.claim_contractor_combo.grid(
            row=1,
            column=1,
            sticky="ew",
            pady=(0, 8),
        )
        self.claim_contractor_combo.bind(
            "<<ComboboxSelected>>",
            self._on_claim_contractor_selected,
        )
        self.claim_contractor_options = ()
        self._bind_protocol_combobox_search(
            self.claim_contractor_combo,
            lambda: self.claim_contractor_options,
        )
        self.claim_contractor_combo.bind(
            "<KeyRelease>",
            self._on_claim_contractor_typed,
            add="+",
        )

        self.claim_contract_label = ttk.Label(
            form,
            text="Договоры подрядчика",
            style="Section.TLabel",
        )
        self.claim_contract_frame = ttk.Frame(
            form,
            style="Surface.TFrame",
        )
        self.claim_contract_vars = []
        self.claim_contract_contractor = ""
        self.claim_contract_label.grid(
            row=2,
            column=0,
            sticky="nw",
            padx=(0, 12),
            pady=(8, 8),
        )
        self.claim_contract_frame.grid(
            row=2,
            column=1,
            sticky="ew",
            pady=(8, 8),
        )
        self.claim_contract_label.grid_remove()
        self.claim_contract_frame.grid_remove()

        ttk.Label(
            form,
            text="Протоколы (Ctrl/Shift — несколько)",
            style="Section.TLabel",
        ).grid(row=3, column=0, sticky="nw", padx=(0, 12), pady=(8, 8))
        protocol_list_frame = ttk.Frame(form, style="Surface.TFrame")
        protocol_list_frame.grid(
            row=3,
            column=1,
            sticky="nsew",
            pady=(8, 8),
        )
        form.rowconfigure(3, weight=1)
        self.claim_protocol_list = tk.Listbox(
            protocol_list_frame,
            selectmode=tk.EXTENDED,
            exportselection=False,
            height=8,
            background=COLORS["surface_alt"],
            foreground=COLORS["text"],
            selectbackground=COLORS["accent"],
            selectforeground="#0B1220",
            relief="flat",
            borderwidth=0,
            font=("Segoe UI", 9),
        )
        self.claim_protocol_list.pack(side="left", fill="both", expand=True)
        protocol_scrollbar = ttk.Scrollbar(
            protocol_list_frame,
            orient="vertical",
            command=self.claim_protocol_list.yview,
            style="FieldNote.Vertical.TScrollbar",
        )
        protocol_scrollbar.pack(side="right", fill="y")
        self.claim_protocol_list.configure(
            yscrollcommand=protocol_scrollbar.set,
        )

        reason_frame = ttk.Frame(form, style="Surface.TFrame")
        reason_frame.grid(row=4, column=1, sticky="w", pady=(8, 4))
        ttk.Label(
            form,
            text="Основание",
            style="Section.TLabel",
        ).grid(row=4, column=0, sticky="nw", padx=(0, 12), pady=(8, 4))
        self.claim_include_absence_var = tk.BooleanVar(value=False)
        self.claim_include_nonperformance_var = tk.BooleanVar(value=False)
        for column, (text, variable) in enumerate(
            (
                ("Непосещение совещания", self.claim_include_absence_var),
                (
                    "Невыполнение пунктов протокола",
                    self.claim_include_nonperformance_var,
                ),
            )
        ):
            tk.Checkbutton(
                reason_frame,
                text=text,
                variable=variable,
                background=COLORS["surface"],
                foreground=COLORS["text"],
                activebackground=COLORS["surface"],
                activeforeground=COLORS["text"],
                selectcolor=COLORS["surface_alt"],
                font=("Segoe UI", 9),
                anchor="w",
            ).grid(row=0, column=column, sticky="w", padx=(0, 18))

        ttk.Label(
            form,
            text="Шаблон Word",
            style="Section.TLabel",
        ).grid(row=5, column=0, sticky="w", padx=(0, 12), pady=(12, 4))
        self.claim_template_path_var = tk.StringVar()
        template_controls = ttk.Frame(form, style="Surface.TFrame")
        template_controls.grid(row=5, column=1, sticky="ew", pady=(12, 4))
        template_controls.columnconfigure(0, weight=1)
        self.claim_template_entry = ttk.Entry(
            template_controls,
            textvariable=self.claim_template_path_var,
            state="readonly",
            style="Dark.TEntry",
        )
        self.claim_template_entry.grid(row=0, column=0, sticky="ew")
        tk.Button(
            template_controls,
            text="Выбрать файл…",
            command=self._select_claim_template,
            background=COLORS["surface_alt"],
            foreground=COLORS["text"],
            activebackground=COLORS["border"],
            activeforeground=COLORS["text"],
            borderwidth=0,
            relief="flat",
            font=("Segoe UI", 9),
            padx=12,
            pady=6,
            cursor="hand2",
        ).grid(row=0, column=1, padx=(8, 0))

        template_help = ttk.Frame(form, style="Surface.TFrame")
        template_help.grid(row=6, column=1, sticky="ew", pady=(4, 8))
        ttk.Label(
            template_help,
            text=(
                "Вставляйте поля вида {{contractor_name}} в текст, таблицы, "
                "колонтитулы или шапку документа."
            ),
            style="PageSubtitle.TLabel",
        ).pack(side="left")
        tk.Button(
            template_help,
            text="Список полей",
            command=self._show_claim_template_fields,
            background=COLORS["surface_alt"],
            foreground=COLORS["text"],
            activebackground=COLORS["border"],
            activeforeground=COLORS["text"],
            borderwidth=0,
            relief="flat",
            font=("Segoe UI", 9),
            padx=10,
            pady=5,
            cursor="hand2",
        ).pack(side="right")

        actions = ttk.Frame(form, style="Surface.TFrame")
        actions.grid(row=7, column=1, sticky="w", pady=(12, 0))
        self.claim_generate_button = tk.Button(
            actions,
            text="Сформировать претензию",
            command=self._generate_contractor_claim,
            background=COLORS["accent"],
            foreground="#0B1220",
            activebackground=COLORS["accent_hover"],
            activeforeground="#0B1220",
            borderwidth=0,
            relief="flat",
            font=("Segoe UI", 9, "bold"),
            padx=16,
            pady=8,
            cursor="hand2",
        )
        self.claim_generate_button.pack(side="left")
        self.claim_status_label = tk.Label(
            actions,
            text="",
            background=COLORS["surface"],
            foreground=COLORS["muted"],
            font=("Segoe UI", 9),
            anchor="w",
        )
        self.claim_status_label.pack(side="left", padx=(12, 0))
        page.grid_remove()
        return page

    def _copy_feedback_email(self):
        try:
            self.clipboard_clear()
            self.clipboard_append(FEEDBACK_EMAIL)
        except tk.TclError as error:
            messagebox.showerror(
                "Не удалось скопировать почту",
                str(error),
                parent=self,
            )
            return
        self.feedback_copy_status.configure(text="Адрес скопирован.")

    def _refresh_claim_options(self):
        try:
            with sqlite3.connect(DB_PATH) as connection:
                protocol_rows = connection.execute(
                    """
                    SELECT id, protocol_number, protocol_date, snapshot_json
                    FROM protocols
                    ORDER BY id DESC
                    """
                ).fetchall()
                contractor_rows = connection.execute(
                    """
                    SELECT organization_name
                    FROM contractors
                    WHERE is_our_organization = 0
                    ORDER BY organization_name COLLATE NOCASE
                    """
                ).fetchall()
                our_organization_rows = connection.execute(
                    """
                    SELECT organization_name
                    FROM contractors
                    WHERE is_our_organization = 1
                    """
                ).fetchall()
        except sqlite3.Error as error:
            messagebox.showerror(
                "Не удалось загрузить данные для претензий",
                str(error),
                parent=self,
            )
            return False

        protocols = []
        historical_contractors = set()
        try:
            for protocol_id, number, date, snapshot_json in protocol_rows:
                snapshot = json.loads(snapshot_json)
                if not isinstance(snapshot, dict):
                    raise ValueError(
                        f"Данные протокола №{number} имеют неверный формат."
                    )
                protocols.append(
                    {
                        "id": protocol_id,
                        "number": str(number or "").strip(),
                        "date": str(date or "").strip(),
                        "snapshot": snapshot,
                    }
                )
                for key in ("tasks", "basis_tasks"):
                    tasks = snapshot.get(key, [])
                    if isinstance(tasks, list):
                        historical_contractors.update(
                            str(task.get("organization") or "").strip()
                            for task in tasks
                            if isinstance(task, dict)
                            and str(task.get("organization") or "").strip()
                        )
                absent = snapshot.get("absent_organizations", [])
                if isinstance(absent, list):
                    historical_contractors.update(
                        name.strip()
                        for name in absent
                        if isinstance(name, str) and name.strip()
                    )
        except (TypeError, ValueError) as error:
            messagebox.showerror(
                "Не удалось загрузить данные для претензий",
                str(error),
                parent=self,
            )
            return False

        self.claim_protocol_rows = protocols
        self.claim_protocol_list.delete(0, tk.END)
        for protocol in protocols:
            self.claim_protocol_list.insert(
                tk.END,
                self._protocol_display_name(
                    protocol["number"] or "—",
                    protocol["date"] or "—",
                ),
            )
        self.claim_status_label.configure(
            text=(
                "Сохранённых протоколов пока нет."
                if not protocols
                else ""
            ),
            foreground=COLORS["muted"],
        )

        contractor_names = {
            str(name or "").strip()
            for (name,) in contractor_rows
            if str(name or "").strip()
        }
        contractor_names.update(historical_contractors)
        self.claim_contractor_options = _claim_available_contractor_names(
            contractor_names,
            (
                name
                for (name,) in our_organization_rows
            ),
        )
        self.claim_contractor_combo.configure(
            values=self.claim_contractor_options
        )
        if (
            self.claim_contractor_combo.get()
            not in self.claim_contractor_options
        ):
            self.claim_contractor_combo.set("")
        self._on_claim_mode_changed()
        return True

    def _on_claim_contractor_typed(self, _event=None):
        contractor_name = self.claim_contractor_combo.get().strip()
        if contractor_name == self.claim_contract_contractor:
            return

        self.claim_contract_vars = []
        self.claim_contract_contractor = ""
        for widget in self.claim_contract_frame.winfo_children():
            widget.destroy()
        self.claim_contract_label.grid_remove()
        self.claim_contract_frame.grid_remove()

        if contractor_name in self.claim_contractor_options:
            self._refresh_claim_contract_options()

    def _on_claim_contractor_selected(self, _event=None):
        self._refresh_claim_contract_options()

    def _on_claim_mode_changed(self):
        if self.claim_mode_var.get() == "protocols":
            self.claim_contractor_label.grid_remove()
            self.claim_contractor_combo.grid_remove()
            self.claim_contract_label.grid_remove()
            self.claim_contract_frame.grid_remove()
            self.claim_generate_button.configure(
                text="Сформировать претензии подрядчикам"
            )
            return

        self.claim_contractor_label.grid()
        self.claim_contractor_combo.grid()
        self.claim_generate_button.configure(
            text="Сформировать претензию"
        )
        self._refresh_claim_contract_options()

    def _refresh_claim_contract_options(self):
        contractor_name = self.claim_contractor_combo.get().strip()
        if not contractor_name:
            self.claim_contract_vars = []
            self.claim_contract_contractor = ""
            for widget in self.claim_contract_frame.winfo_children():
                widget.destroy()
            self.claim_contract_label.grid_remove()
            self.claim_contract_frame.grid_remove()
            return

        selected_keys = set()
        if self.claim_contract_contractor == contractor_name:
            selected_keys = {
                option["key"]
                for option, variable in self.claim_contract_vars
                if variable.get()
            }

        try:
            with sqlite3.connect(DB_PATH) as connection:
                contract_rows = _claim_contractor_contract_rows(
                    connection,
                    contractor_name,
                )
        except sqlite3.Error as error:
            messagebox.showerror(
                "Не удалось загрузить договоры подрядчика",
                str(error),
                parent=self,
            )
            self.claim_contract_vars = []
            self.claim_contract_label.grid_remove()
            self.claim_contract_frame.grid_remove()
            return

        contracts = []
        for key, number, date, subject in contract_rows:
            contracts.append(
                {
                    "key": key,
                    "number": number,
                    "date": date,
                    "subject": subject,
                    "label": self._format_protocol_contract(
                        number,
                        date,
                        subject,
                    ),
                }
            )

        for widget in self.claim_contract_frame.winfo_children():
            widget.destroy()
        self.claim_contract_vars = []
        self.claim_contract_contractor = contractor_name
        if contracts:
            for option in contracts:
                variable = tk.BooleanVar(
                    value=option["key"] in selected_keys
                )
                tk.Checkbutton(
                    self.claim_contract_frame,
                    text=option["label"],
                    variable=variable,
                    background=COLORS["surface"],
                    foreground=COLORS["text"],
                    activebackground=COLORS["surface"],
                    activeforeground=COLORS["text"],
                    selectcolor=COLORS["surface_alt"],
                    font=("Segoe UI", 9),
                    anchor="w",
                ).pack(anchor="w", pady=2)
                self.claim_contract_vars.append((option, variable))
        else:
            ttk.Label(
                self.claim_contract_frame,
                text="Договоры подрядчика не заполнены в справочнике.",
                style="PageSubtitle.TLabel",
            ).pack(anchor="w")
        self.claim_contract_label.grid()
        self.claim_contract_frame.grid()

    def _select_claim_template(self):
        selected_path = filedialog.askopenfilename(
            parent=self,
            title="Выберите шаблон претензии",
            filetypes=(("Документы Word", "*.docx"),),
        )
        if selected_path:
            self.claim_template_path_var.set(selected_path)
            self.claim_status_label.configure(text="")

    def _show_claim_template_fields(self):
        fields = "\n".join(
            f"{{{{{name}}}}} — {description}"
            for name, description in CLAIM_TEMPLATE_FIELDS.items()
        )
        dialog = tk.Toplevel(self)
        dialog.title("Поля шаблона претензии")
        dialog.configure(background=COLORS["window"])
        dialog.transient(self)
        dialog.resizable(True, True)
        dialog.minsize(580, 420)
        dialog.geometry("700x560")
        dialog.columnconfigure(0, weight=1)
        dialog.rowconfigure(0, weight=1)

        content = tk.Frame(
            dialog,
            background=COLORS["surface"],
            highlightbackground=COLORS["border"],
            highlightthickness=1,
            padx=22,
            pady=20,
        )
        content.grid(row=0, column=0, sticky="nsew", padx=1, pady=1)
        content.columnconfigure(0, weight=1)
        content.rowconfigure(1, weight=1)
        tk.Label(
            content,
            text=(
                "Выделите нужные поля мышью и нажмите Ctrl+C. "
                "Кнопка «Копировать список» копирует весь список."
            ),
            background=COLORS["surface"],
            foreground=COLORS["muted"],
            font=("Segoe UI", 9),
            anchor="w",
            justify="left",
            wraplength=640,
        ).grid(row=0, column=0, sticky="ew", pady=(0, 12))

        text_frame = tk.Frame(
            content,
            background=COLORS["surface_alt"],
        )
        text_frame.grid(row=1, column=0, sticky="nsew")
        text_frame.columnconfigure(0, weight=1)
        text_frame.rowconfigure(0, weight=1)
        fields_text = tk.Text(
            text_frame,
            wrap="word",
            background=COLORS["surface_alt"],
            foreground=COLORS["text"],
            selectbackground=COLORS["accent"],
            selectforeground="#0B1220",
            relief="flat",
            borderwidth=0,
            padx=16,
            pady=14,
            font=("Segoe UI", 10),
            cursor="xterm",
            takefocus=True,
        )
        fields_text.grid(row=0, column=0, sticky="nsew")
        fields_text.insert(
            "1.0",
            (
                "Вставьте нужные поля в шаблон Word в точности в этом "
                "формате. Поля можно размещать в тексте, таблицах и "
                "колонтитулах.\n\n"
                "Размещайте {{unfulfilled_items}} отдельным абзацем: "
                "поле заменится таблицей невыполненных поручений.\n\n"
                + fields
                + "\n\nУсловный блок для галочки «Невыполнение пунктов "
                "протокола» (каждый тег размещайте отдельным абзацем):\n\n"
                "{% if include_nonperformance %}\n"
                "Текст подводки\n"
                "{{unfulfilled_items}}\n"
                "{% endif %}\n\n"
                "Условный блок для галочки «Непосещение совещания» "
                "(каждый тег размещайте отдельным абзацем):\n\n"
                "{% if include_absence %}\n"
                "Текст подводки\n"
                "{{absence_details}}\n"
                "{% endif %}\n\n"
                "Общий блок для одновременно выбранных оснований "
                "(каждый тег размещайте отдельным абзацем):\n\n"
                "{% if include_nonperformance_and_absence %}\n"
                "Текст-подводка для обоих оснований\n"
                "{% endif %}"
            ),
        )
        fields_text.configure(state="disabled")
        scrollbar = ttk.Scrollbar(
            text_frame,
            orient="vertical",
            command=fields_text.yview,
            style="FieldNote.Vertical.TScrollbar",
        )
        scrollbar.grid(row=0, column=1, sticky="ns")
        fields_text.configure(yscrollcommand=scrollbar.set)

        actions = tk.Frame(content, background=COLORS["surface"])
        actions.grid(row=2, column=0, sticky="e", pady=(14, 0))

        def copy_fields():
            dialog.clipboard_clear()
            dialog.clipboard_append(fields_text.get("1.0", "end-1c"))

        tk.Button(
            actions,
            text="Копировать список",
            command=copy_fields,
            background=COLORS["surface_alt"],
            foreground=COLORS["text"],
            activebackground=COLORS["border"],
            activeforeground=COLORS["text"],
            borderwidth=0,
            relief="flat",
            font=("Segoe UI", 9),
            padx=14,
            pady=8,
            cursor="hand2",
        ).pack(side="left", padx=(0, 8))
        tk.Button(
            actions,
            text="Закрыть",
            command=dialog.destroy,
            background=COLORS["accent"],
            foreground="#0B1220",
            activebackground=COLORS["accent_hover"],
            activeforeground="#0B1220",
            borderwidth=0,
            relief="flat",
            font=("Segoe UI", 9, "bold"),
            padx=18,
            pady=8,
            cursor="hand2",
        ).pack(side="left")

        dialog.bind("<Escape>", lambda _event: dialog.destroy())
        dialog.protocol("WM_DELETE_WINDOW", dialog.destroy)
        dialog.update_idletasks()
        x = self.winfo_rootx() + (self.winfo_width() - dialog.winfo_width()) // 2
        y = self.winfo_rooty() + (self.winfo_height() - dialog.winfo_height()) // 2
        dialog.geometry(f"+{max(0, x)}+{max(0, y)}")
        self._darken_system_title_bar(dialog)
        dialog.grab_set()
        fields_text.focus_set()
        self.wait_window(dialog)

    def _generate_batch_contractor_claims(
        self,
        selected_protocols,
        include_absence,
        include_nonperformance,
        template_path,
    ):
        try:
            with closing(sqlite3.connect(DB_PATH)) as connection:
                our_organization_rows = connection.execute(
                    """
                    SELECT organization_name
                    FROM contractors
                    WHERE is_our_organization = 1
                    """
                ).fetchall()
            contractor_names = _claim_available_contractor_names(
                self.claim_contractor_options,
                (
                    name
                    for (name,) in our_organization_rows
                ),
            )
            targets = _claim_batch_targets(
                selected_protocols,
                contractor_names,
                include_absence,
                include_nonperformance,
            )
            if not targets:
                messagebox.showwarning(
                    "Основания для претензий не найдены",
                    "В выбранных протоколах нет подрядчиков, "
                    "подходящих под выбранные основания.",
                    parent=self,
                )
                return

            documents = []
            with closing(sqlite3.connect(DB_PATH)) as connection:
                for target in targets:
                    contract_rows = _claim_contractor_contract_rows(
                        connection,
                        target["contractor_name"],
                    )
                    contracts = [
                        {
                            "number": contract_row[1],
                            "date": contract_row[2],
                            "subject": contract_row[3],
                        }
                        for contract_row in contract_rows
                    ]
                    target["selected_contracts"] = _claim_batch_contracts(
                        contracts,
                        target["unfulfilled_items"],
                        target["absences"],
                    )
            for target in targets:
                document = _build_contractor_claim_document(
                    target["contractor_name"],
                    target["protocols"],
                    include_absence,
                    include_nonperformance,
                    target["selected_contracts"],
                    template_path,
                )
                documents.append((target["contractor_name"], document))
        except (
            OSError,
            sqlite3.Error,
            ValueError,
            KeyError,
            zipfile.BadZipFile,
            PackageNotFoundError,
            XMLSyntaxError,
        ) as error:
            messagebox.showerror(
                "Не удалось сформировать претензии",
                str(error),
                parent=self,
            )
            return

        output_dir = filedialog.askdirectory(
            parent=self,
            title="Выберите папку для претензий",
            mustexist=True,
        )
        if not output_dir:
            return

        saved_paths = []
        reserved_names = set()
        try:
            for contractor_name, document in documents:
                output_path = _claim_batch_output_path(
                    output_dir,
                    contractor_name,
                    reserved_names,
                )
                document.save(str(output_path))
                saved_paths.append(output_path)
        except OSError as error:
            messagebox.showerror(
                "Не удалось сохранить все претензии",
                f"{error}\nУже сохранено документов: "
                f"{len(saved_paths)} из {len(documents)}.",
                parent=self,
            )
            return

        skipped_count = len(self.claim_contractor_options) - len(documents)
        self.claim_status_label.configure(
            text=(
                f"Сохранено претензий: {len(saved_paths)}; "
                f"без оснований пропущено подрядчиков: {skipped_count}."
            ),
            foreground=COLORS["accent"],
        )
        messagebox.showinfo(
            "Претензии сформированы",
            f"Сохранено документов: {len(saved_paths)}.\n"
            f"Подрядчиков без выбранных оснований: {skipped_count}.\n"
            f"Папка: {output_dir}",
            parent=self,
        )

    def _generate_contractor_claim(self):
        batch_mode = self.claim_mode_var.get() == "protocols"
        contractor_name = self.claim_contractor_combo.get().strip()
        selected_indices = self.claim_protocol_list.curselection()
        include_absence = self.claim_include_absence_var.get()
        include_nonperformance = (
            self.claim_include_nonperformance_var.get()
        )
        template_path = Path(self.claim_template_path_var.get().strip())
        if not batch_mode and not contractor_name:
            messagebox.showwarning(
                "Не выбран подрядчик",
                "Выберите подрядчика для претензии.",
                parent=self,
            )
            return
        if (
            not batch_mode
            and contractor_name not in self.claim_contractor_options
        ):
            messagebox.showwarning(
                "Подрядчик не выбран из списка",
                "Введите часть наименования и выберите подрядчика "
                "из совпавших вариантов.",
                parent=self,
            )
            return
        if (
            not batch_mode
            and self.claim_contract_contractor != contractor_name
        ):
            self._refresh_claim_contract_options()
        if not selected_indices:
            messagebox.showwarning(
                "Не выбраны протоколы",
                "Выберите один или несколько протоколов.",
                parent=self,
            )
            return
        if not include_absence and not include_nonperformance:
            messagebox.showwarning(
                "Не выбрано основание",
                "Отметьте непосещение совещания, невыполнение пунктов "
                "протокола или оба основания.",
                parent=self,
            )
            return
        if not template_path.is_file() or template_path.suffix.lower() != ".docx":
            messagebox.showwarning(
                "Не выбран шаблон Word",
                "Выберите существующий файл шаблона с расширением .docx.",
                parent=self,
            )
            return

        selected_protocols = [
            self.claim_protocol_rows[index]
            for index in selected_indices
            if index < len(self.claim_protocol_rows)
        ]
        if len(selected_protocols) != len(selected_indices):
            messagebox.showerror(
                "Список протоколов изменился",
                "Обновите список протоколов и повторите выбор.",
                parent=self,
            )
            self._refresh_claim_options()
            return

        if batch_mode:
            self._generate_batch_contractor_claims(
                selected_protocols,
                include_absence,
                include_nonperformance,
                template_path,
            )
            return

        selected_contracts = [
            option
            for option, variable in self.claim_contract_vars
            if variable.get()
        ]
        if self.claim_contract_vars and not selected_contracts:
            messagebox.showwarning(
                "Не выбраны договоры",
                "Отметьте один или несколько договоров подрядчика.",
                parent=self,
            )
            return

        try:
            document = _build_contractor_claim_document(
                contractor_name,
                selected_protocols,
                include_absence,
                include_nonperformance,
                selected_contracts,
                template_path,
            )

            contractor_part = re.sub(
                r'[<>:/\\|?*\x00-\x1f]',
                "-",
                contractor_name,
            ).replace('"', "").strip(" .-")
            initial_name = (
                f'Претензия {contractor_part or "подрядчик"} '
                f'от {datetime.now():%d.%m.%Y}г.docx'
            )
            output_path = filedialog.asksaveasfilename(
                parent=self,
                title="Сохранить претензию",
                initialfile=initial_name,
                defaultextension=".docx",
                filetypes=(("Документы Word", "*.docx"),),
            )
            if not output_path:
                return
            document.save(output_path)
        except (
            OSError,
            sqlite3.Error,
            ValueError,
            KeyError,
            zipfile.BadZipFile,
            PackageNotFoundError,
            XMLSyntaxError,
        ) as error:
            messagebox.showerror(
                "Не удалось сформировать претензию",
                str(error),
                parent=self,
            )
            return

        self.claim_status_label.configure(
            text=f"Документ сохранён: {Path(output_path).name}",
            foreground=COLORS["accent"],
        )

    def _build_protocol_database_page(self, parent):
        page = ttk.Frame(parent, style="App.TFrame")
        page.grid(
            row=0,
            column=0,
            rowspan=3,
            sticky="nsew",
        )
        page.columnconfigure(0, weight=1)
        page.rowconfigure(1, weight=1)

        header = ttk.Frame(page, style="App.TFrame")
        header.grid(row=0, column=0, sticky="ew", padx=32, pady=(26, 18))
        ttk.Label(
            header,
            text="База протоколов",
            style="PageTitle.TLabel",
        ).pack(anchor="w")
        content = tk.Frame(
            page,
            background=COLORS["surface"],
            highlightbackground=COLORS["border"],
            highlightthickness=1,
        )
        content.grid(
            row=1,
            column=0,
            sticky="nsew",
            padx=32,
            pady=(14, 32),
        )
        content.columnconfigure(0, weight=1)
        content.rowconfigure(0, weight=1)
        self.protocol_database_canvas = tk.Canvas(
            content,
            background=COLORS["surface"],
            highlightthickness=0,
            borderwidth=0,
        )
        self.protocol_database_canvas.grid(row=0, column=0, sticky="nsew")
        scrollbar = ttk.Scrollbar(
            content,
            orient="vertical",
            command=self.protocol_database_canvas.yview,
            style="FieldNote.Vertical.TScrollbar",
        )
        scrollbar.grid(row=0, column=1, sticky="ns")
        self.protocol_database_canvas.configure(yscrollcommand=scrollbar.set)
        self.protocol_database_rows = ttk.Frame(
            self.protocol_database_canvas,
            style="Surface.TFrame",
            padding=20,
        )
        self.protocol_database_window = self.protocol_database_canvas.create_window(
            (0, 0),
            window=self.protocol_database_rows,
            anchor="nw",
        )
        self.protocol_database_rows.bind(
            "<Configure>",
            lambda _event: self.protocol_database_canvas.configure(
                scrollregion=self.protocol_database_canvas.bbox("all")
            ),
        )
        self.protocol_database_canvas.bind(
            "<Configure>",
            lambda event: self.protocol_database_canvas.itemconfigure(
                self.protocol_database_window,
                width=event.width,
            ),
        )
        page.grid_remove()
        return page

    def _build_protocol_analytics_page(self, parent):
        page = ttk.Frame(parent, style="App.TFrame")
        page.grid(
            row=0,
            column=0,
            rowspan=3,
            sticky="nsew",
        )
        page.columnconfigure(0, weight=1)
        page.rowconfigure(1, weight=1)

        header = ttk.Frame(page, style="App.TFrame")
        header.grid(row=0, column=0, sticky="ew", padx=32, pady=(26, 18))
        header.columnconfigure(0, weight=1)
        self.protocol_analytics_title = ttk.Label(
            header,
            text="Аналитика по протоколу",
            style="PageTitle.TLabel",
        )
        self.protocol_analytics_title.grid(row=0, column=0, sticky="w")
        self.protocol_analytics_subtitle = ttk.Label(
            header,
            text="",
            style="PageSubtitle.TLabel",
        )
        self.protocol_analytics_subtitle.grid(
            row=1,
            column=0,
            sticky="w",
            pady=(4, 0),
        )
        header_actions = ttk.Frame(header, style="App.TFrame")
        header_actions.grid(row=0, column=1, rowspan=2, sticky="e")
        self.protocol_analytics_export_button = tk.Button(
            header_actions,
            text="Экспорт",
            command=self._export_protocol_analytics_pdf,
            background=COLORS["accent"],
            foreground="#0B1220",
            activebackground=COLORS["accent_hover"],
            activeforeground="#0B1220",
            borderwidth=0,
            relief="flat",
            font=("Segoe UI", 9, "bold"),
            padx=14,
            pady=8,
            cursor="hand2",
        )
        self.protocol_analytics_export_button.pack(side="left", padx=(0, 8))
        self.protocol_analytics_return_button = tk.Button(
            header_actions,
            text="Вернуться к протоколу",
            command=lambda: self._show_page("saved_protocol"),
            background=COLORS["surface_alt"],
            foreground=COLORS["text"],
            activebackground=COLORS["border"],
            activeforeground=COLORS["text"],
            borderwidth=0,
            relief="flat",
            font=("Segoe UI", 9),
            padx=14,
            pady=8,
            cursor="hand2",
        )
        self.protocol_analytics_return_button.pack(side="left")

        self.analytics_period_var = tk.StringVar(value="За все время")
        self.analytics_period_filter = ttk.Frame(header, style="App.TFrame")
        self.analytics_period_filter.grid(
            row=2,
            column=0,
            columnspan=2,
            sticky="w",
            pady=(12, 0),
        )
        ttk.Label(
            self.analytics_period_filter,
            text="Период:",
            style="PageSubtitle.TLabel",
        ).pack(side="left", padx=(0, 8))
        self.analytics_period_combo = ttk.Combobox(
            self.analytics_period_filter,
            textvariable=self.analytics_period_var,
            values=(
                "По последнему протоколу",
                "За последний год",
                "С начала года",
                "За все время",
                "За выбранный период",
            ),
            state="readonly",
            width=24,
            style="Dark.TCombobox",
        )
        self.analytics_period_combo.pack(side="left")
        self.analytics_period_combo.bind(
            "<<ComboboxSelected>>",
            self._on_analytics_period_change,
        )
        self.analytics_custom_period = ttk.Frame(
            self.analytics_period_filter,
            style="App.TFrame",
        )
        ttk.Label(
            self.analytics_custom_period,
            text="с",
            style="PageSubtitle.TLabel",
        ).pack(side="left", padx=(12, 5))
        self.analytics_period_start_entry = ttk.Entry(
            self.analytics_custom_period,
            width=12,
            style="Dark.TEntry",
        )
        self.analytics_period_start_entry.pack(side="left")
        self._set_protocol_date_placeholder(
            self.analytics_period_start_entry,
            "ДД.ММ.ГГГГ",
        )
        ttk.Label(
            self.analytics_custom_period,
            text="по",
            style="PageSubtitle.TLabel",
        ).pack(side="left", padx=5)
        self.analytics_period_end_entry = ttk.Entry(
            self.analytics_custom_period,
            width=12,
            style="Dark.TEntry",
        )
        self.analytics_period_end_entry.pack(side="left")
        self._set_protocol_date_placeholder(
            self.analytics_period_end_entry,
            "ДД.ММ.ГГГГ",
        )
        self.analytics_period_apply_button = tk.Button(
            self.analytics_period_filter,
            text="Показать",
            command=self._refresh_general_analytics,
            background=COLORS["accent"],
            foreground="#0B1220",
            activebackground=COLORS["accent_hover"],
            activeforeground="#0B1220",
            borderwidth=0,
            relief="flat",
            font=("Segoe UI", 9, "bold"),
            padx=14,
            pady=6,
            cursor="hand2",
        )
        self.analytics_period_apply_button.pack(side="left", padx=(10, 0))
        self.analytics_period_filter.grid_remove()

        content = tk.Frame(
            page,
            background=COLORS["surface"],
            highlightbackground=COLORS["border"],
            highlightthickness=1,
        )
        content.grid(
            row=1,
            column=0,
            sticky="nsew",
            padx=32,
            pady=(14, 32),
        )
        content.columnconfigure(0, weight=1)
        content.rowconfigure(0, weight=1)
        self.protocol_analytics_canvas = tk.Canvas(
            content,
            background=COLORS["surface"],
            highlightthickness=0,
            borderwidth=0,
        )
        self.protocol_analytics_canvas.grid(row=0, column=0, sticky="nsew")
        scrollbar = ttk.Scrollbar(
            content,
            orient="vertical",
            command=self.protocol_analytics_canvas.yview,
            style="FieldNote.Vertical.TScrollbar",
        )
        scrollbar.grid(row=0, column=1, sticky="ns")
        self.protocol_analytics_canvas.configure(yscrollcommand=scrollbar.set)
        self.protocol_analytics_rows = ttk.Frame(
            self.protocol_analytics_canvas,
            style="Surface.TFrame",
            padding=20,
        )
        self.protocol_analytics_window = (
            self.protocol_analytics_canvas.create_window(
                (0, 0),
                window=self.protocol_analytics_rows,
                anchor="nw",
            )
        )
        self.protocol_analytics_rows.bind(
            "<Configure>",
            lambda _event: self.protocol_analytics_canvas.configure(
                scrollregion=self.protocol_analytics_canvas.bbox("all")
            ),
        )
        self.protocol_analytics_canvas.bind(
            "<Configure>",
            lambda event: self.protocol_analytics_canvas.itemconfigure(
                self.protocol_analytics_window,
                width=event.width,
            ),
        )
        page.grid_remove()
        return page

    def _build_protocol_page(self, parent):
        page = ttk.Frame(parent, style="App.TFrame")
        page.grid(
            row=0,
            column=0,
            rowspan=3,
            sticky="nsew",
        )
        page.columnconfigure(0, weight=1)
        page.rowconfigure(1, weight=1)

        header = ttk.Frame(page, style="App.TFrame")
        header.grid(row=0, column=0, sticky="ew", padx=32, pady=(26, 18))
        self.protocol_page_title = ttk.Label(
            header,
            text="Создать протокол",
            style="PageTitle.TLabel",
        )
        self.protocol_page_title.pack(anchor="w")
        self.protocol_step_header = ttk.Label(
            header,
            text="Шаг 1 из 4 · Общие данные протокола",
            style="PageSubtitle.TLabel",
        )
        self.protocol_step_header.pack(anchor="w", pady=(4, 0))

        card = tk.Frame(
            page,
            background=COLORS["surface"],
            highlightbackground=COLORS["border"],
            highlightthickness=1,
        )
        card.grid(
            row=1,
            column=0,
            sticky="nsew",
            padx=32,
            pady=(14, 32),
        )
        card.columnconfigure(0, weight=1)
        card.rowconfigure(0, weight=1)

        self.protocol_step_one = ttk.Frame(card, style="Surface.TFrame")
        self.protocol_step_basis_tasks = ttk.Frame(
            card,
            style="Surface.TFrame",
        )
        self.protocol_step_two = ttk.Frame(card, style="Surface.TFrame")
        self.protocol_step_appendix = ttk.Frame(
            card,
            style="Surface.TFrame",
        )
        self.protocol_step_three = ttk.Frame(
            card,
            style="Surface.TFrame",
        )
        self.protocol_step_preview = ttk.Frame(
            card,
            style="Surface.TFrame",
        )
        for step in (
            self.protocol_step_one,
            self.protocol_step_basis_tasks,
            self.protocol_step_two,
            self.protocol_step_appendix,
            self.protocol_step_three,
            self.protocol_step_preview,
        ):
            step.grid(row=0, column=0, sticky="nsew", padx=24, pady=24)
            step.columnconfigure(0, weight=1)
        self.protocol_step_one.rowconfigure(4, weight=1)
        self.protocol_step_basis_tasks.rowconfigure(1, weight=1)
        self.protocol_step_two.rowconfigure(1, weight=1)
        self.protocol_step_appendix.rowconfigure(1, weight=1)
        self.protocol_step_three.rowconfigure(1, weight=1)
        self.protocol_step_preview.rowconfigure(0, weight=1)

        ttk.Label(
            self.protocol_step_one,
            text="Общие данные протокола",
            style="Section.TLabel",
        ).grid(row=0, column=0, sticky="w")

        basis_frame = ttk.Frame(self.protocol_step_one, style="Surface.TFrame")
        self.protocol_basis_frame = basis_frame
        basis_frame.grid(row=1, column=0, sticky="ew", pady=(14, 0))
        self.protocol_basis_button = tk.Button(
            basis_frame,
            text="Создать на основании",
            command=self._open_protocol_basis_selector,
            background=COLORS["surface_alt"],
            foreground=COLORS["text"],
            activebackground=COLORS["border"],
            activeforeground=COLORS["text"],
            borderwidth=0,
            relief="flat",
            font=("Segoe UI", 9),
            padx=14,
            pady=8,
            cursor="hand2",
        )
        self.protocol_basis_button.pack(side="left")
        self.protocol_basis_label = tk.Label(
            basis_frame,
            text="",
            background=COLORS["surface"],
            foreground=COLORS["muted"],
            font=("Segoe UI", 9),
            anchor="w",
            justify="left",
            wraplength=560,
        )
        self.protocol_basis_label.pack(
            side="left",
            fill="x",
            expand=True,
            padx=(12, 0),
        )
        self.protocol_basis_frame.grid_remove()

        self.protocol_task_sort_var = tk.StringVar(
            value="По алфавитному порядку"
        )
        self.protocol_task_sort_frame = ttk.Frame(
            basis_frame,
            style="Surface.TFrame",
        )
        tk.Label(
            self.protocol_task_sort_frame,
            text="Сортировка задач",
            background=COLORS["surface"],
            foreground=COLORS["muted"],
            font=("Segoe UI", 9),
        ).pack(side="left", padx=(12, 6))
        self.protocol_task_sort_combo = ttk.Combobox(
            self.protocol_task_sort_frame,
            textvariable=self.protocol_task_sort_var,
            values=(
                "По алфавитному порядку",
                "По убыванию количества задач",
                "По возрастанию количества задач",
            ),
            state="readonly",
            style="Dark.TCombobox",
            width=32,
        )
        self.protocol_task_sort_combo.pack(side="left")
        self.protocol_task_sort_combo.bind(
            "<<ComboboxSelected>>",
            lambda _event: self._sort_protocol_basis_tasks_for_step_two(),
        )
        self.protocol_task_sort_var.trace_add(
            "write",
            lambda *_args: self._sort_protocol_basis_tasks_for_step_two(),
        )
        FieldHint(
            self.protocol_task_sort_frame,
            text="?",
            hint="От выбора может зависеть темп совещания",
            width=2,
            padx=2,
            pady=1,
            cursor="hand2",
        ).pack(side="left", padx=(6, 0))
        self.protocol_task_sort_frame.pack_forget()

        fields = ttk.Frame(self.protocol_step_one, style="Surface.TFrame")
        fields.grid(row=2, column=0, sticky="new", pady=(14, 0))
        for column in range(4):
            fields.columnconfigure(column, weight=1, uniform="protocol_fields")
        for column, label in enumerate(
            (
                "Номер протокола",
                "Дата протокола",
                "Дата следующего совещания",
                "Время совещания",
            )
        ):
            tk.Label(
                fields,
                text=label,
                background=COLORS["surface"],
                foreground=COLORS["muted"],
                font=("Segoe UI", 9),
                anchor="w",
            ).grid(
                row=0,
                column=column,
                sticky="w",
                padx=(0, 12),
                pady=(0, 5),
            )
        number_field = ttk.Frame(fields, style="Surface.TFrame")
        number_field.grid(row=1, column=0, sticky="ew", padx=(0, 16))
        tk.Label(
            number_field,
            text="№",
            background=COLORS["surface_alt"],
            foreground=COLORS["text"],
            font=("Segoe UI", 10),
            padx=8,
            pady=6,
        ).pack(side="left")
        self.protocol_number_entry = ttk.Entry(
            number_field,
            style="Dark.TEntry",
        )
        self.protocol_number_entry.pack(side="left", fill="x", expand=True)

        protocol_date_field = ttk.Frame(fields, style="Surface.TFrame")
        protocol_date_field.grid(row=1, column=1, sticky="ew")
        self.protocol_date_entry = ttk.Entry(
            protocol_date_field,
            style="Dark.TEntry",
        )
        self.protocol_date_entry.pack(side="left", fill="x", expand=True)
        self._set_protocol_date_placeholder(
            self.protocol_date_entry,
            "ДД/ММ/ГГГГ",
        )
        self._bind_date_picker(self.protocol_date_entry)
        self.protocol_today_var = tk.BooleanVar(value=False)
        self.protocol_date_entry.bind(
            "<KeyRelease>",
            lambda _event: self.protocol_today_var.set(False),
            add="+",
        )
        self.protocol_date_entry.bind(
            "<<DateSelected>>",
            lambda _event: self.protocol_today_var.set(False),
        )
        today_checkbox = tk.Checkbutton(
            fields,
            text="Сегодня",
            variable=self.protocol_today_var,
            command=self._set_protocol_date_today,
            background=COLORS["surface"],
            foreground=COLORS["text"],
            activebackground=COLORS["surface"],
            activeforeground=COLORS["text"],
            selectcolor=COLORS["surface_alt"],
            font=("Segoe UI", 9),
            cursor="hand2",
        )
        today_checkbox.grid(row=2, column=1, sticky="w", pady=(9, 0))

        self.protocol_manual_basis_var = tk.BooleanVar(value=False)
        self.protocol_manual_basis_checkbox = tk.Checkbutton(
            fields,
            text="Не первый протокол.",
            variable=self.protocol_manual_basis_var,
            command=self._toggle_protocol_manual_basis,
            background=COLORS["surface"],
            foreground=COLORS["text"],
            activebackground=COLORS["surface"],
            activeforeground=COLORS["text"],
            selectcolor=COLORS["surface_alt"],
            font=("Segoe UI", 9),
            cursor="hand2",
            anchor="w",
            justify="left",
        )
        self.protocol_manual_basis_checkbox.grid(
            row=2,
            column=0,
            sticky="w",
            pady=(9, 0),
        )
        self.protocol_manual_basis_checkbox.grid_remove()
        self.protocol_manual_basis_fields = ttk.Frame(
            fields,
            style="Surface.TFrame",
        )
        self.protocol_manual_basis_fields.grid(
            row=3,
            column=0,
            columnspan=2,
            sticky="ew",
            pady=(12, 0),
        )
        self.protocol_manual_basis_fields.columnconfigure(0, weight=1)
        self.protocol_manual_basis_fields.columnconfigure(1, weight=1)
        for column, label in enumerate(
            ("Номер прошлого протокола", "Дата прошлого протокола")
        ):
            tk.Label(
                self.protocol_manual_basis_fields,
                text=label,
                background=COLORS["surface"],
                foreground=COLORS["muted"],
                font=("Segoe UI", 9),
                anchor="w",
            ).grid(
                row=0,
                column=column,
                sticky="w",
                padx=(0, 12),
                pady=(0, 5),
            )
        previous_number_field = ttk.Frame(
            self.protocol_manual_basis_fields,
            style="Surface.TFrame",
        )
        previous_number_field.grid(
            row=1,
            column=0,
            sticky="ew",
            padx=(0, 16),
        )
        tk.Label(
            previous_number_field,
            text="№",
            background=COLORS["surface_alt"],
            foreground=COLORS["text"],
            font=("Segoe UI", 10),
            padx=8,
            pady=6,
        ).pack(side="left")
        self.protocol_previous_number_entry = ttk.Entry(
            previous_number_field,
            style="Dark.TEntry",
        )
        self.protocol_previous_number_entry.pack(
            side="left",
            fill="x",
            expand=True,
        )
        self.protocol_previous_date_entry = ttk.Entry(
            self.protocol_manual_basis_fields,
            style="Dark.TEntry",
        )
        self.protocol_previous_date_entry.grid(
            row=1,
            column=1,
            sticky="ew",
        )
        self._set_protocol_date_placeholder(
            self.protocol_previous_date_entry,
            "ДД/ММ/ГГГГ",
        )
        self._bind_date_picker(self.protocol_previous_date_entry)
        self.protocol_manual_basis_fields.grid_remove()

        next_meeting_field = ttk.Frame(fields, style="Surface.TFrame")
        next_meeting_field.grid(
            row=1,
            column=2,
            sticky="ew",
            padx=(0, 12),
        )
        self.next_meeting_date_entry = ttk.Entry(
            next_meeting_field,
            style="Dark.TEntry",
        )
        self.next_meeting_date_entry.pack(side="left", fill="x", expand=True)
        self._set_protocol_date_placeholder(
            self.next_meeting_date_entry,
            "ДД/ММ/ГГГГ",
        )
        self._bind_date_picker(self.next_meeting_date_entry)

        time_field = ttk.Frame(fields, style="Surface.TFrame")
        time_field.grid(row=1, column=3, sticky="w")
        self.meeting_hour_var = tk.StringVar(value="09")
        self.meeting_minute_var = tk.StringVar(value="00")
        self.meeting_hour_spinbox = ttk.Spinbox(
            time_field,
            from_=0,
            to=23,
            wrap=True,
            width=3,
            format="%02.0f",
            textvariable=self.meeting_hour_var,
            style="Dark.TSpinbox",
            justify="center",
        )
        self.meeting_hour_spinbox.pack(side="left")
        tk.Label(
            time_field,
            text=":",
            background=COLORS["surface"],
            foreground=COLORS["text"],
            font=("Segoe UI", 12, "bold"),
            padx=6,
        ).pack(side="left")
        self.meeting_minute_spinbox = ttk.Spinbox(
            time_field,
            from_=0,
            to=59,
            wrap=True,
            width=3,
            format="%02.0f",
            textvariable=self.meeting_minute_var,
            style="Dark.TSpinbox",
            justify="center",
        )
        self.meeting_minute_spinbox.pack(side="left")
        tk.Label(
            time_field,
            text="24 ч",
            background=COLORS["surface"],
            foreground=COLORS["muted"],
            font=("Segoe UI", 9),
            padx=6,
        ).pack(side="left")

        first_actions = ttk.Frame(self.protocol_step_one, style="Surface.TFrame")
        first_actions.grid(row=4, column=0, sticky="sew", pady=(32, 0))
        first_actions.rowconfigure(0, weight=1)
        first_actions.columnconfigure(0, weight=1)
        tk.Button(
            first_actions,
            text="Следующий шаг",
            command=self._validate_protocol_step_one,
            background=COLORS["accent"],
            foreground="#0B1220",
            activebackground=COLORS["accent_hover"],
            activeforeground="#0B1220",
            borderwidth=0,
            relief="flat",
            font=("Segoe UI", 9, "bold"),
            padx=18,
            pady=9,
            cursor="hand2",
        ).grid(row=0, column=0, sticky="se")

        self.protocol_basis_tasks_heading = ttk.Label(
            self.protocol_step_basis_tasks,
            text="",
            style="Section.TLabel",
        )
        self.protocol_basis_tasks_heading.grid(
            row=0,
            column=0,
            sticky="w",
        )
        basis_task_table = ttk.Frame(
            self.protocol_step_basis_tasks,
            style="Surface.TFrame",
        )
        basis_task_table.grid(
            row=1,
            column=0,
            sticky="nsew",
            pady=(14, 0),
        )
        basis_task_table.columnconfigure(0, weight=1)
        basis_task_table.rowconfigure(1, weight=1)
        basis_task_headers = (
            "№ п/п",
            "Содержание поручения",
            "Ответственный исполнитель (Ф.И.О.) / организация",
            "Срок выполнения",
            "Статус",
            "Новый срок",
        )
        basis_task_column_weights = (1, 4, 3, 2, 2, 3)
        self.protocol_basis_task_column_weights = basis_task_column_weights
        self.protocol_basis_task_header = ttk.Frame(
            basis_task_table,
            style="Surface.TFrame",
        )
        self.protocol_basis_task_header.grid(
            row=0,
            column=0,
            sticky="ew",
        )
        self.protocol_basis_task_header_labels = []
        for column, title in enumerate(basis_task_headers):
            self.protocol_basis_task_header.columnconfigure(
                column,
                weight=basis_task_column_weights[column],
            )
            header_cell = tk.Frame(
                self.protocol_basis_task_header,
                background=COLORS["surface_alt"],
                highlightbackground=COLORS["border"],
                highlightthickness=1,
            )
            header_cell.grid(row=0, column=column, sticky="nsew")
            header_label = tk.Label(
                header_cell,
                text=title,
                background=COLORS["surface_alt"],
                foreground=COLORS["text"],
                font=("Segoe UI", 9, "bold"),
                justify="left",
                anchor="w",
                wraplength=220,
                padx=10,
                pady=12,
            )
            header_label.pack(fill="both", expand=True)
            self.protocol_basis_task_header_labels.append(header_label)
        basis_task_body = ttk.Frame(
            basis_task_table,
            style="Surface.TFrame",
        )
        basis_task_body.grid(row=1, column=0, sticky="nsew")
        basis_task_body.columnconfigure(0, weight=1)
        basis_task_body.rowconfigure(0, weight=1)
        self.protocol_basis_task_canvas = tk.Canvas(
            basis_task_body,
            background=COLORS["surface"],
            highlightthickness=0,
            borderwidth=0,
        )
        self.protocol_basis_task_canvas.grid(
            row=0,
            column=0,
            sticky="nsew",
        )
        basis_task_scrollbar = ttk.Scrollbar(
            basis_task_body,
            orient="vertical",
            command=self.protocol_basis_task_canvas.yview,
            style="FieldNote.Vertical.TScrollbar",
        )
        self.protocol_basis_task_scrollbar = basis_task_scrollbar
        basis_task_scrollbar.grid(row=0, column=1, sticky="ns")
        basis_task_scrollbar.grid_remove()
        self.protocol_basis_task_canvas.configure(
            yscrollcommand=basis_task_scrollbar.set,
        )
        self.protocol_basis_task_rows = ttk.Frame(
            self.protocol_basis_task_canvas,
            style="Surface.TFrame",
        )
        self.protocol_basis_task_row_data = []
        self.protocol_basis_task_rows.columnconfigure(0, weight=1)
        self.protocol_basis_task_window = (
            self.protocol_basis_task_canvas.create_window(
                (0, 0),
                window=self.protocol_basis_task_rows,
                anchor="nw",
            )
        )
        self.protocol_basis_task_rows.bind(
            "<Configure>",
            lambda _event: self._update_protocol_basis_task_scrollregion(),
        )
        self.protocol_basis_task_canvas.bind(
            "<Configure>",
            self._resize_protocol_basis_task_canvas,
        )
        basis_task_actions = ttk.Frame(
            self.protocol_step_basis_tasks,
            style="Surface.TFrame",
        )
        basis_task_actions.grid(
            row=2,
            column=0,
            sticky="ew",
            pady=(12, 0),
        )
        tk.Button(
            basis_task_actions,
            text="Следующий шаг",
            command=self._validate_protocol_basis_tasks_step,
            background=COLORS["accent"],
            foreground="#0B1220",
            activebackground=COLORS["accent_hover"],
            activeforeground="#0B1220",
            borderwidth=0,
            relief="flat",
            font=("Segoe UI", 9, "bold"),
            padx=18,
            pady=9,
            cursor="hand2",
        ).pack(side="right")
        self.protocol_manual_basis_add_button = tk.Button(
            basis_task_actions,
            text="+ Добавить задачу",
            command=self._add_protocol_manual_basis_task,
            background=COLORS["accent"],
            foreground="#0B1220",
            activebackground=COLORS["accent_hover"],
            activeforeground="#0B1220",
            borderwidth=0,
            relief="flat",
            font=("Segoe UI", 9, "bold"),
            padx=14,
            pady=8,
            cursor="hand2",
        )
        self.protocol_manual_basis_add_button.pack_forget()
        tk.Button(
            basis_task_actions,
            text="Вернуться к общим данным",
            command=lambda: self._show_protocol_step("general"),
            background=COLORS["surface_alt"],
            foreground=COLORS["text"],
            activebackground=COLORS["border"],
            activeforeground=COLORS["text"],
            borderwidth=0,
            relief="flat",
            font=("Segoe UI", 9),
            padx=18,
            pady=9,
            cursor="hand2",
        ).pack(side="right", padx=(0, 8))

        ttk.Label(
            self.protocol_step_two,
            text="Поручения текущего протокола",
            style="Section.TLabel",
        ).grid(row=0, column=0, sticky="w")
        table = ttk.Frame(self.protocol_step_two, style="Surface.TFrame")
        table.grid(row=1, column=0, sticky="nsew", pady=(14, 0))
        table.columnconfigure(0, weight=1)
        table.rowconfigure(1, weight=1)
        headers = (
            "№ п/п",
            "Содержание поручения",
            "Организация",
            "Ответственное лицо",
            "Срок выполнения",
            "Договор подряда",
        )
        header_row = ttk.Frame(table, style="Surface.TFrame")
        self.protocol_table_header = header_row
        self.protocol_table_header_labels = []
        header_row.grid(row=0, column=0, sticky="ew", padx=(0, 12))
        column_weights = (1, 4, 3, 3, 3, 5)
        for column, title in enumerate(headers):
            header_row.columnconfigure(
                column,
                weight=column_weights[column],
            )
            cell = tk.Frame(
                header_row,
                background=COLORS["surface_alt"],
                highlightbackground=COLORS["border"],
                highlightthickness=1,
            )
            cell.grid(row=0, column=column, sticky="nsew")
            header_label = tk.Label(
                cell,
                text=title,
                width=1,
                background=COLORS["surface_alt"],
                foreground=COLORS["text"],
                font=("Segoe UI", 9, "bold"),
                justify="left",
                anchor="w",
                wraplength=150,
                padx=10,
                pady=12,
            )
            header_label.pack(fill="both", expand=True)
            self.protocol_table_header_labels.append(header_label)

        body = ttk.Frame(table, style="Surface.TFrame")
        body.grid(row=1, column=0, sticky="nsew")
        body.columnconfigure(0, weight=1)
        body.rowconfigure(0, weight=1)
        self.protocol_canvas = tk.Canvas(
            body,
            background=COLORS["surface"],
            highlightthickness=0,
            borderwidth=0,
        )
        self.protocol_canvas.grid(row=0, column=0, sticky="nsew")
        protocol_scrollbar = ttk.Scrollbar(
            body,
            orient="vertical",
            command=self.protocol_canvas.yview,
            style="FieldNote.Vertical.TScrollbar",
        )
        self.protocol_scrollbar = protocol_scrollbar
        protocol_scrollbar.grid(row=0, column=1, sticky="ns")
        protocol_scrollbar.grid_remove()
        self.protocol_canvas.configure(yscrollcommand=protocol_scrollbar.set)
        self.protocol_rows_frame = ttk.Frame(
            self.protocol_canvas,
            style="Surface.TFrame",
        )
        self.protocol_rows_frame.columnconfigure(0, weight=1)
        self.protocol_rows_window = self.protocol_canvas.create_window(
            (0, 0),
            window=self.protocol_rows_frame,
            anchor="nw",
        )
        self.protocol_rows_frame.bind(
            "<Configure>",
            lambda _event: self._update_protocol_table_scrollregion(),
        )
        self.protocol_canvas.bind("<Configure>", self._resize_protocol_table)
        self.protocol_organizations = self._load_protocol_organizations()
        self.protocol_rows = []
        self.protocol_row_counter = 0
        self._add_protocol_row()

        second_actions = ttk.Frame(self.protocol_step_two, style="Surface.TFrame")
        second_actions.grid(row=2, column=0, sticky="ew", pady=(12, 0))
        tk.Button(
            second_actions,
            text="+ Добавить поручение",
            command=self._add_protocol_row,
            background=COLORS["accent"],
            foreground="#0B1220",
            activebackground=COLORS["accent_hover"],
            activeforeground="#0B1220",
            borderwidth=0,
            relief="flat",
            font=("Segoe UI", 9, "bold"),
            padx=14,
            pady=8,
            cursor="hand2",
        ).pack(side="left")
        tk.Button(
            second_actions,
            text="Следующий шаг",
            command=self._validate_protocol_step_two,
            background=COLORS["accent"],
            foreground="#0B1220",
            activebackground=COLORS["accent_hover"],
            activeforeground="#0B1220",
            borderwidth=0,
            relief="flat",
            font=("Segoe UI", 9, "bold"),
            padx=18,
            pady=9,
            cursor="hand2",
        ).pack(side="right", padx=(8, 0))
        self.protocol_current_tasks_back_button = tk.Button(
            second_actions,
            text="Вернуться к общим данным",
            command=lambda: self._show_protocol_step(
                "basis_tasks"
                if self._has_protocol_basis()
                else "general"
            ),
            background=COLORS["surface_alt"],
            foreground=COLORS["text"],
            activebackground=COLORS["border"],
            activeforeground=COLORS["text"],
            borderwidth=0,
            relief="flat",
            font=("Segoe UI", 9),
            padx=18,
            pady=9,
            cursor="hand2",
        )
        self.protocol_current_tasks_back_button.pack(side="right")

        appendix_heading = ttk.Frame(
            self.protocol_step_appendix,
            style="Surface.TFrame",
        )
        appendix_heading.grid(row=0, column=0, sticky="ew")
        appendix_heading.columnconfigure(0, weight=1)
        ttk.Label(
            appendix_heading,
            text="Задачи приложения к протоколу",
            style="Section.TLabel",
        ).grid(row=0, column=0, sticky="w")
        tk.Button(
            appendix_heading,
            text="+ Добавить задачу",
            command=self._add_protocol_appendix_row,
            background=COLORS["accent"],
            foreground="#0B1220",
            activebackground=COLORS["accent_hover"],
            activeforeground="#0B1220",
            borderwidth=0,
            relief="flat",
            font=("Segoe UI", 9, "bold"),
            padx=14,
            pady=8,
            cursor="hand2",
        ).grid(row=0, column=1, sticky="e")
        appendix_table = ttk.Frame(
            self.protocol_step_appendix,
            style="Surface.TFrame",
        )
        appendix_table.grid(
            row=1,
            column=0,
            sticky="nsew",
            pady=(14, 0),
        )
        appendix_table.columnconfigure(0, weight=1)
        appendix_table.rowconfigure(1, weight=1)
        appendix_headers = (
            "№ п/п",
            "Содержание поручения",
            "Ответственный исполнитель (Ф.И.О.) / Организация",
        )
        self.protocol_appendix_header = ttk.Frame(
            appendix_table,
            style="Surface.TFrame",
        )
        self.protocol_appendix_header.grid(
            row=0,
            column=0,
            sticky="ew",
        )
        self.protocol_appendix_header_labels = []
        appendix_column_weights = (1, 6, 4)
        for column, title in enumerate(appendix_headers):
            self.protocol_appendix_header.columnconfigure(
                column,
                weight=appendix_column_weights[column],
            )
            header_cell = tk.Frame(
                self.protocol_appendix_header,
                background=COLORS["surface_alt"],
                highlightbackground=COLORS["border"],
                highlightthickness=1,
            )
            header_cell.grid(row=0, column=column, sticky="nsew")
            header_label = tk.Label(
                header_cell,
                text=title,
                width=1,
                background=COLORS["surface_alt"],
                foreground=COLORS["text"],
                font=("Segoe UI", 9, "bold"),
                justify="left",
                anchor="w",
                wraplength=220,
                padx=10,
                pady=12,
            )
            header_label.pack(fill="both", expand=True)
            self.protocol_appendix_header_labels.append(header_label)

        appendix_body = ttk.Frame(
            appendix_table,
            style="Surface.TFrame",
        )
        appendix_body.grid(row=1, column=0, sticky="nsew")
        appendix_body.columnconfigure(0, weight=1)
        appendix_body.rowconfigure(0, weight=1)
        self.protocol_appendix_canvas = tk.Canvas(
            appendix_body,
            background=COLORS["surface"],
            highlightthickness=0,
            borderwidth=0,
        )
        self.protocol_appendix_canvas.grid(
            row=0,
            column=0,
            sticky="nsew",
        )
        self.protocol_appendix_scrollbar = ttk.Scrollbar(
            appendix_body,
            orient="vertical",
            command=self.protocol_appendix_canvas.yview,
            style="FieldNote.Vertical.TScrollbar",
        )
        self.protocol_appendix_scrollbar.grid(
            row=0,
            column=1,
            sticky="ns",
        )
        self.protocol_appendix_scrollbar.grid_remove()
        self.protocol_appendix_canvas.configure(
            yscrollcommand=self.protocol_appendix_scrollbar.set,
        )
        self.protocol_appendix_rows_frame = ttk.Frame(
            self.protocol_appendix_canvas,
            style="Surface.TFrame",
        )
        self.protocol_appendix_rows_frame.columnconfigure(0, weight=1)
        self.protocol_appendix_rows_window = (
            self.protocol_appendix_canvas.create_window(
                (0, 0),
                window=self.protocol_appendix_rows_frame,
                anchor="nw",
            )
        )
        self.protocol_appendix_rows_frame.bind(
            "<Configure>",
            lambda _event: self._update_protocol_appendix_scrollregion(),
        )
        self.protocol_appendix_canvas.bind(
            "<Configure>",
            self._resize_protocol_appendix_table,
        )
        self.protocol_appendix_rows = []
        self._add_protocol_appendix_row()

        appendix_actions = ttk.Frame(
            self.protocol_step_appendix,
            style="Surface.TFrame",
        )
        appendix_actions.grid(
            row=2,
            column=0,
            sticky="ew",
            pady=(12, 0),
        )
        tk.Button(
            appendix_actions,
            text="Следующий шаг",
            command=self._validate_protocol_appendix_step,
            background=COLORS["accent"],
            foreground="#0B1220",
            activebackground=COLORS["accent_hover"],
            activeforeground="#0B1220",
            borderwidth=0,
            relief="flat",
            font=("Segoe UI", 9, "bold"),
            padx=18,
            pady=9,
            cursor="hand2",
        ).pack(side="right", padx=(8, 0))
        tk.Button(
            appendix_actions,
            text="Вернуться к поручениям",
            command=lambda: self._show_protocol_step("current_tasks"),
            background=COLORS["surface_alt"],
            foreground=COLORS["text"],
            activebackground=COLORS["border"],
            activeforeground=COLORS["text"],
            borderwidth=0,
            relief="flat",
            font=("Segoe UI", 9),
            padx=18,
            pady=9,
            cursor="hand2",
        ).pack(side="right")

        ttk.Label(
            self.protocol_step_three,
            text="Выбери отсутствующие на совещании организации",
            style="Section.TLabel",
        ).grid(row=0, column=0, sticky="w")
        attendance_columns = ttk.Frame(
            self.protocol_step_three,
            style="Surface.TFrame",
        )
        attendance_columns.grid(
            row=1,
            column=0,
            sticky="nsew",
            pady=(14, 0),
        )
        for attendance_column in (0, 1):
            attendance_columns.columnconfigure(
                attendance_column,
                weight=1,
                uniform="attendance",
            )
        self.protocol_attendance_canvases = []
        for column, (title, canvas_attribute, rows_attribute) in enumerate(
            (
                (
                    "Присутствовали на совещании",
                    "protocol_present_canvas",
                    "protocol_present_rows",
                ),
                (
                    "Отсутствовали на совещании",
                    "protocol_absent_canvas",
                    "protocol_absent_rows",
                ),
            )
        ):
            attendance_panel = tk.Frame(
                attendance_columns,
                background=COLORS["surface"],
                highlightbackground=COLORS["border"],
                highlightthickness=1,
            )
            attendance_panel.grid(
                row=0,
                column=column,
                sticky="nsew",
                padx=(0, 8) if column == 0 else (8, 0),
            )
            attendance_panel.rowconfigure(1, weight=1)
            attendance_panel.columnconfigure(0, weight=1)
            tk.Label(
                attendance_panel,
                text=title,
                background=COLORS["surface_alt"],
                foreground=COLORS["text"],
                font=("Segoe UI", 10, "bold"),
                anchor="w",
                padx=12,
                pady=10,
            ).grid(row=0, column=0, columnspan=2, sticky="ew")
            attendance_canvas = tk.Canvas(
                attendance_panel,
                background=COLORS["surface"],
                highlightthickness=0,
                borderwidth=0,
            )
            attendance_canvas.grid(row=1, column=0, sticky="nsew")
            attendance_scrollbar = ttk.Scrollbar(
                attendance_panel,
                orient="vertical",
                command=attendance_canvas.yview,
                style="FieldNote.Vertical.TScrollbar",
            )
            attendance_scrollbar.grid(row=1, column=1, sticky="ns")
            attendance_canvas.configure(
                yscrollcommand=attendance_scrollbar.set,
            )
            attendance_rows = ttk.Frame(
                attendance_canvas,
                style="Surface.TFrame",
            )
            attendance_window = attendance_canvas.create_window(
                (0, 0),
                window=attendance_rows,
                anchor="nw",
            )
            attendance_rows.bind(
                "<Configure>",
                lambda _event, canvas=attendance_canvas:
                canvas.configure(scrollregion=canvas.bbox("all")),
            )
            attendance_canvas.bind(
                "<Configure>",
                lambda event, canvas=attendance_canvas, window=attendance_window:
                canvas.itemconfigure(window, width=event.width),
            )
            setattr(self, canvas_attribute, attendance_canvas)
            setattr(self, rows_attribute, attendance_rows)
            self.protocol_attendance_canvases.append(attendance_canvas)

        third_actions = ttk.Frame(
            self.protocol_step_three,
            style="Surface.TFrame",
        )
        third_actions.grid(row=2, column=0, sticky="ew", pady=(12, 0))
        tk.Button(
            third_actions,
            text="Сформировать протокол",
            command=self._show_protocol_preview,
            background=COLORS["accent"],
            foreground="#0B1220",
            activebackground=COLORS["accent_hover"],
            activeforeground="#0B1220",
            borderwidth=0,
            relief="flat",
            font=("Segoe UI", 9, "bold"),
            padx=18,
            pady=9,
            cursor="hand2",
        ).pack(side="right", padx=(8, 0))
        tk.Button(
            third_actions,
            text="Вернуться к задачам приложения",
            command=lambda: self._show_protocol_step("appendix"),
            background=COLORS["surface_alt"],
            foreground=COLORS["text"],
            activebackground=COLORS["border"],
            activeforeground=COLORS["text"],
            borderwidth=0,
            relief="flat",
            font=("Segoe UI", 9),
            padx=18,
            pady=9,
            cursor="hand2",
        ).pack(side="right")

        preview_body = ttk.Frame(
            self.protocol_step_preview,
            style="Surface.TFrame",
        )
        preview_body.grid(row=0, column=0, sticky="nsew")
        preview_body.rowconfigure(0, weight=1)
        preview_body.columnconfigure(0, weight=1)
        preview_body.rowconfigure(0, weight=1)
        self.protocol_preview_canvas = tk.Canvas(
            preview_body,
            background=COLORS["surface"],
            highlightthickness=0,
            borderwidth=0,
        )
        self.protocol_preview_canvas.grid(row=0, column=0, sticky="nsew")
        preview_scrollbar = ttk.Scrollbar(
            preview_body,
            orient="vertical",
            command=self.protocol_preview_canvas.yview,
            style="FieldNote.Vertical.TScrollbar",
        )
        preview_scrollbar.grid(row=0, column=1, sticky="ns")
        preview_horizontal_scrollbar = ttk.Scrollbar(
            preview_body,
            orient="horizontal",
            command=self.protocol_preview_canvas.xview,
            style="TScrollbar",
        )
        preview_horizontal_scrollbar.grid(
            row=1,
            column=0,
            sticky="ew",
        )
        preview_horizontal_scrollbar.grid_remove()
        self.protocol_preview_horizontal_scrollbar = (
            preview_horizontal_scrollbar
        )
        self.protocol_preview_canvas.configure(
            xscrollcommand=preview_horizontal_scrollbar.set,
            yscrollcommand=preview_scrollbar.set,
        )
        self.protocol_preview_base_page_width = round(
            self.winfo_fpixels("210m")
        )
        self.protocol_preview_page_width = (
            self.protocol_preview_base_page_width
        )
        self.protocol_preview_zoom = 1.0
        self.protocol_preview_base_page_margin = round(
            self.winfo_fpixels(f"{PROTOCOL_PAGE_MARGIN_MM}m")
        )
        self.protocol_preview_page_margin = (
            self.protocol_preview_base_page_margin
        )
        document = tk.Frame(
            self.protocol_preview_canvas,
            background=PROTOCOL_PREVIEW_BACKGROUND,
            padx=self.protocol_preview_page_margin,
            pady=self.protocol_preview_page_margin,
        )
        self.protocol_preview_document = document
        self.protocol_preview_window = self.protocol_preview_canvas.create_window(
            (0, 0),
            window=document,
            anchor="nw",
        )
        document.bind(
            "<Configure>",
            lambda _event: self.after_idle(
                self._update_protocol_preview_scrollregion
            ),
        )
        self.protocol_preview_canvas.bind(
            "<Configure>",
            self._resize_protocol_preview_canvas,
        )
        document.columnconfigure(0, weight=1)
        self.protocol_preview_labels = []
        self.protocol_preview_table_labels = []

        def add_preview_label(row, font, grid_pady=(0, 8), **options):
            label = tk.Label(
                document,
                text="",
                background=PROTOCOL_PREVIEW_BACKGROUND,
                foreground=PROTOCOL_PREVIEW_FOREGROUND,
                font=font,
                wraplength=900,
                **options,
            )
            label._protocol_preview_base_font = font
            label.grid(row=row, column=0, sticky="ew", pady=grid_pady)
            self.protocol_preview_labels.append(label)
            return label

        self.protocol_preview_organization_name = add_preview_label(
            0,
            ("Times New Roman", 15, "bold"),
            justify="center",
            padx=0,
            pady=0,
            grid_pady=(0, 1),
        )
        self.protocol_preview_short_name = add_preview_label(
            1,
            ("Times New Roman", 14, "bold"),
            justify="center",
            padx=0,
            pady=0,
            grid_pady=(1, 1),
        )
        tk.Frame(
            document,
            height=1,
            background=PROTOCOL_PREVIEW_FOREGROUND,
        ).grid(row=2, column=0, sticky="ew", pady=(1, 0))
        self.protocol_preview_address = add_preview_label(
            3,
            ("Times New Roman", 8),
            justify="center",
            padx=0,
            pady=0,
            grid_pady=(0, 0),
        )
        self.protocol_preview_requisites = add_preview_label(
            4,
            ("Times New Roman", 8),
            justify="center",
            padx=0,
            pady=0,
            grid_pady=(0, 0),
        )
        self.protocol_preview_title = add_preview_label(
            6,
            ("Times New Roman", 13, "bold"),
            justify="center",
            grid_pady=(24, 8),
        )
        date_number_row = tk.Frame(
            document,
            background=PROTOCOL_PREVIEW_BACKGROUND,
        )
        date_number_row.grid(row=7, column=0, sticky="ew", pady=(12, 4))
        date_number_row.columnconfigure(0, weight=1)
        date_number_row.columnconfigure(1, weight=1)
        self.protocol_preview_date = tk.Label(
            date_number_row,
            text="",
            background=PROTOCOL_PREVIEW_BACKGROUND,
            foreground=PROTOCOL_PREVIEW_FOREGROUND,
            font=("Times New Roman", 11, "bold"),
            anchor="w",
        )
        self.protocol_preview_date._protocol_preview_base_font = (
            "Times New Roman",
            11,
            "bold",
        )
        self.protocol_preview_date.grid(row=0, column=0, sticky="w")
        self.protocol_preview_number = tk.Label(
            date_number_row,
            text="",
            background=PROTOCOL_PREVIEW_BACKGROUND,
            foreground=PROTOCOL_PREVIEW_FOREGROUND,
            font=("Times New Roman", 11, "bold"),
            anchor="e",
        )
        self.protocol_preview_number._protocol_preview_base_font = (
            "Times New Roman",
            11,
            "bold",
        )
        self.protocol_preview_number.grid(row=0, column=1, sticky="e")
        self.protocol_preview_city = add_preview_label(
            8,
            ("Times New Roman", 10),
            justify="center",
        )
        self.protocol_preview_meeting_text = JustifiedParagraph(
            document,
            ("Times New Roman", 10),
        )
        self.protocol_preview_meeting_text.grid(
            row=9,
            column=0,
            sticky="ew",
            pady=(12, 0),
        )
        self.protocol_preview_basis_title = add_preview_label(
            10,
            ("Times New Roman", 10, "bold"),
            justify="left",
            anchor="w",
            grid_pady=(12, 4),
        )
        self.protocol_preview_basis_table = tk.Frame(
            document,
            background=PROTOCOL_PREVIEW_BACKGROUND,
        )
        self.protocol_preview_basis_table.grid(
            row=11,
            column=0,
            sticky="ew",
            pady=(0, 8),
        )
        self.protocol_preview_basis_table_labels = []
        for column, weight in enumerate((6, 30, 35, 13, 16)):
            self.protocol_preview_basis_table.columnconfigure(
                column,
                weight=weight,
                uniform="protocol_preview_basis_columns",
            )
        self.protocol_preview_responsible_people = add_preview_label(
            12,
            ("Times New Roman", 10),
            justify="left",
            anchor="w",
            grid_pady=(12, 4),
        )
        self.protocol_preview_resolution_title = add_preview_label(
            13,
            ("Times New Roman", 10, "bold"),
            justify="left",
            anchor="w",
            grid_pady=(12, 4),
        )
        self.protocol_preview_table = tk.Frame(
            document,
            background=PROTOCOL_PREVIEW_BACKGROUND,
        )
        self.protocol_preview_table.grid(
            row=14,
            column=0,
            sticky="ew",
            pady=(0, 8),
        )
        for column, weight in enumerate((7, 36, 40, 17)):
            self.protocol_preview_table.columnconfigure(
                column,
                weight=weight,
                uniform="protocol_preview_columns",
            )
        appendix_document = tk.Frame(
            self.protocol_preview_canvas,
            background=PROTOCOL_PREVIEW_BACKGROUND,
            padx=self.protocol_preview_page_margin,
            pady=self.protocol_preview_page_margin,
        )
        self.protocol_preview_appendix_document = appendix_document
        self.protocol_preview_appendix_window = None
        appendix_document.columnconfigure(0, weight=1)

        def add_appendix_header_label(
            row,
            font,
            grid_pady=(0, 8),
            **options,
        ):
            label = tk.Label(
                appendix_document,
                text="",
                background=PROTOCOL_PREVIEW_BACKGROUND,
                foreground=PROTOCOL_PREVIEW_FOREGROUND,
                font=font,
                wraplength=900,
                **options,
            )
            label._protocol_preview_base_font = font
            label.grid(
                row=row,
                column=0,
                sticky="ew",
                pady=grid_pady,
            )
            self.protocol_preview_labels.append(label)
            return label

        self.protocol_preview_appendix_organization_name = (
            add_appendix_header_label(
                0,
                ("Times New Roman", 15, "bold"),
                justify="center",
                padx=0,
                pady=0,
                grid_pady=(0, 1),
            )
        )
        self.protocol_preview_appendix_short_name = (
            add_appendix_header_label(
                1,
                ("Times New Roman", 14, "bold"),
                justify="center",
                padx=0,
                pady=0,
                grid_pady=(1, 1),
            )
        )
        tk.Frame(
            appendix_document,
            height=1,
            background=PROTOCOL_PREVIEW_FOREGROUND,
        ).grid(row=2, column=0, sticky="ew", pady=(1, 0))
        self.protocol_preview_appendix_address = add_appendix_header_label(
            3,
            ("Times New Roman", 8),
            justify="center",
            padx=0,
            pady=0,
            grid_pady=(0, 0),
        )
        self.protocol_preview_appendix_requisites = (
            add_appendix_header_label(
                4,
                ("Times New Roman", 8),
                justify="center",
                padx=0,
                pady=0,
                grid_pady=(0, 0),
            )
        )
        self.protocol_preview_appendix_title_header = (
            add_appendix_header_label(
                6,
                ("Times New Roman", 13, "bold"),
                justify="center",
                grid_pady=(24, 8),
            )
        )
        appendix_date_number_row = tk.Frame(
            appendix_document,
            background=PROTOCOL_PREVIEW_BACKGROUND,
        )
        appendix_date_number_row.grid(
            row=7,
            column=0,
            sticky="ew",
            pady=12,
        )
        self.protocol_preview_appendix_date_number_row = (
            appendix_date_number_row
        )
        appendix_date_number_row.columnconfigure(0, weight=1)
        appendix_date_number_row.columnconfigure(1, weight=1)
        self.protocol_preview_appendix_date = tk.Label(
            appendix_date_number_row,
            text="",
            background=PROTOCOL_PREVIEW_BACKGROUND,
            foreground=PROTOCOL_PREVIEW_FOREGROUND,
            font=("Times New Roman", 11, "bold"),
            anchor="w",
        )
        self.protocol_preview_appendix_date._protocol_preview_base_font = (
            "Times New Roman",
            11,
            "bold",
        )
        self.protocol_preview_appendix_date.grid(
            row=0,
            column=0,
            sticky="w",
        )
        self.protocol_preview_appendix_number = tk.Label(
            appendix_date_number_row,
            text="",
            background=PROTOCOL_PREVIEW_BACKGROUND,
            foreground=PROTOCOL_PREVIEW_FOREGROUND,
            font=("Times New Roman", 11, "bold"),
            anchor="e",
        )
        self.protocol_preview_appendix_number._protocol_preview_base_font = (
            "Times New Roman",
            11,
            "bold",
        )
        self.protocol_preview_appendix_number.grid(
            row=0,
            column=1,
            sticky="e",
        )
        self.protocol_preview_appendix_city = add_appendix_header_label(
            8,
            ("Times New Roman", 10),
            justify="center",
        )
        self.protocol_preview_appendix_meeting_text = JustifiedParagraph(
            appendix_document,
            ("Times New Roman", 10),
        )
        self.protocol_preview_appendix_meeting_text.grid(
            row=9,
            column=0,
            sticky="ew",
            pady=(12, 0),
        )
        self.protocol_preview_appendix_responsible_people = (
            add_appendix_header_label(
                10,
                ("Times New Roman", 10),
                justify="left",
                anchor="w",
                grid_pady=(12, 4),
            )
        )
        self.protocol_preview_appendix_resolution_title = (
            add_appendix_header_label(
                11,
                ("Times New Roman", 10, "bold"),
                justify="left",
                anchor="w",
                grid_pady=(12, 4),
            )
        )
        self.protocol_preview_appendix_title = add_appendix_header_label(
            12,
            ("Times New Roman", 10, "bold"),
            justify="left",
            anchor="w",
            grid_pady=(round(self.winfo_fpixels("21p")), 4),
        )
        self.protocol_preview_appendix_table = tk.Frame(
            appendix_document,
            background=PROTOCOL_PREVIEW_BACKGROUND,
        )
        self.protocol_preview_appendix_table.grid(
            row=13,
            column=0,
            sticky="ew",
            pady=(0, 8),
        )
        self.protocol_preview_appendix_column_weights = (
            PROTOCOL_TASK_TABLE_WIDTHS
        )
        for column, weight in enumerate(
            self.protocol_preview_appendix_column_weights
        ):
            self.protocol_preview_appendix_table.columnconfigure(
                column,
                weight=weight,
                uniform="protocol_preview_appendix_columns",
            )
        self.protocol_preview_appendix_table_labels = []
        appendix_document.bind(
            "<Configure>",
            lambda _event: self.after_idle(
                self._update_protocol_preview_scrollregion
            ),
        )
        self.protocol_preview_permanent_note = add_preview_label(
            15,
            ("Times New Roman", 10),
            justify="left",
            anchor="w",
            grid_pady=(0, 8),
        )
        self.protocol_preview_absence_text = add_preview_label(
            16,
            ("Times New Roman", 10),
            justify="left",
            anchor="w",
            grid_pady=(0, 4),
        )
        self.protocol_preview_contract_text = JustifiedParagraph(
            document,
            ("Times New Roman", 10),
        )
        self.protocol_preview_contract_text.grid(
            row=17,
            column=0,
            sticky="ew",
            pady=(0, 8),
        )
        self.protocol_preview_object_signatures = tk.Frame(
            document,
            background=PROTOCOL_PREVIEW_BACKGROUND,
        )
        self.protocol_preview_object_signatures.grid(
            row=18,
            column=0,
            sticky="ew",
            pady=(0, 6),
        )
        self.protocol_preview_acknowledgment_title = add_preview_label(
            19,
            ("Times New Roman", 10, "bold"),
            justify="left",
            anchor="w",
            grid_pady=(0, 1),
        )
        self.protocol_preview_acknowledgments = tk.Frame(
            document,
            background=PROTOCOL_PREVIEW_BACKGROUND,
        )
        for column in (0, 1):
            self.protocol_preview_acknowledgments.columnconfigure(
                column,
                weight=1,
                uniform="protocol_acknowledgment_columns",
            )
        self.protocol_preview_acknowledgments.grid(
            row=20,
            column=0,
            sticky="ew",
        )
        self.protocol_preview_acknowledgment_labels = []
        document.bind("<Configure>", self._resize_protocol_preview_labels)
        preview_actions = ttk.Frame(
            self.protocol_step_preview,
            style="Surface.TFrame",
        )
        preview_actions.grid(row=1, column=0, sticky="ew", pady=(12, 0))
        self.protocol_preview_back_button = tk.Button(
            preview_actions,
            text="Вернуться к предыдущему шагу",
            command=lambda: self._show_protocol_step("attendance"),
            background=COLORS["surface_alt"],
            foreground=COLORS["text"],
            activebackground=COLORS["border"],
            activeforeground=COLORS["text"],
            borderwidth=0,
            relief="flat",
            font=("Segoe UI", 9),
            padx=18,
            pady=9,
            cursor="hand2",
        )
        self.protocol_preview_back_button.pack(side="right")
        self.protocol_preview_export_button = tk.Button(
            preview_actions,
            text="Экспортировать",
            command=self._export_current_protocol,
            background=COLORS["surface_alt"],
            foreground=COLORS["text"],
            activebackground=COLORS["border"],
            activeforeground=COLORS["text"],
            borderwidth=0,
            relief="flat",
            font=("Segoe UI", 9),
            padx=18,
            pady=9,
            cursor="hand2",
        )
        self.protocol_preview_export_button.pack(side="right", padx=(8, 0))
        self.protocol_preview_analytics_button = tk.Button(
            preview_actions,
            text="Аналитика",
            command=lambda: self._show_page("protocol_analytics"),
            background=COLORS["surface_alt"],
            foreground=COLORS["text"],
            activebackground=COLORS["border"],
            activeforeground=COLORS["text"],
            borderwidth=0,
            relief="flat",
            font=("Segoe UI", 9),
            padx=18,
            pady=9,
            cursor="hand2",
        )
        self.protocol_preview_analytics_button.pack(
            side="right",
            padx=(8, 0),
        )
        self.protocol_preview_telegram_button = tk.Button(
            preview_actions,
            text="Отправить аналитику в Telegram",
            command=self._send_protocol_analytics_to_telegram,
            background="#229ED9",
            foreground="#FFFFFF",
            activebackground="#1C8FC4",
            activeforeground="#FFFFFF",
            borderwidth=0,
            relief="flat",
            font=("Segoe UI", 9, "bold"),
            padx=18,
            pady=9,
            cursor="hand2",
        )
        self.protocol_preview_confirm_button = tk.Button(
            preview_actions,
            text="Опубликовать",
            command=self._confirm_protocol,
            background=COLORS["accent"],
            foreground="#0B1220",
            activebackground=COLORS["accent_hover"],
            activeforeground="#0B1220",
            borderwidth=0,
            relief="flat",
            font=("Segoe UI", 9, "bold"),
            padx=18,
            pady=9,
            cursor="hand2",
        )
        self.protocol_preview_confirm_button.pack(
            side="right",
            padx=(8, 0),
        )

        self.protocol_absent_organizations = set()
        self._render_protocol_attendance()
        self._show_protocol_step("general")
        page.grid_remove()
        return page

    def _load_protocol_organizations(self):
        with sqlite3.connect(DB_PATH) as connection:
            contractors = connection.execute(
                """
                SELECT id, inn, organization_name, director_full_name,
                       director_basis, contract_number, contract_date,
                       contract_subject, is_our_organization
                FROM contractors
                """
            ).fetchall()
            responsible_people = connection.execute(
                """
                SELECT contractor_id, full_name, authority_document
                FROM contractor_responsible_persons
                ORDER BY contractor_id, sort_order, id
                """
            ).fetchall()
            additional_contracts = connection.execute(
                """
                SELECT contractor_id, contract_number, contract_date,
                       contract_subject
                FROM contractor_contracts
                ORDER BY contractor_id, sort_order, id
                """
            ).fetchall()

        contractors.sort(key=self._contractor_sort_key)
        people_by_contractor = {}
        authority_by_contractor = {}
        for contractor_id, full_name, authority_document in responsible_people:
            if full_name.strip():
                people_by_contractor.setdefault(contractor_id, []).append(
                    full_name.strip()
                )
                if authority_document.strip():
                    authority_by_contractor.setdefault(
                        contractor_id, {}
                    )[full_name.strip()] = authority_document.strip()
        contracts_by_contractor = {}
        for contractor_id, number, date, subject in additional_contracts:
            if number or date or subject:
                contracts_by_contractor.setdefault(contractor_id, []).append(
                    (number, date, subject)
                )

        organizations = {}
        for row in contractors:
            (
                contractor_id,
                inn,
                name,
                director_name,
                director_basis,
                contract_number,
                contract_date,
                contract_subject,
                is_our_organization,
            ) = row
            if not name.strip():
                continue
            contracts = []
            if (
                not is_our_organization
                and (contract_number or contract_date or contract_subject)
            ):
                contracts.append(
                    (contract_number, contract_date, contract_subject)
                )
            if not is_our_organization:
                contracts.extend(
                    contracts_by_contractor.get(contractor_id, [])
                )
            people = []
            if director_name.strip():
                people.append(director_name.strip())
                if director_basis.strip():
                    authority_by_contractor.setdefault(
                        contractor_id, {}
                    )[director_name.strip()] = director_basis.strip()
            people.extend(people_by_contractor.get(contractor_id, []))
            contracts = list(dict.fromkeys(contracts))
            formatted_contracts = [
                (
                    self._format_protocol_contract(*contract),
                    str(contract[2] or "").strip(),
                )
                for contract in contracts
            ]
            organizations[name] = {
                "inn": inn,
                "people": list(dict.fromkeys(people)),
                "authority_documents": authority_by_contractor.get(
                    contractor_id, {}
                ),
                "contracts": [
                    formatted for formatted, _subject in formatted_contracts
                ],
                "contract_subjects": dict(formatted_contracts),
                "is_our_organization": bool(is_our_organization),
            }
        return organizations

    @staticmethod
    def _format_protocol_contract(number, date, subject):
        summary = f"№{number}" if number else "№—"
        if date:
            summary += f" от {date}"
        if subject:
            summary += f" ({subject})"
        return summary

    def _add_protocol_row(self):
        row_frame = ttk.Frame(
            self.protocol_rows_frame,
            style="Surface.TFrame",
        )
        row_frame.grid(
            row=len(self.protocol_rows),
            column=0,
            sticky="ew",
            pady=(0, 6),
        )
        row_data = {
            "frame": row_frame,
            "organization_var": tk.StringVar(value=""),
            "responsible_var": tk.StringVar(value=""),
            "contract_var": tk.StringVar(value=""),
            "next_meeting_var": tk.BooleanVar(value=False),
        }

        cells = []
        column_weights = (1, 4, 3, 3, 3, 5)
        for column in range(6):
            row_frame.columnconfigure(
                column,
                weight=column_weights[column],
                uniform="protocol_columns",
            )
            cell = tk.Frame(
                row_frame,
                background=COLORS["surface"],
                highlightbackground=COLORS["border"],
                highlightthickness=1,
            )
            cell.grid(row=0, column=column, sticky="nsew")
            cells.append(cell)

        row_data["number_label"] = tk.Label(
            cells[0],
            text=str(len(self.protocol_rows) + 1),
            background=COLORS["surface"],
            foreground=COLORS["text"],
            font=("Segoe UI", 9),
            anchor="center",
        )
        row_data["number_label"].pack(
            fill="both",
            expand=True,
            padx=4,
            pady=4,
        )

        content_cell = cells[1]
        content_entry = tk.Text(
            content_cell,
            height=1,
            width=1,
            wrap="word",
            background=COLORS["surface_alt"],
            foreground=COLORS["text"],
            insertbackground=COLORS["text"],
            selectbackground=COLORS["accent"],
            selectforeground=COLORS["sidebar"],
            highlightbackground=COLORS["surface"],
            highlightcolor=COLORS["accent"],
            highlightthickness=1,
            borderwidth=0,
            padx=8,
            pady=7,
            font=("Segoe UI", 9),
        )
        content_entry.pack(
            side="left",
            fill="both",
            expand=True,
            padx=(4, 0),
            pady=4,
        )
        row_data["content_entry"] = content_entry
        tk.Button(
            content_cell,
            text="×",
            command=lambda current=row_data:
            self._remove_protocol_row(current),
            background=COLORS["surface_alt"],
            foreground="#FCA5A5",
            activebackground=COLORS["border"],
            activeforeground="#FECACA",
            borderwidth=0,
            relief="flat",
            font=("Segoe UI", 10),
            padx=5,
            pady=4,
            cursor="hand2",
        ).pack(side="right", padx=4, pady=4)
        self._bind_paste(
            content_entry,
            lambda widget: self._schedule_text_resize(widget),
        )
        content_entry.bind(
            "<KeyRelease>",
            lambda _event, widget=content_entry:
            self._schedule_text_resize(widget),
            add="+",
        )
        content_entry.bind(
            "<Configure>",
            lambda _event, widget=content_entry:
            self._schedule_text_resize(widget),
            add="+",
        )

        organization_combo = ttk.Combobox(
            cells[2],
            textvariable=row_data["organization_var"],
            values=tuple(self.protocol_organizations),
            style="Dark.TCombobox",
            width=12,
        )
        organization_combo.pack(fill="x", padx=4, pady=4)
        row_data["organization_combo"] = organization_combo
        self._bind_protocol_combobox_popup(organization_combo)
        organization_combo.bind(
            "<<ComboboxSelected>>",
            lambda _event, current=row_data:
            self._on_protocol_organization_selected(current),
        )
        organization_combo.bind(
            "<KeyRelease>",
            lambda _event, current=row_data:
            self._on_protocol_organization_typed(current),
        )

        responsible_combo = ttk.Combobox(
            cells[3],
            textvariable=row_data["responsible_var"],
            values=(),
            state="readonly",
            style="Dark.TCombobox",
            width=12,
        )
        responsible_combo.pack(fill="x", padx=4, pady=4)
        row_data["responsible_combo"] = responsible_combo
        self._bind_protocol_combobox_popup(responsible_combo)
        self._bind_paste(responsible_combo, lambda _widget: None)

        due_date_field = ttk.Frame(cells[4], style="Surface.TFrame")
        due_date_field.pack(fill="x", padx=4, pady=(4, 0))
        due_date_entry = ttk.Entry(due_date_field, style="Dark.TEntry")
        due_date_entry.pack(side="left", fill="x", expand=True)
        self._set_protocol_date_placeholder(
            due_date_entry,
            "ДД/ММ/ГГГГ",
        )
        self._bind_date_picker(due_date_entry)
        row_data["due_date_entry"] = due_date_entry

        tk.Checkbutton(
            cells[4],
            text="Следующее совещание",
            variable=row_data["next_meeting_var"],
            command=lambda current=row_data:
            self._set_protocol_due_date_to_next_meeting(current),
            background=COLORS["surface"],
            foreground=COLORS["text"],
            activebackground=COLORS["surface"],
            activeforeground=COLORS["text"],
            selectcolor=COLORS["surface_alt"],
            font=("Segoe UI", 8),
            cursor="hand2",
            wraplength=90,
            justify="left",
        ).pack(anchor="w", padx=5, pady=(0, 4))
        due_date_entry.bind(
            "<KeyRelease>",
            lambda _event, current=row_data:
            current["next_meeting_var"].set(False),
            add="+",
        )
        due_date_entry.bind(
            "<<DateSelected>>",
            lambda _event, current=row_data:
            current["next_meeting_var"].set(False),
        )

        contract_combo = ttk.Combobox(
            cells[5],
            textvariable=row_data["contract_var"],
            values=(),
            state="readonly",
            style="Dark.TCombobox",
            width=12,
        )
        contract_combo.pack(fill="x", padx=4, pady=4)
        row_data["contract_combo"] = contract_combo
        self._bind_protocol_combobox_popup(contract_combo)
        self._bind_paste(contract_combo, lambda _widget: None)

        self._bind_paste(
            organization_combo,
            lambda _widget, current=row_data:
            self._on_protocol_organization_typed(current),
        )

        self.protocol_rows.append(row_data)
        self._update_protocol_table_scrollregion()
        self.after_idle(lambda: self.protocol_canvas.yview_moveto(1.0))

    def _add_protocol_appendix_row(self):
        row_frame = ttk.Frame(
            self.protocol_appendix_rows_frame,
            style="Surface.TFrame",
        )
        row_frame.grid(
            row=len(self.protocol_appendix_rows),
            column=0,
            sticky="ew",
            pady=(0, 6),
        )
        row_data = {
            "frame": row_frame,
            "selected_contractors": set(),
            "responsible_by_contractor": {
                name: organization["people"][0]
                for name, organization in self.protocol_organizations.items()
                if len(organization["people"]) == 1
            },
            "contractor_checkboxes": {},
            "contractor_vars": {},
            "responsible_combos": {},
            "selection_confirm_button": None,
            "all_contractors_var": tk.BooleanVar(value=False),
        }

        cells = []
        column_weights = (1, 6, 4)
        for column, weight in enumerate(column_weights):
            row_frame.columnconfigure(
                column,
                weight=weight,
                uniform="protocol_appendix_columns",
            )
            cell = tk.Frame(
                row_frame,
                background=COLORS["surface"],
                highlightbackground=COLORS["border"],
                highlightthickness=1,
            )
            cell.grid(row=0, column=column, sticky="nsew")
            cells.append(cell)

        row_data["number_label"] = tk.Label(
            cells[0],
            text=str(len(self.protocol_appendix_rows) + 1),
            background=COLORS["surface"],
            foreground=COLORS["text"],
            font=("Segoe UI", 9),
            anchor="center",
        )
        row_data["number_label"].pack(
            fill="both",
            expand=True,
            padx=4,
            pady=4,
        )

        content_cell = cells[1]
        content_entry = tk.Text(
            content_cell,
            height=1,
            width=1,
            wrap="word",
            background=COLORS["surface_alt"],
            foreground=COLORS["text"],
            insertbackground=COLORS["text"],
            selectbackground=COLORS["accent"],
            selectforeground=COLORS["sidebar"],
            highlightbackground=COLORS["surface"],
            highlightcolor=COLORS["accent"],
            highlightthickness=1,
            borderwidth=0,
            padx=8,
            pady=7,
            font=("Segoe UI", 9),
        )
        content_entry.pack(
            side="left",
            fill="both",
            expand=True,
            padx=(4, 0),
            pady=4,
        )
        row_data["content_entry"] = content_entry
        tk.Button(
            content_cell,
            text="×",
            command=lambda current=row_data:
            self._remove_protocol_appendix_row(current),
            background=COLORS["surface_alt"],
            foreground="#FCA5A5",
            activebackground=COLORS["border"],
            activeforeground="#FECACA",
            borderwidth=0,
            relief="flat",
            font=("Segoe UI", 10),
            padx=5,
            pady=4,
            cursor="hand2",
        ).pack(side="right", padx=4, pady=4)
        self._bind_paste(
            content_entry,
            lambda widget: self._schedule_text_resize(widget),
        )
        content_entry.bind(
            "<KeyRelease>",
            lambda _event, widget=content_entry:
            self._schedule_text_resize(widget),
            add="+",
        )
        content_entry.bind(
            "<Configure>",
            lambda _event, widget=content_entry:
            self._schedule_text_resize(widget),
            add="+",
        )

        contractor_controls = ttk.Frame(
            cells[2],
            style="Surface.TFrame",
        )
        contractor_controls.pack(fill="both", expand=True, padx=4, pady=4)
        contractors_button = tk.Button(
            contractor_controls,
            text="Выбрать подрядчиков",
            command=lambda current=row_data:
            self._open_protocol_appendix_contractor_selector(current),
            background=COLORS["surface_alt"],
            foreground=COLORS["text"],
            activebackground=COLORS["border"],
            activeforeground=COLORS["text"],
            borderwidth=0,
            relief="flat",
            font=("Segoe UI", 9),
            padx=8,
            pady=5,
            cursor="hand2",
        )
        contractors_button.pack(fill="x")
        row_data["contractors_button"] = contractors_button
        all_contractors_checkbox = tk.Checkbutton(
            contractor_controls,
            text="Всем подрядчикам",
            variable=row_data["all_contractors_var"],
            command=lambda current=row_data:
            self._toggle_protocol_appendix_all_contractors(current),
            background=COLORS["surface"],
            foreground=COLORS["text"],
            activebackground=COLORS["surface"],
            activeforeground=COLORS["text"],
            selectcolor=COLORS["surface_alt"],
            font=("Segoe UI", 8),
            cursor="hand2",
            anchor="w",
        )
        all_contractors_checkbox.pack(anchor="w", pady=(3, 0))
        row_data["all_contractors_checkbox"] = all_contractors_checkbox

        self.protocol_appendix_rows.append(row_data)
        self._update_protocol_appendix_contractor_label(row_data)
        self._update_protocol_appendix_scrollregion()
        self.after_idle(
            lambda: self.protocol_appendix_canvas.yview_moveto(1.0)
        )

    def _remove_protocol_appendix_row(self, row_data):
        row_data["frame"].destroy()
        self.protocol_appendix_rows.remove(row_data)
        for row_index, current in enumerate(self.protocol_appendix_rows):
            current["frame"].grid_configure(row=row_index)
            current["number_label"].configure(text=str(row_index + 1))
        self._update_protocol_appendix_scrollregion()

    def _load_protocol_basis_appendix_tasks(self, tasks):
        for row_data in self.protocol_appendix_rows:
            row_data["frame"].destroy()
        self.protocol_appendix_rows.clear()

        for task in tasks:
            self._add_protocol_appendix_row()
            row_data = self.protocol_appendix_rows[-1]
            row_data["content_entry"].insert(
                "1.0",
                str(task.get("content") or ""),
            )
            self._schedule_text_resize(row_data["content_entry"])
            all_contractors = bool(task.get("all_contractors"))
            row_data["all_contractors_var"].set(all_contractors)
            for contractor in task.get("contractors", []):
                if isinstance(contractor, dict):
                    name = str(
                        contractor.get("organization") or ""
                    ).strip()
                    responsible_person = str(
                        contractor.get("responsible_person") or ""
                    ).strip()
                else:
                    name = contractor.strip()
                    responsible_person = ""
                if name not in self.protocol_organizations:
                    continue
                row_data["selected_contractors"].add(name)
                if responsible_person:
                    row_data["responsible_by_contractor"][
                        name
                    ] = responsible_person

            if all_contractors:
                self._toggle_protocol_appendix_all_contractors(row_data)
            else:
                self._update_protocol_appendix_contractor_label(row_data)

        if not tasks:
            self._add_protocol_appendix_row()
        self.after_idle(
            lambda: self.protocol_appendix_canvas.yview_moveto(0)
        )

    def _update_protocol_appendix_contractor_label(self, row_data):
        self._refresh_protocol_appendix_all_checkbox_state(row_data)
        if row_data["all_contractors_var"].get():
            label = "Все подрядчики"
        else:
            selected = row_data["selected_contractors"].intersection(
                self.protocol_organizations
            )
            row_data["selected_contractors"] = selected
            label = (
                f"Подрядчиков: {len(selected)}"
                if selected
                else "Выбрать подрядчиков"
            )
        row_data["contractors_button"].configure(text=label)

    def _update_protocol_appendix_selection_confirmation(self, row_data):
        button = row_data.get("selection_confirm_button")
        if button is None:
            return
        selected = row_data["selected_contractors"].intersection(
            self.protocol_organizations
        )
        can_confirm = all(
            row_data["responsible_by_contractor"].get(name, "")
            in self.protocol_organizations[name]["people"]
            for name in selected
        )
        button.configure(state="normal" if can_confirm else "disabled")

    def _refresh_protocol_appendix_all_checkbox_state(self, row_data):
        checkbox = row_data.get("all_contractors_checkbox")
        if checkbox is None:
            return
        checkbox.configure(
            state="normal" if self.protocol_organizations else "disabled"
        )
        if not self.protocol_organizations:
            row_data["all_contractors_var"].set(False)

    def _toggle_protocol_appendix_all_contractors(self, row_data):
        all_contractors = row_data["all_contractors_var"].get()
        if all_contractors:
            row_data["selected_contractors"].clear()
        for name, checkbox in row_data["contractor_checkboxes"].items():
            checkbox.configure(
                state="disabled" if all_contractors else "normal"
            )
            row_data["contractor_vars"][name].set(
                all_contractors
                or name in row_data["selected_contractors"]
            )
        self._update_protocol_appendix_selection_confirmation(row_data)
        self._update_protocol_appendix_contractor_label(row_data)

    def _set_protocol_appendix_contractor(
        self,
        row_data,
        contractor_name,
        selected,
    ):
        if contractor_name not in self.protocol_organizations:
            return
        if selected:
            row_data["selected_contractors"].add(contractor_name)
        else:
            row_data["selected_contractors"].discard(contractor_name)

    def _on_protocol_appendix_contractor_toggle(
        self,
        row_data,
        contractor_name,
        selected_var,
    ):
        selected = selected_var.get()
        if selected:
            row_data["all_contractors_var"].set(False)
        self._set_protocol_appendix_contractor(
            row_data,
            contractor_name,
            selected,
        )
        self._update_protocol_appendix_selection_confirmation(row_data)
        self._update_protocol_appendix_contractor_label(row_data)

    def _set_protocol_appendix_responsible(
        self,
        row_data,
        contractor_name,
        responsible_person,
    ):
        responsible_person = responsible_person.strip()
        if responsible_person:
            row_data["responsible_by_contractor"][
                contractor_name
            ] = responsible_person
        else:
            row_data["responsible_by_contractor"].pop(
                contractor_name,
                None,
            )
            row_data["selected_contractors"].discard(contractor_name)
            contractor_var = row_data["contractor_vars"].get(
                contractor_name
            )
            if contractor_var is not None:
                contractor_var.set(False)
        checkbox = row_data["contractor_checkboxes"].get(contractor_name)
        if checkbox is not None:
            checkbox.configure(
                state=(
                    "disabled"
                    if row_data["all_contractors_var"].get()
                    else "normal"
                )
            )
        self._update_protocol_appendix_selection_confirmation(row_data)
        self._refresh_protocol_appendix_all_checkbox_state(row_data)

    def _open_protocol_appendix_contractor_selector(self, row_data):
        existing_popup = getattr(
            self,
            "protocol_appendix_selector_popup",
            None,
        )
        if existing_popup is not None and existing_popup.winfo_exists():
            existing_popup.lift()
            existing_popup.focus_set()
            return

        contractor_names = tuple(self.protocol_organizations)
        anchor = row_data["contractors_button"]
        work_area = self._get_monitor_work_area(anchor)
        available_width = work_area[2] - work_area[0]
        list_width = max(260, min(520, available_width - 48))

        popup = tk.Toplevel(self)
        popup.wm_overrideredirect(True)
        popup.configure(background=COLORS["border"])
        popup.transient(self)
        popup.columnconfigure(0, weight=1)
        self.protocol_appendix_selector_popup = popup
        row_data["contractor_checkboxes"] = {}
        row_data["contractor_vars"] = {}
        row_data["responsible_combos"] = {}

        def close_popup():
            if popup.winfo_exists():
                if popup.grab_current() is popup:
                    popup.grab_release()
                popup.destroy()
            row_data["selection_confirm_button"] = None
            if self.protocol_appendix_selector_popup is popup:
                self.protocol_appendix_selector_popup = None

        popup.protocol("WM_DELETE_WINDOW", close_popup)
        popup.bind("<Escape>", lambda _event: close_popup())

        shell = tk.Frame(
            popup,
            background=COLORS["border"],
            padx=1,
            pady=1,
        )
        shell.grid(row=0, column=0, sticky="nsew")
        shell.columnconfigure(0, weight=1)
        content = tk.Frame(
            shell,
            background=COLORS["surface"],
            padx=14,
            pady=12,
        )
        content.grid(row=0, column=0, sticky="nsew")
        content.columnconfigure(0, weight=1)

        title_bar = tk.Frame(content, background=COLORS["surface"])
        title_bar.grid(row=0, column=0, sticky="ew", pady=(0, 10))
        title_bar.columnconfigure(0, weight=1)
        tk.Label(
            title_bar,
            text="Выбор подрядчиков",
            background=COLORS["surface"],
            foreground=COLORS["text"],
            font=("Segoe UI", 10, "bold"),
            anchor="w",
        ).grid(row=0, column=0, sticky="w")
        tk.Button(
            title_bar,
            text="×",
            command=close_popup,
            background=COLORS["surface_alt"],
            foreground=COLORS["text"],
            activebackground=COLORS["border"],
            activeforeground=COLORS["text"],
            borderwidth=0,
            relief="flat",
            font=("Segoe UI", 11),
            padx=7,
            pady=1,
            cursor="hand2",
        ).grid(row=0, column=1, sticky="e")

        drag_position = {"x": 0, "y": 0}

        def start_popup_drag(event):
            drag_position["x"] = event.x_root - popup.winfo_x()
            drag_position["y"] = event.y_root - popup.winfo_y()

        def drag_popup(event):
            popup.geometry(
                f"+{event.x_root - drag_position['x']}+"
                f"{event.y_root - drag_position['y']}"
            )

        for drag_widget in (title_bar, title_bar.winfo_children()[0]):
            drag_widget.bind("<ButtonPress-1>", start_popup_drag)
            drag_widget.bind("<B1-Motion>", drag_popup)

        tk.Label(
            content,
            text="Выберите организации и ответственных лиц",
            background=COLORS["surface"],
            foreground=COLORS["muted"],
            font=("Segoe UI", 9),
            anchor="w",
            justify="left",
            wraplength=list_width,
        ).grid(row=1, column=0, sticky="ew", pady=(0, 8))

        list_container = tk.Frame(
            content,
            background=COLORS["surface"],
        )
        list_container.grid(row=2, column=0, sticky="nsew")
        list_container.columnconfigure(0, weight=1)
        list_container.rowconfigure(0, weight=1)
        list_height = min(260, max(72, len(contractor_names) * 40))
        contractor_canvas = tk.Canvas(
            list_container,
            width=list_width,
            height=list_height,
            background=COLORS["surface"],
            highlightthickness=0,
            borderwidth=0,
        )
        contractor_canvas.grid(row=0, column=0, sticky="nsew")
        scrollbar = ttk.Scrollbar(
            list_container,
            orient="vertical",
            command=contractor_canvas.yview,
            style="FieldNote.Vertical.TScrollbar",
        )
        scrollbar.grid(row=0, column=1, sticky="ns")
        contractor_canvas.configure(yscrollcommand=scrollbar.set)
        options = ttk.Frame(contractor_canvas, style="Surface.TFrame")
        options_window = contractor_canvas.create_window(
            (0, 0),
            window=options,
            anchor="nw",
        )
        options.bind(
            "<Configure>",
            lambda _event: contractor_canvas.configure(
                scrollregion=contractor_canvas.bbox("all")
            ),
        )
        contractor_canvas.bind(
            "<Configure>",
            lambda event: contractor_canvas.itemconfigure(
                options_window,
                width=event.width,
            ),
        )

        if contractor_names:
            all_contractors = row_data["all_contractors_var"].get()
            for index, name in enumerate(contractor_names):
                organization = self.protocol_organizations[name]
                people = organization["people"]
                selected = all_contractors or (
                    name in row_data["selected_contractors"]
                )
                responsible_person = row_data[
                    "responsible_by_contractor"
                ].get(name, "")
                if responsible_person not in people:
                    responsible_person = (
                        people[0]
                        if len(people) == 1
                        else ""
                    )
                if responsible_person:
                    row_data["responsible_by_contractor"][
                        name
                    ] = responsible_person

                option_row = ttk.Frame(options, style="Surface.TFrame")
                option_row.grid(
                    row=index,
                    column=0,
                    sticky="ew",
                    padx=4,
                    pady=2,
                )
                option_row.columnconfigure(0, weight=1)
                selected_var = tk.BooleanVar(
                    value=selected
                )
                row_data["contractor_vars"][name] = selected_var
                responsible_combo = None
                if people:
                    responsible_var = tk.StringVar(
                        value=responsible_person
                    )
                    responsible_combo = ttk.Combobox(
                        option_row,
                        textvariable=responsible_var,
                        values=people,
                        state="readonly",
                        style="Dark.TCombobox",
                        width=24,
                    )
                    row_data["responsible_combos"][name] = (
                        responsible_combo
                    )
                    responsible_combo.grid(
                        row=0,
                        column=1,
                        sticky="e",
                        padx=(8, 0),
                    )
                    responsible_combo.bind(
                        "<<ComboboxSelected>>",
                        lambda _event,
                        current_row=row_data,
                        current_name=name,
                        current_var=responsible_var:
                        self._set_protocol_appendix_responsible(
                            current_row,
                            current_name,
                            current_var.get(),
                        ),
                    )
                    self._bind_protocol_combobox_popup(responsible_combo)
                else:
                    tk.Label(
                        option_row,
                        text="Нет ответственных в справочнике",
                        background=COLORS["surface"],
                        foreground=COLORS["muted"],
                        font=("Segoe UI", 8),
                        anchor="w",
                    ).grid(
                        row=0,
                        column=1,
                        sticky="e",
                        padx=(8, 0),
                    )

                contractor_checkbox = tk.Checkbutton(
                    option_row,
                    text=name,
                    variable=selected_var,
                    command=lambda current_name=name,
                    current_var=selected_var,
                    current_row=row_data:
                    self._on_protocol_appendix_contractor_toggle(
                        current_row,
                        current_name,
                        current_var,
                    ),
                    background=COLORS["surface"],
                    foreground=COLORS["text"],
                    activebackground=COLORS["surface"],
                    activeforeground=COLORS["text"],
                    selectcolor=COLORS["surface_alt"],
                    font=("Segoe UI", 9),
                    cursor="hand2",
                    justify="left",
                    anchor="w",
                    wraplength=max(120, list_width - 260),
                    state="disabled" if all_contractors else "normal",
                )
                contractor_checkbox.grid(
                    row=0,
                    column=0,
                    sticky="ew",
                )
                row_data["contractor_checkboxes"][name] = (
                    contractor_checkbox
                )

                def scroll_option(event, canvas=contractor_canvas):
                    if getattr(event, "num", None) == 4:
                        units = -1
                    elif getattr(event, "num", None) == 5:
                        units = 1
                    else:
                        units = -int(event.delta / 120)
                    canvas.yview_scroll(units, "units")
                    return "break"

                option_row.bind("<MouseWheel>", scroll_option)
                option_row.bind("<Button-4>", scroll_option)
                option_row.bind("<Button-5>", scroll_option)
                for child in option_row.winfo_children():
                    child.bind("<MouseWheel>", scroll_option, add="+")
                    child.bind("<Button-4>", scroll_option, add="+")
                    child.bind("<Button-5>", scroll_option, add="+")
            options.columnconfigure(0, weight=1)
        else:
            tk.Label(
                options,
                text="В справочнике пока нет подрядчиков.",
                background=COLORS["surface"],
                foreground=COLORS["muted"],
                font=("Segoe UI", 9),
                anchor="w",
                padx=8,
                pady=8,
            ).grid(row=0, column=0, sticky="ew")
            options.columnconfigure(0, weight=1)

        def confirm_selection():
            for name in row_data["selected_contractors"].intersection(
                self.protocol_organizations
            ):
                responsible_person = row_data[
                    "responsible_by_contractor"
                ].get(name, "").strip()
                if responsible_person not in self.protocol_organizations[
                    name
                ]["people"]:
                    messagebox.showwarning(
                        "Не выбрано ответственное лицо",
                        (
                            "Выберите ответственное лицо для организации "
                            f"«{name}»."
                        ),
                        parent=popup,
                    )
                    responsible_combo = row_data[
                        "responsible_combos"
                    ].get(name)
                    if responsible_combo is not None:
                        responsible_combo.focus_set()
                    return
            close_popup()

        selection_confirm_button = tk.Button(
            content,
            text="Готово",
            command=confirm_selection,
            background=COLORS["accent"],
            foreground="#0B1220",
            activebackground=COLORS["accent_hover"],
            activeforeground="#0B1220",
            borderwidth=0,
            relief="flat",
            font=("Segoe UI", 9, "bold"),
            padx=14,
            pady=7,
            cursor="hand2",
        )
        selection_confirm_button.grid(
            row=3,
            column=0,
            sticky="e",
            pady=(10, 0),
        )
        row_data["selection_confirm_button"] = selection_confirm_button
        self._update_protocol_appendix_selection_confirmation(row_data)
        popup.update_idletasks()
        requested_height = popup.winfo_reqheight()
        requested_list_height = contractor_canvas.winfo_reqheight()
        available_height = work_area[3] - work_area[1]
        fixed_height = requested_height - requested_list_height
        max_list_height = max(48, available_height - fixed_height)
        if requested_list_height > max_list_height:
            contractor_canvas.configure(height=max_list_height)
            popup.update_idletasks()

        popup_width = min(popup.winfo_reqwidth(), available_width)
        popup_height = min(
            popup.winfo_reqheight(),
            available_height,
        )
        popup.geometry(f"{popup_width}x{popup_height}")
        popup.lift()
        self._place_popup_near_widget(
            popup,
            anchor,
            anchor.winfo_rootx(),
            anchor.winfo_rooty() + anchor.winfo_height(),
            popup_width,
            popup_height,
        )
        popup.focus_set()

    def _resize_protocol_appendix_table(self, event):
        self.protocol_appendix_canvas.itemconfigure(
            self.protocol_appendix_rows_window,
            width=event.width,
        )
        self._update_protocol_appendix_scrollregion()

    def _update_protocol_appendix_scrollregion(self):
        self.protocol_appendix_canvas.configure(
            scrollregion=self.protocol_appendix_canvas.bbox("all")
        )
        self.after_idle(
            lambda: self.after_idle(
                self._sync_protocol_appendix_scrollbar
            )
        )

    def _sync_protocol_appendix_scrollbar(self):
        bounds = self.protocol_appendix_canvas.bbox("all")
        canvas_height = self.protocol_appendix_canvas.winfo_height()
        needs_scrollbar = (
            bounds is not None and bounds[3] > canvas_height + 1
        )
        scrollbar_visible = bool(
            self.protocol_appendix_scrollbar.winfo_manager()
        )
        if needs_scrollbar != scrollbar_visible:
            if needs_scrollbar:
                self.protocol_appendix_scrollbar.grid(
                    row=0,
                    column=1,
                    sticky="ns",
                )
                self.protocol_appendix_header.grid_configure(
                    padx=(
                        0,
                        self.protocol_appendix_scrollbar.winfo_reqwidth(),
                    )
                )
            else:
                self.protocol_appendix_scrollbar.grid_remove()
                self.protocol_appendix_header.grid_configure(padx=0)
                self.protocol_appendix_canvas.yview_moveto(0)
            self.after_idle(self._align_protocol_appendix_columns)
        else:
            if not needs_scrollbar:
                self.protocol_appendix_canvas.yview_moveto(0)
            self._align_protocol_appendix_columns()

    def _align_protocol_appendix_columns(self):
        if self.protocol_appendix_rows:
            widths = [
                self.protocol_appendix_rows[0]["frame"].grid_bbox(column, 0)[2]
                for column in range(3)
            ]
            if not all(width > 0 for width in widths):
                widths = []
        else:
            widths = []
        if not widths:
            weights = (1, 6, 4)
            total_weight = sum(weights)
            total_width = self.protocol_appendix_canvas.winfo_width()
            widths = [
                total_width * weight // total_weight
                for weight in weights
            ]
            widths[-1] += total_width - sum(widths)
        for column, width in enumerate(widths):
            self.protocol_appendix_header.grid_columnconfigure(
                column,
                minsize=width,
                weight=0,
                uniform="",
            )
            self.protocol_appendix_header_labels[column].configure(
                wraplength=max(64, width - 24)
            )

    def _get_protocol_appendix_tasks(self):
        tasks = []
        for index, row_data in enumerate(self.protocol_appendix_rows):
            content = self._get_widget_value(
                row_data["content_entry"]
            ).strip()
            all_contractors = row_data["all_contractors_var"].get()
            selected = row_data["selected_contractors"].intersection(
                self.protocol_organizations
            )
            selected_names = [
                name
                for name in self.protocol_organizations
                if all_contractors or name in selected
            ]
            if not content and not selected_names and not all_contractors:
                continue
            tasks.append(
                {
                    "index": index,
                    "content": content,
                    "contractors": [
                        {
                            "organization": name,
                            "responsible_person": row_data[
                                "responsible_by_contractor"
                            ].get(name, ""),
                        }
                        for name in selected_names
                    ],
                    "all_contractors": all_contractors,
                }
            )
        return tasks

    def _validate_protocol_appendix_step(self):
        incomplete_rows = []
        first_invalid_widget = None
        has_tasks = False

        for row_number, row_data in enumerate(
            self.protocol_appendix_rows,
            start=1,
        ):
            content = self._get_widget_value(
                row_data["content_entry"]
            ).strip()
            all_contractors = row_data["all_contractors_var"].get()
            selected = row_data["selected_contractors"].intersection(
                self.protocol_organizations
            )
            selected_names = [
                name
                for name in self.protocol_organizations
                if all_contractors or name in selected
            ]
            if not content and not selected_names and not all_contractors:
                continue

            has_tasks = True
            missing_fields = []
            invalid_widget = None
            if not content:
                missing_fields.append("содержание поручения")
                invalid_widget = row_data["content_entry"]
            if not selected and not all_contractors:
                missing_fields.append("подрядчик или отметка «Всем подрядчикам»")
                invalid_widget = invalid_widget or row_data["contractors_button"]
            if all_contractors and not selected_names:
                missing_fields.append(
                    "организации в справочнике для назначения ответственных лиц"
                )
                invalid_widget = invalid_widget or row_data["contractors_button"]
            if not all_contractors:
                for name in selected_names:
                    responsible_person = row_data[
                        "responsible_by_contractor"
                    ].get(name, "").strip()
                    if responsible_person not in self.protocol_organizations[
                        name
                    ]["people"]:
                        missing_fields.append(
                            f"ответственное лицо для организации «{name}»"
                        )
                        invalid_widget = invalid_widget or row_data[
                            "contractors_button"
                        ]
            if missing_fields:
                incomplete_rows.append(
                    f"Строка {row_number}: {', '.join(missing_fields)}."
                )
                if first_invalid_widget is None:
                    first_invalid_widget = invalid_widget

        if incomplete_rows:
            messagebox.showwarning(
                "Заполните задачи приложения",
                "Перед переходом заполните все поля в строках:\n"
                + "\n".join(incomplete_rows),
                parent=self,
            )
            if first_invalid_widget is not None:
                first_invalid_widget.focus_set()
            return

        if not has_tasks and not messagebox.askyesno(
            "Приложение к протоколу",
            "Приложение к протоколу не будет создано, продолжить?",
            parent=self,
            yes_text="Продолжить",
            no_text="Отмена",
        ):
            return

        self._show_protocol_step("attendance")

    def _bind_protocol_combobox_popup(self, combobox):
        for sequence in ("<Button-1>", "<KeyPress-Down>"):
            combobox.bind(
                sequence,
                lambda _event, widget=combobox:
                self.after_idle(
                    lambda: self._style_protocol_combobox_popup(widget)
                ),
                add="+",
            )
        for sequence in ("<MouseWheel>", "<Button-4>", "<Button-5>"):
            combobox.bind(sequence, self._on_mousewheel, add="+")

    def _get_monitor_work_area(self, widget):
        from ctypes import wintypes

        class MonitorInfo(ctypes.Structure):
            _fields_ = [
                ("cbSize", wintypes.DWORD),
                ("rcMonitor", wintypes.RECT),
                ("rcWork", wintypes.RECT),
                ("dwFlags", wintypes.DWORD),
            ]

        user32 = ctypes.WinDLL("user32.dll", use_last_error=True)
        monitor_from_window = user32.MonitorFromWindow
        monitor_from_window.argtypes = [wintypes.HWND, wintypes.DWORD]
        monitor_from_window.restype = wintypes.HMONITOR
        monitor = monitor_from_window(
            wintypes.HWND(widget.winfo_id()),
            2,
        )
        if not monitor:
            raise ctypes.WinError(ctypes.get_last_error())

        monitor_info = MonitorInfo()
        monitor_info.cbSize = ctypes.sizeof(MonitorInfo)
        get_monitor_info = user32.GetMonitorInfoW
        get_monitor_info.argtypes = [
            wintypes.HMONITOR,
            ctypes.POINTER(MonitorInfo),
        ]
        get_monitor_info.restype = wintypes.BOOL
        if not get_monitor_info(monitor, ctypes.byref(monitor_info)):
            raise ctypes.WinError(ctypes.get_last_error())
        work_area = monitor_info.rcWork
        return (
            work_area.left,
            work_area.top,
            work_area.right,
            work_area.bottom,
        )

    def _place_popup_near_widget(
        self,
        popup,
        anchor,
        x,
        y,
        width,
        height,
    ):
        left, top, right, bottom = self._get_monitor_work_area(anchor)
        width = min(width, right - left)
        height = min(height, bottom - top)
        x = min(max(left, x), right - width)
        y = min(max(top, y), bottom - height)

        if isinstance(popup, tk.Misc):
            window_handle = popup.winfo_id()
        else:
            window_handle_text = str(self.tk.call("winfo", "id", popup))
            window_handle = (
                int(window_handle_text, 16)
                if window_handle_text.lower().startswith("0x")
                else int(window_handle_text)
            )
        from ctypes import wintypes

        user32 = ctypes.WinDLL("user32.dll", use_last_error=True)
        get_parent = user32.GetParent
        get_parent.argtypes = [wintypes.HWND]
        get_parent.restype = wintypes.HWND
        toplevel_handle = get_parent(wintypes.HWND(window_handle))
        if toplevel_handle:
            window_handle = int(toplevel_handle)
        set_window_pos = user32.SetWindowPos
        set_window_pos.argtypes = [
            wintypes.HWND,
            wintypes.HWND,
            ctypes.c_int,
            ctypes.c_int,
            ctypes.c_int,
            ctypes.c_int,
            wintypes.UINT,
        ]
        set_window_pos.restype = wintypes.BOOL
        if not set_window_pos(
            wintypes.HWND(window_handle),
            None,
            x,
            y,
            width,
            height,
            0x0004 | 0x0010,
        ):
            raise ctypes.WinError(ctypes.get_last_error())

    def _style_protocol_combobox_popup(self, combobox):
        if not combobox.winfo_exists():
            return
        try:
            popup = str(
                self.tk.call(
                    "ttk::combobox::PopdownWindow",
                    str(combobox),
                )
            )
        except tk.TclError:
            return

        values = tuple(combobox.cget("values"))
        popup_width = combobox.winfo_width()
        if values:
            dropdown_font = tkfont.Font(self, font=("Segoe UI", 9))
            popup_width = max(
                popup_width,
                max(dropdown_font.measure(str(value)) for value in values) + 40,
            )
        popup_height = int(self.tk.call("winfo", "height", popup))
        if popup_height < 1:
            popup_height = int(self.tk.call("winfo", "reqheight", popup))
        popup_x = combobox.winfo_rootx()
        popup_y = int(self.tk.call("winfo", "rooty", popup))
        work_area = self._get_monitor_work_area(combobox)
        monitor_left, monitor_right, monitor_bottom = (
            work_area[0],
            work_area[2],
            work_area[3],
        )
        popup_width = min(popup_width, monitor_right - monitor_left)
        if popup_y + popup_height > monitor_bottom:
            popup_y = combobox.winfo_rooty() - popup_height
        self.tk.call("wm", "geometry", popup, f"{popup_width}x{popup_height}")
        self._place_popup_near_widget(
            popup,
            combobox,
            popup_x,
            popup_y,
            popup_width,
            popup_height,
        )

        pending = [popup]
        while pending:
            widget_path = pending.pop()
            widget_class = self.tk.call("winfo", "class", widget_path)
            if widget_class == "Listbox":
                self.tk.call(
                    widget_path,
                    "configure",
                    "-background", COLORS["surface_alt"],
                    "-foreground", COLORS["text"],
                    "-selectbackground", COLORS["accent"],
                    "-selectforeground", "#0B1220",
                    "-font", ("Segoe UI", 9),
                    "-highlightbackground", COLORS["border"],
                    "-highlightcolor", COLORS["accent"],
                    "-borderwidth", 0,
                )
            elif widget_class == "TScrollbar":
                self.tk.call(
                    widget_path,
                    "configure",
                    "-style",
                    "FieldNote.Vertical.TScrollbar",
                )
            elif widget_class == "Scrollbar":
                self.tk.call(
                    widget_path,
                    "configure",
                    "-background", COLORS["surface_alt"],
                    "-activebackground", COLORS["accent"],
                    "-troughcolor", COLORS["window"],
                    "-highlightbackground", COLORS["border"],
                    "-highlightcolor", COLORS["accent"],
                    "-highlightthickness", 0,
                    "-borderwidth", 0,
                    "-relief", "flat",
                    "-width", 12,
                )
            pending.extend(
                self.tk.splitlist(
                    self.tk.call("winfo", "children", widget_path)
                )
            )

    def _on_protocol_organization_selected(self, row_data):
        row_data["organization_combo"].configure(
            values=tuple(self.protocol_organizations)
        )
        self._protocol_organization_changed(row_data)

    def _on_protocol_organization_typed(self, row_data):
        query = row_data["organization_var"].get().strip().casefold()
        names = tuple(self.protocol_organizations)
        matches = (
            tuple(name for name in names if query in name.casefold())
            if query
            else names
        )
        row_data["organization_combo"].configure(values=matches)
        self._protocol_organization_changed(row_data)

    def _filter_protocol_combobox_options(self, combobox, options):
        query = combobox.get().strip().casefold()
        options = tuple(options)
        matches = (
            tuple(
                option
                for option in options
                if query in str(option).casefold()
            )
            if query
            else options
        )
        combobox.configure(values=matches)

    def _bind_protocol_combobox_search(self, combobox, get_options):
        combobox.bind(
            "<KeyRelease>",
            lambda _event:
            self._filter_protocol_combobox_options(
                combobox,
                get_options(),
            ),
            add="+",
        )
        combobox.bind(
            "<<ComboboxSelected>>",
            lambda _event:
            combobox.configure(values=tuple(get_options())),
            add="+",
        )

    def _protocol_organization_changed(self, row_data, preserve_selection=False):
        organization_name = row_data["organization_var"].get()
        organization = self.protocol_organizations.get(organization_name)
        is_manual_basis_task = (
            row_data.get("manual_organization_combo") is not None
        )
        previous_person = row_data["responsible_var"].get()
        previous_contract = row_data["contract_var"].get()
        if not organization:
            row_data["responsible_var"].set("")
            row_data["responsible_combo"].configure(
                values=(),
                state="readonly",
            )
            row_data["contract_var"].set("")
            row_data["contract_combo"].configure(
                values=(),
                state="readonly",
            )
            if not row_data["contract_combo"].winfo_manager():
                row_data["contract_combo"].pack(
                    fill="x",
                    padx=4,
                    pady=4,
                )
            self._sort_protocol_basis_tasks_for_step_two()
            return

        people = organization["people"]
        row_data["responsible_combo"].configure(
            values=people,
            state="normal" if is_manual_basis_task else "readonly",
        )
        responsible_person = (
            previous_person
            if preserve_selection and previous_person in people
            else ""
        )
        if not responsible_person and len(people) == 1:
            responsible_person = people[0]
        row_data["responsible_var"].set(responsible_person)

        contracts = organization["contracts"]
        row_data["contract_combo"].configure(
            state=(
                "disabled"
                if organization["is_our_organization"]
                else "normal" if is_manual_basis_task else "readonly"
            ),
        )
        row_data["contract_combo"].configure(values=contracts)
        if organization["is_our_organization"]:
            row_data["contract_var"].set("")
            row_data["contract_combo"].pack_forget()
        else:
            if not row_data["contract_combo"].winfo_manager():
                row_data["contract_combo"].pack(
                    fill="x",
                    padx=4,
                    pady=4,
                )
        if not organization["is_our_organization"] and len(contracts) == 1:
            row_data["contract_var"].set(contracts[0])
        elif preserve_selection and previous_contract in contracts:
            row_data["contract_var"].set(previous_contract)
        else:
            row_data["contract_var"].set("")
        self._sort_protocol_basis_tasks_for_step_two()

    def _refresh_protocol_organizations(self):
        self.protocol_organizations = self._load_protocol_organizations()
        names = tuple(self.protocol_organizations)
        for row_data in self.protocol_rows:
            row_data["organization_combo"].configure(values=names)
            if row_data["organization_var"].get() not in names:
                row_data["organization_var"].set("")
            self._protocol_organization_changed(
                row_data,
                preserve_selection=True,
            )
        for row_data in getattr(self, "protocol_appendix_rows", []):
            row_data["selected_contractors"].intersection_update(names)
            self._update_protocol_appendix_contractor_label(row_data)
        for row_data in getattr(self, "protocol_basis_task_row_data", []):
            organization_combo = row_data.get(
                "manual_organization_combo"
            )
            if organization_combo is None:
                continue
            organization_combo.configure(values=names)
            organization_name = row_data["organization_var"].get()
            if organization_name not in names:
                row_data["organization_var"].set(
                    names[0] if len(names) == 1 else ""
                )
            self._protocol_organization_changed(
                row_data,
                preserve_selection=True,
            )
        self._render_protocol_attendance()

    def _set_protocol_due_date_to_next_meeting(self, row_data):
        if not row_data["next_meeting_var"].get():
            return
        next_meeting_date = self._get_protocol_date_value(
            self.next_meeting_date_entry
        )
        if not next_meeting_date:
            row_data["next_meeting_var"].set(False)
            messagebox.showwarning(
                "Дата следующего совещания",
                "Укажите дату в формате ДД/ММ/ГГГГ или ДД.ММ.ГГГГ "
                "на первом шаге.",
                parent=self,
            )
            return
        due_date_entry = row_data["due_date_entry"]
        due_date_entry.delete(0, tk.END)
        due_date_entry.insert(0, next_meeting_date)
        due_date_entry.configure(foreground=COLORS["text"])

    def _validate_protocol_step_two(self):
        incomplete_rows = []
        first_invalid_widget = None
        has_task = False

        for row_number, row_data in enumerate(self.protocol_rows, start=1):
            content = self._get_widget_value(
                row_data["content_entry"]
            ).strip()
            organization_name = row_data["organization_var"].get().strip()
            responsible_person = row_data["responsible_var"].get().strip()
            due_date_raw = row_data["due_date_entry"].get().strip()
            if due_date_raw == getattr(
                row_data["due_date_entry"],
                "_protocol_placeholder",
                None,
            ):
                due_date_raw = ""
            due_date = self._get_protocol_date_value(
                row_data["due_date_entry"]
            )
            contract = row_data["contract_var"].get().strip()
            if not any(
                (content, organization_name, responsible_person, due_date_raw, contract)
            ):
                continue

            has_task = True
            organization = self.protocol_organizations.get(organization_name)
            missing_fields = []
            invalid_widget = None
            if not content:
                missing_fields.append("содержание поручения")
                invalid_widget = invalid_widget or row_data["content_entry"]
            if not organization:
                missing_fields.append("организация из справочника")
                invalid_widget = invalid_widget or row_data["organization_combo"]
            if not responsible_person:
                missing_fields.append("ответственное лицо")
                invalid_widget = invalid_widget or row_data["responsible_combo"]
            if not due_date:
                missing_fields.append(
                    "срок выполнения в формате ДД/ММ/ГГГГ или ДД.ММ.ГГГГ"
                )
                invalid_widget = invalid_widget or row_data["due_date_entry"]
            if organization and not organization["is_our_organization"] and not contract:
                missing_fields.append("договор подряда")
                invalid_widget = invalid_widget or row_data["contract_combo"]

            if missing_fields:
                incomplete_rows.append(
                    f"Строка {row_number}: {', '.join(missing_fields)}."
                )
                if first_invalid_widget is None:
                    first_invalid_widget = invalid_widget

        if not has_task:
            if self._has_protocol_basis():
                if messagebox.askyesno(
                    "Новые поручения отсутствуют",
                    "Новые задачи не созданы. Вы уверены, что хотите "
                    "продолжить?",
                    parent=self,
                    yes_text="Продолжить",
                    no_text="Отмена",
                ):
                    self._show_protocol_step("appendix")
                return

            messagebox.showwarning(
                "Не заполнены поручения",
                "Добавьте и заполните хотя бы одно поручение перед переходом "
                "к следующему шагу.",
                parent=self,
            )
            if self.protocol_rows:
                self.protocol_rows[0]["content_entry"].focus_set()
            return

        if incomplete_rows:
            messagebox.showwarning(
                "Заполните поручения",
                "Перед переходом заполните все поля в поручениях:\n"
                + "\n".join(incomplete_rows),
                parent=self,
            )
            if first_invalid_widget is not None:
                first_invalid_widget.focus_set()
            return

        self._show_protocol_step("appendix")

    @staticmethod
    def _get_protocol_date_value(entry):
        value = entry.get().strip()
        if not value or value == getattr(entry, "_protocol_placeholder", None):
            return ""
        if not FieldNoteApp._validate_contract_date(value):
            return ""
        date_format = "%d/%m/%Y" if "/" in value else "%d.%m.%Y"
        return datetime.strptime(value, date_format).strftime("%d/%m/%Y")

    def _remove_protocol_row(self, row_data):
        row_data["frame"].destroy()
        self.protocol_rows.remove(row_data)
        for row_index, current in enumerate(self.protocol_rows):
            current["frame"].grid_configure(row=row_index)
            current["number_label"].configure(text=str(row_index + 1))
        self._update_protocol_table_scrollregion()

    def _sort_protocol_items(
        self,
        items,
        organization_getter,
        is_complete_getter=None,
    ):
        mode = self.protocol_task_sort_var.get()
        counts = {}
        for item in items:
            organization = organization_getter(item).strip()
            if organization:
                counts[organization] = counts.get(organization, 0) + 1

        def organization_key(organization):
            if organization:
                return self._contractor_sort_key((0, "", organization))
            return self._contractor_sort_key((0, "", ""))

        def sort_key(item):
            organization = organization_getter(item).strip()
            count = counts.get(organization, 0)
            empty_group = 1 if not organization else 0
            if mode == "По убыванию количества задач":
                organization_order = (
                    empty_group,
                    -count,
                    organization_key(organization),
                )
            elif mode == "По возрастанию количества задач":
                organization_order = (
                    empty_group,
                    count,
                    organization_key(organization),
                )
            else:
                organization_order = (
                    empty_group,
                    organization_key(organization),
                )
            if is_complete_getter is not None:
                return (is_complete_getter(item), *organization_order)
            return organization_order

        return sorted(items, key=sort_key)

    def _sort_protocol_task_dicts(self, tasks):
        if not isinstance(tasks, list):
            return tasks
        counts = {}
        for task in tasks:
            organization = str(task.get("organization") or "").strip()
            if organization:
                counts[organization] = counts.get(organization, 0) + 1

        mode = self.protocol_task_sort_var.get()

        def sort_key(task):
            organization = str(task.get("organization") or "").strip()
            organization_key = (
                self._contractor_sort_key((0, "", organization))
            )
            empty_group = 1 if not organization else 0
            if mode == "По убыванию количества задач":
                return (
                    empty_group,
                    -counts.get(organization, 0),
                    organization_key,
                )
            if mode == "По возрастанию количества задач":
                return (
                    empty_group,
                    counts.get(organization, 0),
                    organization_key,
                )
            return (empty_group, organization_key)

        return sorted(tasks, key=sort_key)

    def _sort_protocol_basis_tasks_for_step_two(self):
        rows = getattr(self, "protocol_basis_task_row_data", [])
        if not rows:
            return
        sorted_rows = self._sort_protocol_items(
            rows,
            self._get_protocol_basis_row_organization,
        )
        rows[:] = sorted_rows
        for row_data in rows:
            row_data["frame"].grid_forget()
        for row_index, row_data in enumerate(rows):
            row_data["frame"].grid_configure(row=row_index)
            row_data["frame"].grid(
                row=row_index,
                column=0,
                sticky="ew",
                pady=(0, 6),
            )
            row_data["number_label"].configure(text=str(row_index + 1))
        self._update_protocol_basis_task_scrollregion()

    def _is_protocol_basis_task_complete(self, row_data):
        status = row_data["status_var"].get()
        if status not in (
            "Выполнено",
            "Не выполнено",
            "В работе",
            "На проверке",
        ):
            return False
        return status in ("Выполнено", "На проверке") or bool(
            self._get_protocol_date_value(row_data["new_due_date_entry"])
        )

    @staticmethod
    def _get_protocol_basis_row_organization(row_data):
        task = row_data.get("task")
        if isinstance(task, dict):
            return str(task.get("organization") or "").strip()
        organization_var = row_data.get("organization_var")
        if organization_var is not None:
            return str(organization_var.get() or "").strip()
        return ""

    def _resize_protocol_table(self, event):
        self.protocol_canvas.itemconfigure(
            self.protocol_rows_window,
            width=event.width,
        )
        self._update_protocol_table_scrollregion()

    def _update_protocol_table_scrollregion(self):
        self.protocol_canvas.configure(
            scrollregion=self.protocol_canvas.bbox("all")
        )
        self.after_idle(
            lambda: self.after_idle(self._sync_protocol_table_scrollbar)
        )

    def _sync_protocol_table_scrollbar(self):
        bounds = self.protocol_canvas.bbox("all")
        canvas_height = self.protocol_canvas.winfo_height()
        needs_scrollbar = bounds is not None and bounds[3] > canvas_height + 1
        scrollbar_visible = bool(self.protocol_scrollbar.winfo_manager())
        if needs_scrollbar != scrollbar_visible:
            if needs_scrollbar:
                self.protocol_scrollbar.grid(row=0, column=1, sticky="ns")
                self.protocol_table_header.grid_configure(padx=(0, 12))
            else:
                self.protocol_scrollbar.grid_remove()
                self.protocol_table_header.grid_configure(padx=0)
                self.protocol_canvas.yview_moveto(0)
            self.after_idle(self._align_protocol_table_columns)
        else:
            if not needs_scrollbar:
                self.protocol_canvas.yview_moveto(0)
            self._align_protocol_table_columns()

    def _align_protocol_table_columns(self):
        if not hasattr(self, "protocol_table_header"):
            return
        if self.protocol_rows:
            widths = [
                self.protocol_rows[0]["frame"].grid_bbox(column, 0)[2]
                for column in range(6)
            ]
            if not all(width > 0 for width in widths):
                widths = []
        else:
            widths = []
        if not widths:
            column_weights = (1, 4, 3, 3, 3, 5)
            total_weight = sum(column_weights)
            total_width = self.protocol_canvas.winfo_width()
            widths = [
                total_width * weight // total_weight
                for weight in column_weights
            ]
            widths[-1] += total_width - sum(widths)
        for column in range(6):
            column_width = widths[column]
            self.protocol_table_header.grid_columnconfigure(
                column,
                minsize=column_width,
                weight=0,
                uniform="",
            )
            self.protocol_table_header_labels[column].configure(
                wraplength=max(64, column_width - 24)
            )

    def _set_protocol_date_placeholder(self, entry, placeholder):
        entry.insert(0, placeholder)
        entry.configure(foreground=COLORS["muted"])
        entry._protocol_placeholder = placeholder
        entry.bind(
            "<FocusIn>",
            lambda _event, widget=entry: self._clear_protocol_date_placeholder(
                widget
            ),
        )
        entry.bind(
            "<FocusOut>",
            lambda _event, widget=entry: self._restore_protocol_date_placeholder(
                widget
            ),
        )

    @staticmethod
    def _clear_protocol_date_placeholder(entry):
        if entry.get() == entry._protocol_placeholder:
            entry.delete(0, tk.END)
            entry.configure(foreground=COLORS["text"])

    @staticmethod
    def _restore_protocol_date_placeholder(entry):
        if not entry.get():
            entry.insert(0, entry._protocol_placeholder)
            entry.configure(foreground=COLORS["muted"])

    def _set_protocol_organization_absent(self, organization_name, is_absent):
        if is_absent:
            self.protocol_absent_organizations.add(organization_name)
        else:
            self.protocol_absent_organizations.discard(organization_name)
        self._render_protocol_attendance()

    def _render_protocol_attendance(self):
        organization_names = tuple(self.protocol_organizations)
        self.protocol_absent_organizations.intersection_update(
            organization_names
        )
        for rows_frame in (
            self.protocol_present_rows,
            self.protocol_absent_rows,
        ):
            for widget in rows_frame.winfo_children():
                widget.destroy()

        if not organization_names:
            ttk.Label(
                self.protocol_present_rows,
                text="Добавьте организации в справочник подрядчиков.",
                style="EmptyText.TLabel",
                wraplength=420,
                justify="left",
            ).grid(row=0, column=0, sticky="w", padx=12, pady=12)
            return

        present_names = [
            name
            for name in organization_names
            if name not in self.protocol_absent_organizations
        ]
        absent_names = [
            name
            for name in organization_names
            if name in self.protocol_absent_organizations
        ]
        for rows_frame, names, is_absent in (
            (self.protocol_present_rows, present_names, True),
            (self.protocol_absent_rows, absent_names, False),
        ):
            if not names:
                ttk.Label(
                    rows_frame,
                    text="Нет организаций",
                    style="EmptyText.TLabel",
                ).grid(row=0, column=0, sticky="w", padx=12, pady=12)
                continue
            for row, name in enumerate(names):
                selected = tk.BooleanVar(value=not is_absent)
                tk.Checkbutton(
                    rows_frame,
                    text=name,
                    variable=selected,
                    command=lambda current=name, value=selected:
                    self._set_protocol_organization_absent(
                        current,
                        value.get(),
                    ),
                    background=COLORS["surface"],
                    foreground=COLORS["text"],
                    activebackground=COLORS["surface"],
                    activeforeground=COLORS["text"],
                    selectcolor=COLORS["surface_alt"],
                    font=("Segoe UI", 9),
                    cursor="hand2",
                    anchor="w",
                    justify="left",
                    wraplength=430,
                ).grid(
                    row=row,
                    column=0,
                    sticky="ew",
                    padx=8,
                    pady=3,
                )
            rows_frame.columnconfigure(0, weight=1)

    def _set_protocol_date_today(self):
        if not self.protocol_today_var.get():
            return
        self._clear_protocol_date_placeholder(self.protocol_date_entry)
        self.protocol_date_entry.delete(0, tk.END)
        self.protocol_date_entry.insert(
            0,
            datetime.now().strftime("%d/%m/%Y"),
        )
        self.protocol_date_entry.configure(foreground=COLORS["text"])

    def _validate_protocol_step_one(self):
        incomplete_fields = []
        first_invalid_widget = None

        if not self.protocol_number_entry.get().strip():
            incomplete_fields.append("номер протокола")
            first_invalid_widget = self.protocol_number_entry
        if self._is_manual_protocol_basis_enabled():
            if not self.protocol_previous_number_entry.get().strip():
                incomplete_fields.append("номер прошлого протокола")
                if first_invalid_widget is None:
                    first_invalid_widget = self.protocol_previous_number_entry
            if not self._get_protocol_date_value(
                self.protocol_previous_date_entry
            ):
                incomplete_fields.append(
                    "дату прошлого протокола в формате ДД/ММ/ГГГГ "
                    "или ДД.ММ.ГГГГ"
                )
                if first_invalid_widget is None:
                    first_invalid_widget = self.protocol_previous_date_entry
        if not self._get_protocol_date_value(self.protocol_date_entry):
            incomplete_fields.append(
                "дату протокола в формате ДД/ММ/ГГГГ или ДД.ММ.ГГГГ"
            )
            if first_invalid_widget is None:
                first_invalid_widget = self.protocol_date_entry
        if not self._get_protocol_date_value(self.next_meeting_date_entry):
            incomplete_fields.append(
                "дату следующего совещания в формате ДД/ММ/ГГГГ "
                "или ДД.ММ.ГГГГ"
            )
            if first_invalid_widget is None:
                first_invalid_widget = self.next_meeting_date_entry

        try:
            meeting_hour = int(self.meeting_hour_var.get().strip())
            meeting_minute = int(self.meeting_minute_var.get().strip())
            valid_meeting_time = (
                0 <= meeting_hour <= 23
                and 0 <= meeting_minute <= 59
            )
        except ValueError:
            valid_meeting_time = False

        if not valid_meeting_time:
            incomplete_fields.append("корректное время совещания")
            if first_invalid_widget is None:
                first_invalid_widget = self.meeting_hour_spinbox

        if incomplete_fields:
            messagebox.showwarning(
                "Заполните общие данные",
                "Перед переходом заполните все поля первого шага:\n"
                + "\n".join(
                    f"• {field}" for field in incomplete_fields
                ),
                parent=self,
            )
            if first_invalid_widget is not None:
                first_invalid_widget.focus_set()
            return

        if self._is_manual_protocol_basis_enabled():
            self.protocol_basis_number = (
                self.protocol_previous_number_entry.get().strip()
            )
            self.protocol_basis_date = self._get_protocol_date_value(
                self.protocol_previous_date_entry
            ).replace("/", ".")
        self._show_protocol_step(
            "basis_tasks"
            if self._has_protocol_basis()
            else "current_tasks"
        )

    def _is_manual_protocol_basis_enabled(self):
        return (
            self.protocol_basis_snapshot is None
            and self.protocol_manual_basis_var.get()
        )

    def _has_protocol_basis(self):
        return (
            self.protocol_basis_snapshot is not None
            or self._is_manual_protocol_basis_enabled()
        )

    def _toggle_protocol_manual_basis(self):
        manual_mode = self.protocol_manual_basis_var.get()
        if manual_mode:
            self.protocol_manual_basis_fields.grid()
            self.protocol_basis_task_manual_mode = True
            self.protocol_task_sort_frame.pack(side="right")
            self._render_protocol_basis_tasks(
                tasks=[{}],
                manual_mode=True,
            )
            return

        self.protocol_manual_basis_fields.grid_remove()
        self.protocol_previous_number_entry.delete(0, tk.END)
        self.protocol_previous_date_entry.delete(0, tk.END)
        self._restore_protocol_date_placeholder(
            self.protocol_previous_date_entry
        )
        self.protocol_basis_number = ""
        self.protocol_basis_date = ""
        self.protocol_basis_task_manual_mode = False
        self.protocol_manual_basis_add_button.pack_forget()
        self._render_protocol_basis_tasks(tasks=[], manual_mode=False)

    def _serialize_protocol_manual_basis_task(self, row_data):
        organization_name = row_data["organization_var"].get().strip()
        organization = self.protocol_organizations.get(organization_name)
        responsible_person = row_data["responsible_var"].get().strip()
        contract = row_data["contract_var"].get().strip()
        if not organization:
            organization_name = ""
            responsible_person = ""
            contract = ""
        else:
            if responsible_person not in organization["people"]:
                responsible_person = ""
            if (
                organization["is_our_organization"]
                or contract not in organization["contracts"]
            ):
                contract = ""
        return {
            "content": row_data["manual_content_text"].get(
                "1.0",
                "end-1c",
            ).strip(),
            "organization": organization_name,
            "responsible_person": responsible_person,
            "contract": contract,
            "due_date": self._get_protocol_date_value(
                row_data["original_due_date_entry"]
            ),
            "_entry_status": row_data["status_var"].get(),
            "_entry_new_due_date": self._get_protocol_date_value(
                row_data["new_due_date_entry"]
            ),
            "_entry_next_meeting": row_data["next_meeting_var"].get(),
        }

    def _add_protocol_manual_basis_task(self):
        scroll_position = self.protocol_basis_task_canvas.canvasy(0)
        self._protocol_basis_task_scroll_position = (
            scroll_position if scroll_position > 0 else None
        )
        tasks = [
            self._serialize_protocol_manual_basis_task(row_data)
            for row_data in self.protocol_basis_task_row_data
        ]
        tasks.append({})
        self._render_protocol_basis_tasks(
            tasks=tasks,
            manual_mode=True,
        )

    def _remove_protocol_manual_basis_task(self, row_data):
        tasks = [
            self._serialize_protocol_manual_basis_task(current)
            for current in self.protocol_basis_task_row_data
            if current is not row_data
        ]
        self._render_protocol_basis_tasks(
            tasks=tasks,
            manual_mode=True,
        )

    def _render_protocol_basis_tasks(self, tasks=None, manual_mode=None):
        if manual_mode is None:
            manual_mode = self._is_manual_protocol_basis_enabled()
        for widget in self.protocol_basis_task_rows.winfo_children():
            widget.destroy()
        self.protocol_basis_task_row_data = []

        if tasks is None:
            if manual_mode:
                tasks = [{}]
            else:
                tasks = [
                    *self.protocol_basis_snapshot.get("tasks", []),
                    *self.protocol_basis_snapshot.get("deferred_tasks", []),
                ]
        self.protocol_basis_task_manual_mode = manual_mode
        if manual_mode:
            self.protocol_manual_basis_add_button.pack(side="left")
        else:
            self.protocol_manual_basis_add_button.pack_forget()
        if not tasks:
            ttk.Label(
                self.protocol_basis_task_rows,
                text=(
                    "Добавьте задачу с помощью кнопки ниже."
                    if manual_mode
                    else "В выбранном протоколе нет задач "
                    "в разделе «ПОСТАНОВИЛИ»."
                ),
                style="EmptyText.TLabel",
            ).grid(row=0, column=0, sticky="w", padx=12, pady=12)
            self._update_protocol_basis_task_scrollregion()
            return

        column_weights = self.protocol_basis_task_column_weights
        initial_wraplengths = (80, 180, 180, 100, 100, 120)
        for row_number, raw_task in enumerate(tasks):
            task = dict(raw_task)
            initial_status = task.pop("_entry_status", "")
            initial_new_due_date = task.pop("_entry_new_due_date", "")
            initial_next_meeting = task.pop("_entry_next_meeting", False)
            row_frame = ttk.Frame(
                self.protocol_basis_task_rows,
                style="Surface.TFrame",
            )
            row_frame.grid(
                row=row_number,
                column=0,
                sticky="ew",
                pady=(0, 6),
            )
            for column, weight in enumerate(column_weights):
                row_frame.columnconfigure(
                    column,
                    weight=weight,
                )

            cells = []
            cell_labels = []
            organization_details = [
                str(task.get("organization") or "").strip(),
                str(task.get("responsible_person") or "").strip(),
                (
                    f"ИНН {task.get('organization_inn')}"
                    if task.get("organization_inn")
                    else ""
                ),
                str(task.get("contract") or "").strip(),
            ]
            if manual_mode:
                values = (
                    str(row_number + 1),
                    str(task.get("content") or ""),
                    "",
                    str(task.get("due_date") or ""),
                )
            else:
                values = (
                    str(row_number + 1),
                    str(task.get("content") or ""),
                    "\n".join(
                        value for value in organization_details if value
                    ),
                    str(
                        task.get("initial_due_date")
                        or task.get("due_date")
                        or ""
                    ),
                )
            manual_content_text = None
            manual_organization_var = None
            manual_organization_combo = None
            manual_responsible_combo = None
            manual_responsible_var = None
            manual_contract_combo = None
            manual_contract_var = None
            original_due_date_entry = None
            for column, value in enumerate(values):
                cell = tk.Frame(
                    row_frame,
                    background=COLORS["surface"],
                    highlightbackground=COLORS["border"],
                    highlightthickness=1,
                )
                cell.grid(row=0, column=column, sticky="nsew")
                if manual_mode and column == 1:
                    text_widget = tk.Text(
                        cell,
                        width=1,
                        height=3,
                        wrap=tk.WORD,
                        background=COLORS["surface"],
                        foreground=COLORS["text"],
                        insertbackground=COLORS["text"],
                        font=("Segoe UI", 9),
                        relief="flat",
                        borderwidth=0,
                        padx=6,
                        pady=6,
                    )
                    text_widget.pack(
                        side="left",
                        fill="both",
                        expand=True,
                        padx=(4, 0),
                        pady=4,
                    )
                    if value:
                        text_widget.insert("1.0", value)
                    manual_content_text = text_widget
                    self._bind_paste(
                        text_widget,
                        lambda widget:
                        self._schedule_text_resize(widget),
                    )
                    text_widget.bind(
                        "<KeyRelease>",
                        lambda _event, widget=text_widget:
                        self._schedule_text_resize(widget),
                        add="+",
                    )
                    label = None
                elif manual_mode and column == 2:
                    organization_name = str(
                        task.get("organization") or ""
                    ).strip()
                    if (
                        organization_name not in self.protocol_organizations
                        and len(self.protocol_organizations) == 1
                    ):
                        organization_name = next(
                            iter(self.protocol_organizations)
                        )
                    manual_organization_var = tk.StringVar(
                        value=organization_name
                    )
                    manual_organization_combo = ttk.Combobox(
                        cell,
                        textvariable=manual_organization_var,
                        values=tuple(self.protocol_organizations),
                        state="normal",
                        style="Dark.TCombobox",
                        width=18,
                    )
                    manual_organization_combo.pack(
                        fill="x",
                        padx=4,
                        pady=(4, 2),
                    )
                    manual_responsible_var = tk.StringVar(
                        value=str(task.get("responsible_person") or "")
                    )
                    manual_responsible_combo = ttk.Combobox(
                        cell,
                        textvariable=manual_responsible_var,
                        state="normal",
                        style="Dark.TCombobox",
                        width=18,
                    )
                    manual_responsible_combo.pack(
                        fill="x",
                        padx=4,
                        pady=2,
                    )
                    self._bind_protocol_combobox_popup(
                        manual_responsible_combo
                    )
                    self._bind_paste(
                        manual_responsible_combo,
                        lambda _widget: None,
                    )
                    manual_contract_var = tk.StringVar(
                        value=str(task.get("contract") or "")
                    )
                    manual_contract_combo = ttk.Combobox(
                        cell,
                        textvariable=manual_contract_var,
                        state="normal",
                        style="Dark.TCombobox",
                        width=18,
                    )
                    manual_contract_combo.pack(
                        fill="x",
                        padx=4,
                        pady=(2, 4),
                    )
                    self._bind_protocol_combobox_popup(
                        manual_organization_combo
                    )
                    self._bind_protocol_combobox_popup(
                        manual_contract_combo
                    )
                    self._bind_paste(
                        manual_organization_combo,
                        lambda _widget: None,
                    )
                    self._bind_paste(
                        manual_contract_combo,
                        lambda _widget: None,
                    )
                    label = None
                elif manual_mode and column == 3:
                    original_due_date_entry = ttk.Entry(
                        cell,
                        style="Dark.TEntry",
                        width=10,
                    )
                    original_due_date_entry.pack(
                        fill="x",
                        padx=4,
                        pady=4,
                    )
                    self._set_protocol_date_placeholder(
                        original_due_date_entry,
                        "ДД/ММ/ГГГГ",
                    )
                    self._bind_date_picker(original_due_date_entry)
                    due_date = value.replace(".", "/")
                    if due_date:
                        self._clear_protocol_date_placeholder(
                            original_due_date_entry
                        )
                        original_due_date_entry.insert(0, due_date)
                        original_due_date_entry.configure(
                            foreground=COLORS["text"]
                        )
                    label = None
                else:
                    if column == 1:
                        label = tk.Text(
                            cell,
                            height=2,
                            wrap=tk.WORD,
                            background=COLORS["surface"],
                            foreground=COLORS["text"],
                            selectbackground=COLORS["accent"],
                            selectforeground="#0B1220",
                            font=("Segoe UI", 9),
                            relief="flat",
                            borderwidth=0,
                            padx=8,
                            pady=8,
                            cursor="xterm",
                            exportselection=True,
                        )
                        label.insert("1.0", value)
                        label.configure(state="disabled")
                        label.bind(
                            "<Control-c>",
                            self._copy_selected_text,
                            add="+",
                        )
                        label.bind(
                            "<Control-C>",
                            self._copy_selected_text,
                            add="+",
                        )
                    else:
                        label = tk.Label(
                            cell,
                            text=value,
                            background=COLORS["surface"],
                            foreground=COLORS["text"],
                            font=("Segoe UI", 9),
                            justify="left" if column == 2 else "center",
                            anchor="w" if column == 2 else "center",
                            wraplength=initial_wraplengths[column],
                            padx=8,
                            pady=8,
                        )
                    label.pack(
                        fill="both",
                        expand=True,
                    )
                cells.append(cell)
                cell_labels.append(label)

            status_var = tk.StringVar(value=initial_status)
            status_options = (
                "Выполнено",
                "Не выполнено",
                "В работе",
                "На проверке",
            )
            status_cell = tk.Frame(
                row_frame,
                background=COLORS["surface"],
                highlightbackground=COLORS["border"],
                highlightthickness=1,
            )
            status_cell.grid(row=0, column=4, sticky="nsew")
            cells.append(status_cell)
            status_combo = ttk.Combobox(
                status_cell,
                textvariable=status_var,
                values=status_options,
                state="normal",
                style="Dark.TCombobox",
                width=8,
            )
            status_combo.pack(fill="x", padx=4, pady=4)
            previous_details = _protocol_basis_previous_details(task)
            if previous_details:
                tk.Label(
                    status_cell,
                    text=previous_details,
                    background=COLORS["surface"],
                    foreground=COLORS["muted"],
                    font=("Segoe UI", 8),
                    justify="center",
                    wraplength=120,
                ).pack(fill="x", padx=3, pady=(0, 4))
            self._bind_protocol_combobox_popup(status_combo)

            next_meeting_var = tk.BooleanVar(value=initial_next_meeting)
            new_due_date_cell = tk.Frame(
                row_frame,
                background=COLORS["surface"],
                highlightbackground=COLORS["border"],
                highlightthickness=1,
            )
            new_due_date_cell.grid(row=0, column=5, sticky="nsew")
            cells.append(new_due_date_cell)
            new_due_date_entry = ttk.Entry(
                new_due_date_cell,
                style="Dark.TEntry",
                width=10,
            )
            new_due_date_entry.pack(
                fill="x",
                padx=4,
                pady=(4, 0),
            )
            self._set_protocol_date_placeholder(
                new_due_date_entry,
                "ДД/ММ/ГГГГ",
            )
            if initial_new_due_date:
                self._clear_protocol_date_placeholder(new_due_date_entry)
                new_due_date_entry.insert(
                    0,
                    initial_new_due_date.replace(".", "/"),
                )
                new_due_date_entry.configure(foreground=COLORS["text"])
            self._bind_date_picker(new_due_date_entry)
            row_data = {
                "frame": row_frame,
                "cells": cells,
                "cell_labels": cell_labels,
                "number_label": cell_labels[0],
                "status_var": status_var,
                "status_combo": status_combo,
                "new_due_date_entry": new_due_date_entry,
                "next_meeting_var": next_meeting_var,
                "task": task,
            }
            if manual_mode:
                row_data.update(
                    {
                        "manual_content_text": manual_content_text,
                        "manual_organization_combo":
                            manual_organization_combo,
                        "manual_responsible_combo":
                            manual_responsible_combo,
                        "original_due_date_entry": original_due_date_entry,
                        "organization_var": manual_organization_var,
                        "organization_combo": manual_organization_combo,
                        "responsible_var": manual_responsible_var,
                        "responsible_combo": manual_responsible_combo,
                        "contract_var": manual_contract_var,
                        "contract_combo": manual_contract_combo,
                    }
                )
                self._protocol_organization_changed(
                    row_data,
                    preserve_selection=True,
                )
                self._bind_protocol_combobox_search(
                    manual_responsible_combo,
                    lambda current=row_data:
                    self.protocol_organizations.get(
                        current["organization_var"].get(),
                        {},
                    ).get("people", ()),
                )
                self._bind_protocol_combobox_search(
                    manual_contract_combo,
                    lambda current=row_data:
                    self.protocol_organizations.get(
                        current["organization_var"].get(),
                        {},
                    ).get("contracts", ()),
                )
                manual_organization_combo.bind(
                    "<KeyRelease>",
                    lambda _event, current=row_data:
                    self._on_protocol_organization_typed(current),
                    add="+",
                )
                delete_button = tk.Button(
                    cells[1],
                    text="×",
                    command=lambda current=row_data:
                    self._remove_protocol_manual_basis_task(current),
                    background=COLORS["surface_alt"],
                    foreground="#FCA5A5",
                    activebackground=COLORS["border"],
                    activeforeground="#FECACA",
                    borderwidth=0,
                    relief="flat",
                    font=("Segoe UI", 10),
                    padx=5,
                    pady=4,
                    cursor="hand2",
                )
                delete_button.pack(side="right", padx=4, pady=4)
                manual_organization_combo.bind(
                    "<<ComboboxSelected>>",
                    lambda _event, current=row_data:
                    self._on_protocol_organization_selected(current),
                )
            next_meeting_checkbox = tk.Checkbutton(
                new_due_date_cell,
                text="Следующее совещание",
                variable=next_meeting_var,
                command=lambda current=row_data:
                self._set_protocol_basis_task_due_date_to_next_meeting(
                    current
                ),
                background=COLORS["surface"],
                foreground=COLORS["text"],
                activebackground=COLORS["surface"],
                activeforeground=COLORS["text"],
                selectcolor=COLORS["surface_alt"],
                font=("Segoe UI", 8),
                cursor="hand2",
                wraplength=140,
                justify="left",
            )
            next_meeting_checkbox.pack(
                anchor="w",
                padx=5,
                pady=(0, 4),
            )

            row_data["next_meeting_checkbox"] = next_meeting_checkbox
            if manual_mode and initial_status:
                self._set_protocol_basis_task_date_state(row_data)
            self.protocol_basis_task_row_data.append(row_data)
            status_combo.bind(
                "<KeyRelease>",
                lambda _event, current=row_data, options=status_options:
                self._on_protocol_basis_task_status_typed(
                    current,
                    options,
                ),
                add="+",
            )
            status_combo.bind(
                "<<ComboboxSelected>>",
                lambda _event, current=row_data, options=status_options:
                self._on_protocol_basis_task_status_selected(
                    current,
                    options,
                ),
            )
            self._bind_paste(status_combo, lambda _widget: None)
            new_due_date_entry.bind(
                "<KeyRelease>",
                lambda _event, current=row_data:
                self._on_protocol_basis_task_due_date_changed(current),
                add="+",
            )
            new_due_date_entry.bind(
                "<<DateSelected>>",
                lambda _event, current=row_data:
                self._on_protocol_basis_task_due_date_changed(current),
            )

        self.protocol_basis_task_rows.columnconfigure(0, weight=1)
        self._schedule_align_protocol_basis_task_columns()
        self._update_protocol_basis_task_scrollregion()
        self._sort_protocol_basis_tasks_for_step_two()

    def _set_protocol_basis_task_status(self, row_data):
        self._set_protocol_basis_task_date_state(row_data)
        self._move_protocol_basis_task_to_end_if_complete(row_data)

    def _on_protocol_basis_task_status_typed(self, row_data, options):
        self._filter_protocol_combobox_options(
            row_data["status_combo"],
            options,
        )
        self._set_protocol_basis_task_date_state(row_data)
        if row_data["status_var"].get() in options:
            self._move_protocol_basis_task_to_end_if_complete(row_data)

    def _on_protocol_basis_task_status_selected(self, row_data, options):
        self._set_protocol_basis_task_status(row_data)
        row_data["status_combo"].configure(values=options)

    def _move_protocol_basis_task_to_end_if_complete(self, row_data):
        status = row_data["status_var"].get()
        if status not in (
            "Выполнено",
            "Не выполнено",
            "В работе",
            "На проверке",
        ):
            return
        if status not in ("Выполнено", "На проверке") and not (
            self._get_protocol_date_value(row_data["new_due_date_entry"])
        ):
            return

        self._sort_protocol_basis_tasks_for_step_two()

    def _on_protocol_basis_task_due_date_changed(self, row_data):
        row_data["next_meeting_var"].set(False)
        self._move_protocol_basis_task_to_end_if_complete(row_data)

    def _set_protocol_basis_task_date_state(self, row_data):
        entry = row_data["new_due_date_entry"]
        checkbox = row_data["next_meeting_checkbox"]
        if row_data["status_var"].get() in ("Выполнено", "На проверке"):
            row_data["next_meeting_var"].set(False)
            entry.configure(state=tk.NORMAL)
            entry.delete(0, tk.END)
            entry.configure(state=tk.DISABLED)
            entry.pack_forget()
            checkbox.pack_forget()
            return

        entry.configure(state=tk.NORMAL)
        self._restore_protocol_date_placeholder(entry)
        entry.pack(fill="x", padx=4, pady=(4, 0))
        checkbox.pack(anchor="w", padx=5, pady=(0, 4))

    def _validate_protocol_basis_tasks_step(self):
        self._show_protocol_step("current_tasks")

    def _set_protocol_basis_task_due_date_to_next_meeting(self, row_data):
        if not row_data["next_meeting_var"].get():
            return
        next_meeting_date = self._get_protocol_date_value(
            self.next_meeting_date_entry
        )
        if not next_meeting_date:
            row_data["next_meeting_var"].set(False)
            messagebox.showwarning(
                "Дата следующего совещания",
                "Укажите дату в формате ДД/ММ/ГГГГ или ДД.ММ.ГГГГ "
                "на первом шаге.",
                parent=self,
            )
            return
        entry = row_data["new_due_date_entry"]
        self._clear_protocol_date_placeholder(entry)
        entry.delete(0, tk.END)
        entry.insert(0, next_meeting_date)
        entry.configure(foreground=COLORS["text"])
        self._move_protocol_basis_task_to_end_if_complete(row_data)

    def _resize_protocol_basis_task_canvas(self, event):
        self.protocol_basis_task_canvas.itemconfigure(
            self.protocol_basis_task_window,
            width=event.width,
        )
        self._update_protocol_basis_task_scrollregion()
        self._schedule_align_protocol_basis_task_columns()

    def _update_protocol_basis_task_scrollregion(self):
        self.protocol_basis_task_canvas.configure(
            scrollregion=self.protocol_basis_task_canvas.bbox("all")
        )
        if self._protocol_basis_task_sync_after is not None:
            self.after_cancel(self._protocol_basis_task_sync_after)
        self._protocol_basis_task_sync_after = self.after_idle(
            self._sync_protocol_basis_task_scrollbar_debounced
        )

    def _sync_protocol_basis_task_scrollbar_debounced(self):
        self._protocol_basis_task_sync_after = None
        self._sync_protocol_basis_task_scrollbar()

    def _sync_protocol_basis_task_scrollbar(self):
        bounds = self.protocol_basis_task_canvas.bbox("all")
        canvas_height = self.protocol_basis_task_canvas.winfo_height()
        needs_scrollbar = (
            bounds is not None and bounds[3] > canvas_height + 1
        )
        scrollbar_visible = bool(
            self.protocol_basis_task_scrollbar.winfo_manager()
        )
        if needs_scrollbar != scrollbar_visible:
            if needs_scrollbar:
                self.protocol_basis_task_scrollbar.grid(
                    row=0,
                    column=1,
                    sticky="ns",
                )
                self.protocol_basis_task_header.grid_configure(
                    padx=(
                        0,
                        self.protocol_basis_task_scrollbar.winfo_reqwidth(),
                    )
                )
            else:
                self.protocol_basis_task_scrollbar.grid_remove()
                self.protocol_basis_task_header.grid_configure(padx=0)
                if self._protocol_basis_task_scroll_position is None:
                    self.protocol_basis_task_canvas.yview_moveto(0)
            self._schedule_align_protocol_basis_task_columns()
        else:
            if (
                not needs_scrollbar
                and self._protocol_basis_task_scroll_position is None
            ):
                self.protocol_basis_task_canvas.yview_moveto(0)
            self._schedule_align_protocol_basis_task_columns()

        if (
            needs_scrollbar
            and self._protocol_basis_task_scroll_position is not None
        ):
            self.after_idle(self._restore_protocol_basis_task_scroll_position)

    def _restore_protocol_basis_task_scroll_position(self):
        scroll_position = self._protocol_basis_task_scroll_position
        bounds = self.protocol_basis_task_canvas.bbox("all")
        if scroll_position is None or bounds is None:
            return

        content_height = bounds[3] - bounds[1]
        canvas_height = self.protocol_basis_task_canvas.winfo_height()
        max_scroll_position = max(0, content_height - canvas_height)
        scroll_position = min(scroll_position, max_scroll_position)
        if content_height > 0:
            self.protocol_basis_task_canvas.yview_moveto(
                scroll_position / content_height
            )
        self._protocol_basis_task_scroll_position = None

    def _schedule_align_protocol_basis_task_columns(self):
        if self._protocol_basis_task_align_after is not None:
            self.after_cancel(self._protocol_basis_task_align_after)
        self._protocol_basis_task_align_after = self.after_idle(
            self._align_protocol_basis_task_columns_debounced
        )

    def _align_protocol_basis_task_columns_debounced(self):
        self._protocol_basis_task_align_after = None
        self._align_protocol_basis_task_columns()

    def _align_protocol_basis_task_columns(self):
        canvas_width = self.protocol_basis_task_canvas.winfo_width()
        if canvas_width <= 1:
            return
        column_weights = self.protocol_basis_task_column_weights
        total_weight = sum(column_weights)
        for column, weight in enumerate(column_weights):
            self.protocol_basis_task_header.grid_columnconfigure(
                column,
                weight=weight,
                uniform="basis-task-column",
            )
            column_width = max(
                16,
                canvas_width * weight // total_weight - 20,
            )
            self.protocol_basis_task_header_labels[column].configure(
                wraplength=column_width
            )

        for row_data in self.protocol_basis_task_row_data:
            row_frame = row_data["frame"]
            for column, weight in enumerate(column_weights):
                row_frame.grid_columnconfigure(
                    column,
                    weight=weight,
                    uniform="basis-task-column",
                )
                cell = row_data["cells"][column]
                column_width = max(
                    16,
                    canvas_width * weight // total_weight - 16,
                )
                for child in cell.winfo_children():
                    if isinstance(child, tk.Label):
                        child.configure(wraplength=column_width)
                if column == 1:
                    label = row_data["cell_labels"][column]
                    if isinstance(label, tk.Text):
                        label.configure(width=1)
                elif column == 5:
                    row_data["next_meeting_checkbox"].configure(
                        wraplength=column_width
                    )

    def _get_protocol_steps(self):
        steps = [
            (
                "general",
                "Общие данные протокола",
                self.protocol_step_one,
            ),
        ]
        if self._has_protocol_basis():
            basis_number = self.protocol_basis_number or "—"
            basis_date = self.protocol_basis_date or "—"
            basis_title = (
                f"Задачи по протоколу №{basis_number} "
                f"от {basis_date}г.:"
            )
            steps.append(
                (
                    "basis_tasks",
                    basis_title,
                    self.protocol_step_basis_tasks,
                )
            )
        steps.extend(
            (
                ("current_tasks", "Поручения текущего протокола",
                 self.protocol_step_two),
                ("appendix", "Задачи приложения к протоколу",
                 self.protocol_step_appendix),
                ("attendance", "Отсутствующие на совещании организации",
                 self.protocol_step_three),
            )
        )
        return steps

    def _show_protocol_step(self, step_name):
        self._protocol_current_step = step_name
        steps = self._get_protocol_steps()
        selected_step = next(
            (
                (index, title, frame)
                for index, (name, title, frame) in enumerate(steps, start=1)
                if name == step_name
            ),
            None,
        )
        if selected_step is None:
            raise ValueError(f"Неизвестный шаг создания протокола: {step_name}")

        step_number, title, selected_frame = selected_step
        for frame in (
            self.protocol_step_one,
            self.protocol_step_basis_tasks,
            self.protocol_step_two,
            self.protocol_step_appendix,
            self.protocol_step_three,
            self.protocol_step_preview,
        ):
            frame.grid_remove()
        selected_frame.grid()
        selected_frame.tkraise()
        if step_name == "basis_tasks":
            self.protocol_basis_tasks_heading.configure(text=title)
            self._sort_protocol_basis_tasks_for_step_two()
            self.after_idle(self._sort_protocol_basis_tasks_for_step_two)
            self.protocol_basis_task_canvas.yview_moveto(0)
        self.protocol_step_header.configure(
            text=f"Шаг {step_number} из {len(steps)} · {title}"
        )
        self.protocol_current_tasks_back_button.configure(
            text=(
                "Вернуться к задачам прошлого протокола"
                if self._has_protocol_basis()
                else "Вернуться к общим данным"
            )
        )
        self._schedule_protocol_draft_save()

    def _show_protocol_preview(self):
        self._flush_pending_field_saves()
        protocol_date = self._get_protocol_date_value(
            self.protocol_date_entry
        ).replace("/", ".")
        organization_name = self._get_widget_value(
            self.org_name_entry
        ).strip()
        short_name = self._get_widget_value(
            self.org_short_name_entry
        ).strip()
        address = self._get_widget_value(
            self.org_address_entry
        ).strip()
        requisites = []
        for label, entry in (
            ("ОГРН", self.org_ogrn_entry),
            ("ИНН", self.org_inn_entry),
            ("КПП", self.org_kpp_entry),
        ):
            value = self._get_widget_value(entry).strip()
            if value:
                requisites.append(f"{label} {value}")

        object_name = self._get_widget_value(
            self.object_name_entry
        )
        object_name = _strip_protocol_object_quotes(object_name)
        city = self._get_widget_value(
            self.protocol_city_entry
        ).strip()
        meeting_text = "производственного совещания на объекте:"
        if object_name:
            meeting_text += f" {object_name}"
        meeting_text = _format_protocol_meeting_text(meeting_text)
        tasks = self._get_protocol_preview_tasks()
        basis_tasks, carried_tasks, deferred_tasks = (
            self._get_protocol_basis_result_tasks()
        )
        tasks = [*carried_tasks, *tasks]
        tasks.sort(
            key=lambda task: self._contractor_sort_key(
                (
                    task.get("index", 0),
                    "",
                    str(task.get("organization") or "").strip(),
                )
            )
        )
        with sqlite3.connect(DB_PATH) as connection:
            object_signatories = connection.execute(
                """
                SELECT full_name
                FROM responsible_persons
                WHERE TRIM(full_name) != ''
                ORDER BY sort_order, id
                """
            ).fetchall()
        absent_organizations = sorted(
            self.protocol_absent_organizations,
            key=lambda name: self._contractor_sort_key((0, "", name)),
        )
        snapshot = {
            "protocol_number": self.protocol_number_entry.get().strip(),
            "protocol_date": protocol_date,
            "next_meeting_date": self._get_protocol_date_value(
                self.next_meeting_date_entry
            ).replace("/", "."),
            "meeting_time": (
                f"{self.meeting_hour_var.get()}:{self.meeting_minute_var.get()}"
            ),
            "organization_name": organization_name,
            "short_name": short_name,
            "address": address,
            "requisites": requisites,
            "city": city,
            "meeting_text": meeting_text,
            "basis_protocol_number": (
                self.protocol_basis_number
                if self._has_protocol_basis()
                else ""
            ),
            "basis_protocol_date": (
                self.protocol_basis_date
                if self._has_protocol_basis()
                else ""
            ),
            "has_protocol_basis": self._has_protocol_basis(),
            "task_sort": (
                self.protocol_task_sort_var.get()
                if self.protocol_basis_snapshot is not None
                else ""
            ),
            "responsible_people": self._load_protocol_preview_responsible_people(),
            "resolution_title": (
                f"{protocol_date}г. ПОСТАНОВИЛИ:"
                if protocol_date
                else "ПОСТАНОВИЛИ:"
            ),
            "tasks": tasks,
            "basis_tasks": basis_tasks,
            "deferred_tasks": deferred_tasks,
            "appendix_tasks": self._get_protocol_appendix_tasks(),
            "absent_organizations": absent_organizations,
            "contract_text": " ".join(
                self._load_setting("protocol_contract_text").split()
            ),
            "object_signatories": [
                full_name.strip() for (full_name,) in object_signatories
            ],
        }
        snapshot["resolution_title"] = _protocol_resolution_title(snapshot)
        acknowledgment_basis_tasks = []
        if self.protocol_basis_snapshot is not None:
            acknowledgment_basis_tasks = self.protocol_basis_snapshot.get(
                "tasks",
                [],
            )
        elif self.protocol_basis_task_manual_mode:
            for row_data in self.protocol_basis_task_row_data:
                manual_task = self._serialize_protocol_manual_basis_task(
                    row_data
                )
                organization = manual_task["organization"]
                responsible_person = manual_task["responsible_person"]
                if not organization or not responsible_person:
                    continue
                organization_data = self.protocol_organizations.get(
                    organization,
                    {},
                )
                acknowledgment_basis_tasks.append(
                    {
                        "organization": organization,
                        "responsible_person": responsible_person,
                        "authority_document": organization_data.get(
                            "authority_documents",
                            {},
                        ).get(responsible_person, ""),
                    }
                )
        snapshot["acknowledgments"] = self._get_protocol_acknowledgments(
            [*acknowledgment_basis_tasks, *tasks]
        )
        self.protocol_current_snapshot = snapshot
        self.protocol_current_id = None
        self._render_protocol_snapshot(snapshot)
        self._show_protocol_preview_page(is_saved=False)

    def _render_protocol_snapshot(self, snapshot):
        self._protocol_preview_render_generation += 1
        protocol_date = snapshot.get("protocol_date", "")
        number = snapshot.get("protocol_number", "")
        self.protocol_preview_organization_name.configure(
            text=snapshot.get("organization_name", "")
        )
        short_name = snapshot.get("short_name", "")
        self.protocol_preview_short_name.configure(
            text=f"({short_name})" if short_name else ""
        )
        address = snapshot.get("address", "")
        self.protocol_preview_address.configure(
            text=f"Юридический адрес: {address}" if address else ""
        )
        self.protocol_preview_requisites.configure(
            text=", ".join(snapshot.get("requisites", []))
        )
        self.protocol_preview_title.configure(text="ПРОТОКОЛ")
        self.protocol_preview_date.configure(text=f"Дата:  {protocol_date}")
        self.protocol_preview_number.configure(
            text=f"№  {number}" if number else "№"
        )
        city = snapshot.get("city", "")
        self.protocol_preview_city.configure(
            text=f"г. {city}" if city else ""
        )
        self.protocol_preview_meeting_text.set_text(
            _format_protocol_meeting_text(
                snapshot.get("meeting_text", "")
            )
        )
        self._render_protocol_preview_basis_table(snapshot)
        self.protocol_preview_responsible_people.configure(
            text=snapshot.get("responsible_people", "")
        )
        self.protocol_preview_resolution_title.configure(
            text=_protocol_resolution_title(snapshot)
        )
        self.protocol_preview_appendix_organization_name.configure(
            text=snapshot.get("organization_name", "")
        )
        self.protocol_preview_appendix_short_name.configure(
            text=f"({short_name})" if short_name else ""
        )
        self.protocol_preview_appendix_address.configure(
            text=f"Юридический адрес: {address}" if address else ""
        )
        self.protocol_preview_appendix_requisites.configure(
            text=", ".join(snapshot.get("requisites", []))
        )
        self.protocol_preview_appendix_title_header.configure(
            text=(
                "ПРИЛОЖЕНИЕ К ПРОТОКОЛУ "
                f"№ {number} от {protocol_date} Г."
            )
        )
        self.protocol_preview_appendix_date.grid_remove()
        self.protocol_preview_appendix_number.grid_remove()
        self.protocol_preview_appendix_city.grid_remove()
        self.protocol_preview_appendix_date_number_row.grid_remove()
        self.protocol_preview_appendix_meeting_text.set_text(
            _format_protocol_meeting_text(
                snapshot.get("meeting_text", "")
            )
        )
        self.protocol_preview_appendix_responsible_people.grid_remove()
        self.protocol_preview_appendix_resolution_title.configure(
            text=snapshot.get("resolution_title", "ПОСТАНОВИЛИ:")
        )
        self.protocol_preview_appendix_resolution_title.grid_remove()
        tasks = snapshot.get("tasks", [])
        if _protocol_has_no_new_tasks(snapshot):
            self.protocol_preview_table.grid_remove()
        else:
            self.protocol_preview_table.grid()
        self._render_protocol_preview_task_table(tasks)
        self._render_protocol_preview_appendix_table(
            snapshot.get("appendix_tasks", [])
        )
        self._render_protocol_preview_footer(snapshot)

    def _render_protocol_preview_basis_table(self, snapshot):
        table_title = _protocol_basis_table_title(snapshot)
        if not table_title:
            self.protocol_preview_basis_title.grid_remove()
            self.protocol_preview_basis_table.grid_remove()
            return

        self.protocol_preview_basis_title.configure(text=table_title)
        self.protocol_preview_basis_title.grid()
        self.protocol_preview_basis_table.grid()
        for widget in self.protocol_preview_basis_table.winfo_children():
            widget.destroy()
        self.protocol_preview_basis_table_labels.clear()
        for column, title in enumerate(PROTOCOL_BASIS_TABLE_HEADERS):
            self._add_protocol_preview_table_cell(
                0,
                column,
                title,
                is_header=True,
                table=self.protocol_preview_basis_table,
                label_collection=self.protocol_preview_basis_table_labels,
            )
        basis_tasks = snapshot.get("basis_tasks", [])
        if basis_tasks:
            loading_label = tk.Label(
                self.protocol_preview_basis_table,
                text="Загрузка строк…",
                background=PROTOCOL_PREVIEW_BACKGROUND,
                foreground=PROTOCOL_PREVIEW_FOREGROUND,
                font=("Times New Roman", 9),
                anchor="w",
                padx=4,
                pady=4,
            )
            loading_label.grid(
                row=1,
                column=0,
                columnspan=len(PROTOCOL_BASIS_TABLE_HEADERS),
                sticky="w",
            )

            def render_basis_row(task_index):
                task = basis_tasks[task_index]
                values = (
                    str(task_index + 1),
                    task.get("content", ""),
                    task.get("responsible", ""),
                    task.get("due_date", ""),
                    task.get("status", ""),
                )
                for column, value in enumerate(values):
                    self._add_protocol_preview_table_cell(
                        task_index + 1,
                        column,
                        value,
                        justify="fill" if column == 1 else "center",
                        anchor="w" if column == 1 else "center",
                        table=self.protocol_preview_basis_table,
                        label_collection=self.protocol_preview_basis_table_labels,
                    )

            self._render_protocol_preview_rows_in_batches(
                self.protocol_preview_basis_table,
                basis_tasks,
                render_basis_row,
                loading_label,
            )

    def _show_protocol_preview_page(self, is_saved):
        if is_saved:
            self.protocol_preview_back_button.configure(
                text="Вернуться в базу протоколов",
                command=lambda: self._show_page("protocol_database"),
            )
            self.protocol_page_title.configure(text="Просмотр протокола")
            self.protocol_step_header.configure(
                text="Протокол из базы протоколов"
            )
            self.protocol_preview_analytics_button.pack(
                side="right",
                padx=(8, 0),
            )
            self._update_protocol_telegram_button_visibility()
            self.protocol_preview_confirm_button.pack_forget()
        else:
            self.protocol_preview_back_button.configure(
                text=f"Вернуться к шагу {len(self._get_protocol_steps())}",
                command=lambda: self._show_protocol_step("attendance"),
            )
            self.protocol_page_title.configure(text="Создать протокол")
            self.protocol_preview_analytics_button.pack_forget()
            self.protocol_preview_telegram_button.pack_forget()
            self.protocol_preview_confirm_button.pack(
                side="right",
                padx=(8, 0),
            )

        for frame in (
            self.protocol_step_one,
            self.protocol_step_basis_tasks,
            self.protocol_step_two,
            self.protocol_step_appendix,
            self.protocol_step_three,
            self.protocol_step_preview,
        ):
            frame.grid_remove()
        self.protocol_step_preview.grid()
        self.protocol_step_preview.tkraise()
        self.protocol_step_header.configure(
            text="Сформированный протокол"
        )
        self.protocol_preview_canvas.yview_moveto(0)
        self.after_idle(self._refresh_protocol_preview_layout)

    def _update_protocol_telegram_button_visibility(self):
        if (
            self.protocol_current_id is not None
            and self.telegram_settings_configured
        ):
            self.protocol_preview_telegram_button.pack(
                side="right",
                padx=(8, 0),
            )
        else:
            self.protocol_preview_telegram_button.pack_forget()

    def _resize_protocol_preview_canvas(self, event):
        page_width = self._get_protocol_preview_display_width(event.width)
        page_x = (
            0
            if page_width > event.width
            else (event.width - page_width) // 2
        )
        self.protocol_preview_canvas.coords(
            self.protocol_preview_window,
            page_x,
            0,
        )
        self.protocol_preview_canvas.itemconfigure(
            self.protocol_preview_window,
            width=page_width,
        )
        if self.protocol_preview_appendix_window is not None:
            appendix_y = (
                self.protocol_preview_document.winfo_height()
                + self.protocol_preview_page_margin * 2
            )
            self.protocol_preview_canvas.coords(
                self.protocol_preview_appendix_window,
                page_x,
                appendix_y,
            )
            self.protocol_preview_canvas.itemconfigure(
                self.protocol_preview_appendix_window,
                width=page_width,
            )
        self.after_idle(self._update_protocol_preview_scrollregion)

    def _update_protocol_preview_scrollregion(self):
        canvas = self.protocol_preview_canvas
        canvas_width = canvas.winfo_width()
        if canvas_width > 1:
            page_width = self._get_protocol_preview_display_width(
                canvas_width
            )
            page_x = (
                0
                if page_width > canvas_width
                else (canvas_width - page_width) // 2
            )
            canvas.coords(self.protocol_preview_window, page_x, 0)
            canvas.itemconfigure(
                self.protocol_preview_window,
                width=page_width,
            )
            if self.protocol_preview_appendix_window is not None:
                appendix_y = (
                    self.protocol_preview_document.winfo_height()
                    + self.protocol_preview_page_margin * 2
                )
                canvas.coords(
                    self.protocol_preview_appendix_window,
                    page_x,
                    appendix_y,
                )
                canvas.itemconfigure(
                    self.protocol_preview_appendix_window,
                    width=page_width,
                )
        scrollregion = canvas.bbox("all")
        if scrollregion is not None:
            canvas.configure(
                scrollregion=(
                    min(0, scrollregion[0]),
                    min(0, scrollregion[1]),
                    max(canvas.winfo_width(), scrollregion[2]),
                    max(canvas.winfo_height(), scrollregion[3]),
                )
            )
        needs_horizontal_scrollbar = (
            scrollregion is not None
            and scrollregion[2] - scrollregion[0] > canvas.winfo_width() + 1
        )
        scrollbar_visible = bool(
            self.protocol_preview_horizontal_scrollbar.winfo_manager()
        )
        if needs_horizontal_scrollbar != scrollbar_visible:
            if needs_horizontal_scrollbar:
                self.protocol_preview_horizontal_scrollbar.grid(
                    row=1,
                    column=0,
                    sticky="ew",
                )
            else:
                self.protocol_preview_horizontal_scrollbar.grid_remove()
        if not needs_horizontal_scrollbar:
            canvas.xview_moveto(0)

    def _refresh_protocol_preview_layout(self):
        canvas = self.protocol_preview_canvas
        canvas.update_idletasks()
        canvas_width = canvas.winfo_width()
        if canvas_width > 1:
            page_width = self._get_protocol_preview_display_width(
                canvas_width
            )
            page_x = (
                0
                if page_width > canvas_width
                else (canvas_width - page_width) // 2
            )
            canvas.coords(
                self.protocol_preview_window,
                page_x,
                0,
            )
            canvas.itemconfigure(
                self.protocol_preview_window,
                width=page_width,
            )
        self.protocol_preview_document.update_idletasks()
        self.protocol_preview_appendix_document.update_idletasks()
        self._update_protocol_preview_scrollregion()

    def _get_protocol_preview_display_width(self, canvas_width):
        if self.protocol_preview_zoom <= 1.0:
            return min(canvas_width, self.protocol_preview_page_width)
        return self.protocol_preview_page_width

    def _zoom_protocol_preview(self, event):
        if getattr(event, "num", None) == 4:
            direction = 1
        elif getattr(event, "num", None) == 5:
            direction = -1
        else:
            direction = 1 if event.delta > 0 else -1

        zoom = min(
            2.0,
            max(0.6, round(self.protocol_preview_zoom + direction * 0.1, 1)),
        )
        if zoom == self.protocol_preview_zoom:
            return "break"

        self.protocol_preview_zoom = zoom
        self.protocol_preview_page_width = round(
            self.protocol_preview_base_page_width * zoom
        )
        self.protocol_preview_page_margin = round(
            self.protocol_preview_base_page_margin * zoom
        )
        for document in (
            self.protocol_preview_document,
            self.protocol_preview_appendix_document,
        ):
            document.configure(
                padx=self.protocol_preview_page_margin,
                pady=self.protocol_preview_page_margin,
            )
            self._scale_protocol_preview_widgets(document, zoom)

        self._refresh_protocol_preview_layout()
        return "break"

    def _scale_protocol_preview_widgets(self, parent, zoom):
        for widget in parent.winfo_children():
            base_font = getattr(
                widget,
                "_protocol_preview_base_font",
                None,
            )
            if base_font:
                font_family, font_size, *font_options = base_font
                widget.configure(
                    font=(
                        font_family,
                        max(6, round(font_size * zoom)),
                        *font_options,
                    )
                )
            if isinstance(widget, JustifiedParagraph):
                widget.set_zoom(zoom)
            self._scale_protocol_preview_widgets(widget, zoom)

    def _confirm_protocol(self):
        snapshot = self.protocol_current_snapshot
        if not snapshot:
            messagebox.showerror(
                "Не удалось сохранить протокол",
                "Сначала сформируйте протокол.",
                parent=self,
            )
            return
        incomplete_rows, first_invalid_widget = (
            self._get_incomplete_protocol_basis_task_rows()
        )
        if incomplete_rows:
            messagebox.showwarning(
                "Нельзя опубликовать протокол",
                "Заполните поля в задачах прошлого протокола:\n"
                + "\n".join(incomplete_rows),
                parent=self,
            )
            self._show_protocol_step("basis_tasks")
            if first_invalid_widget is not None:
                first_invalid_widget.focus_set()
            return
        try:
            self._store_protocol_snapshot(snapshot)
        except (sqlite3.Error, TypeError, ValueError) as error:
            messagebox.showerror(
                "Не удалось сохранить протокол",
                str(error),
                parent=self,
            )
            return

        self._clear_protocol_form()
        self.protocol_current_snapshot = None
        self.protocol_current_id = None
        self._show_page("protocol_database")

    def _get_incomplete_protocol_basis_task_rows(self):
        incomplete_rows = []
        first_invalid_widget = None
        allowed_statuses = (
            "Выполнено",
            "Не выполнено",
            "В работе",
            "На проверке",
        )
        no_deadline_statuses = ("Выполнено", "На проверке")

        for row_number, row_data in enumerate(
            self.protocol_basis_task_row_data,
            start=1,
        ):
            status = row_data["status_var"].get()
            missing_fields = []
            invalid_widget = None

            if self.protocol_basis_task_manual_mode:
                manual_task = self._serialize_protocol_manual_basis_task(
                    row_data
                )
                if not manual_task["content"]:
                    missing_fields.append("содержание поручения")
                    invalid_widget = row_data["manual_content_text"]
                if not (
                    manual_task["organization"]
                    and manual_task["responsible_person"]
                ):
                    missing_fields.append(
                        "подрядчика и ответственного из справочника"
                    )
                    if invalid_widget is None:
                        invalid_widget = row_data[
                            "manual_responsible_combo"
                        ]
                organization_data = self.protocol_organizations.get(
                    manual_task["organization"]
                )
                if (
                    organization_data
                    and not organization_data["is_our_organization"]
                    and not manual_task["contract"]
                ):
                    missing_fields.append("договор")
                    if invalid_widget is None:
                        invalid_widget = row_data["contract_combo"]
                if not manual_task["due_date"]:
                    missing_fields.append(
                        "срок выполнения в формате ДД/ММ/ГГГГ "
                        "или ДД.ММ.ГГГГ"
                    )
                    if invalid_widget is None:
                        invalid_widget = row_data[
                            "original_due_date_entry"
                        ]
                new_due_date = manual_task["_entry_new_due_date"]
            else:
                new_due_date = self._get_protocol_date_value(
                    row_data["new_due_date_entry"]
                )

            if status not in allowed_statuses:
                missing_fields.append("статус")
                if invalid_widget is None:
                    invalid_widget = row_data["status_combo"]
            elif status not in no_deadline_statuses and not new_due_date:
                missing_fields.append(
                    "новый срок в формате ДД/ММ/ГГГГ или ДД.ММ.ГГГГ"
                )
                if invalid_widget is None:
                    invalid_widget = row_data["new_due_date_entry"]

            if missing_fields:
                incomplete_rows.append(
                    f"Строка {row_number}: {', '.join(missing_fields)}."
                )
                if first_invalid_widget is None:
                    first_invalid_widget = invalid_widget

        if (
            self.protocol_basis_task_manual_mode
            and not self.protocol_basis_task_row_data
        ):
            incomplete_rows.append(
                "Добавьте хотя бы одну задачу прошлого протокола."
            )
            first_invalid_widget = self.protocol_manual_basis_add_button

        return incomplete_rows, first_invalid_widget

    @staticmethod
    def _store_protocol_snapshot(snapshot):
        snapshot_json = json.dumps(snapshot, ensure_ascii=False)
        with sqlite3.connect(DB_PATH) as connection:
            connection.execute(
                """
                INSERT INTO protocols (
                    protocol_number, protocol_date, snapshot_json, created_at
                ) VALUES (?, ?, ?, ?)
                """,
                (
                    snapshot.get("protocol_number", ""),
                    snapshot.get("protocol_date", ""),
                    snapshot_json,
                    datetime.now().astimezone().isoformat(timespec="seconds"),
                ),
            )

    def _clear_protocol_form(self, clear_draft=True):
        self._protocol_draft_suppressed = True
        if self._protocol_draft_save_after is not None:
            self.after_cancel(self._protocol_draft_save_after)
            self._protocol_draft_save_after = None
        self.protocol_number_entry.configure(state="normal")
        self.protocol_number_entry.delete(0, tk.END)
        self.protocol_basis_id = None
        self.protocol_basis_snapshot = None
        self.protocol_basis_number = ""
        self.protocol_basis_date = ""
        self.protocol_manual_basis_var.set(False)
        self.protocol_manual_basis_fields.grid_remove()
        self.protocol_previous_number_entry.delete(0, tk.END)
        self.protocol_previous_date_entry.delete(0, tk.END)
        self._restore_protocol_date_placeholder(
            self.protocol_previous_date_entry
        )
        self.protocol_basis_task_manual_mode = False
        self.protocol_manual_basis_add_button.pack_forget()
        self._render_protocol_basis_tasks(tasks=[], manual_mode=False)
        self.protocol_basis_label.configure(text="")
        self.protocol_task_sort_var.set("По алфавитному порядку")
        self.protocol_task_sort_frame.pack_forget()
        for entry in (
            self.protocol_date_entry,
            self.next_meeting_date_entry,
        ):
            entry.delete(0, tk.END)
            entry.configure(foreground=COLORS["text"])
            self._restore_protocol_date_placeholder(entry)
        self.protocol_today_var.set(False)
        self.meeting_hour_var.set("09")
        self.meeting_minute_var.set("00")
        for row_data in self.protocol_rows:
            row_data["frame"].destroy()
        self.protocol_rows.clear()
        self._add_protocol_row()
        self.protocol_canvas.yview_moveto(0)
        for row_data in self.protocol_appendix_rows:
            row_data["frame"].destroy()
        self.protocol_appendix_rows.clear()
        self._add_protocol_appendix_row()
        self.protocol_appendix_canvas.yview_moveto(0)
        self.protocol_absent_organizations.clear()
        self._render_protocol_attendance()
        self._show_protocol_step("general")
        if clear_draft:
            try:
                PROTOCOL_DRAFT_PATH.unlink()
            except FileNotFoundError:
                pass
            except OSError as error:
                messagebox.showerror(
                    "Не удалось удалить черновик протокола",
                    str(error),
                    parent=self,
                )
        self._protocol_draft_suppressed = False

    def _get_protocol_acknowledgments(self, tasks):
        people_by_organization = {}
        for task in tasks:
            organization = task.get("organization", "").strip()
            if not organization:
                continue
            name = task.get("responsible_person", "").strip()
            authority_document = task.get("authority_document", "").strip()
            if not authority_document:
                organization_data = self.protocol_organizations.get(
                    organization,
                    {},
                )
                authority_document = organization_data.get(
                    "authority_documents",
                    {},
                ).get(name, "")
            authority = self._format_protocol_authority(authority_document)
            signatory = self._format_protocol_initials(name) if name else ""
            if signatory and authority:
                signatory += f" ({authority})"
            people = people_by_organization.setdefault(organization, [])
            existing_index = next(
                (
                    index
                    for index, existing in enumerate(people)
                    if _split_protocol_signatory(existing)[0].casefold()
                    == self._format_protocol_initials(name).casefold()
                ),
                None,
            )
            if existing_index is None:
                people.append(signatory)
            elif signatory and "(Действующий на основании " in signatory:
                people[existing_index] = signatory
        return [
            {
                "organization": organization,
                "signatories": people_by_organization[organization] or [""],
            }
            for organization in sorted(
                people_by_organization,
                key=lambda name: self._contractor_sort_key((0, "", name)),
            )
        ]

    def _load_protocol_preview_responsible_people(self):
        with sqlite3.connect(DB_PATH) as connection:
            people = connection.execute(
                """
                SELECT position, organization, full_name
                FROM responsible_persons
                ORDER BY sort_order, id
                """
            ).fetchall()
        lines = []
        for person in people:
            details = [value.strip() for value in person if value.strip()]
            if details:
                lines.append(f"- {' '.join(details)}")
        return "\n".join(lines)

    @staticmethod
    def _format_protocol_initials(full_name):
        parts = full_name.split()
        if len(parts) < 2:
            return full_name
        initials = "".join(f"{part[0].upper()}." for part in parts[1:] if part)
        return f"{parts[0]} {initials}".strip()

    @staticmethod
    def _format_protocol_authority(authority):
        authority = authority.strip()
        if not authority:
            return ""
        if authority.casefold() == "устав":
            authority = "Устава"
        elif re.match(
            r"^приказ(?:а)?(?=\s|№|$)",
            authority,
            flags=re.IGNORECASE,
        ):
            authority = re.sub(
                r"^приказ(?:а)?(?=\s|№|$)",
                "приказа",
                authority,
                count=1,
                flags=re.IGNORECASE,
            )
        else:
            authority = re.sub(
                r"^Доверенность(?=\s|№|$)",
                "Доверенности",
                authority,
                count=1,
                flags=re.IGNORECASE,
            )
        return f"Действующий на основании {authority}"

    def _render_protocol_preview_footer(self, snapshot):
        self.protocol_preview_permanent_note.configure(
            text=(
                "Задачи со сроком исполнения «Постоянно» указаны "
                "в приложении к настоящему протоколу."
            )
        )
        absent_organizations = snapshot.get("absent_organizations", [])
        if absent_organizations:
            protocol_date = snapshot.get("protocol_date", "")
            meeting_date = f"{protocol_date}г. " if protocol_date else ""
            absence_lines = [
                (
                    f"На совещании {meeting_date}отсутствовали "
                    "уполномоченные представители следующих "
                    "субподрядных организаций:"
                )
            ]
            absence_lines.extend(
                f"- {name};" for name in absent_organizations
            )
            self.protocol_preview_permanent_note.grid_configure(
                pady=(0, 6)
            )
            self.protocol_preview_absence_text.configure(
                text="\n".join(absence_lines)
            )
            self.protocol_preview_absence_text.grid()
            contract_text = snapshot.get("contract_text", "")
            if contract_text:
                self.protocol_preview_contract_text.set_text(contract_text)
                self.protocol_preview_contract_text.grid()
            else:
                self.protocol_preview_contract_text.grid_remove()
        else:
            self.protocol_preview_permanent_note.grid_configure(
                pady=(0, 4)
            )
            self.protocol_preview_absence_text.grid_remove()
            self.protocol_preview_contract_text.grid_remove()

        object_signatories = snapshot.get("object_signatories", [])
        if object_signatories:
            self.protocol_preview_object_signatures.grid()
        else:
            self.protocol_preview_object_signatures.grid_remove()
        for widget in self.protocol_preview_object_signatures.winfo_children():
            widget.destroy()
        for row, full_name in enumerate(object_signatories):
            signature_label = tk.Label(
                self.protocol_preview_object_signatures,
                text="____________________",
                background=PROTOCOL_PREVIEW_BACKGROUND,
                foreground=PROTOCOL_PREVIEW_FOREGROUND,
                font=("Times New Roman", 10),
                anchor="w",
            )
            signature_label._protocol_preview_base_font = (
                "Times New Roman",
                10,
            )
            signature_label.grid(
                row=row,
                column=0,
                sticky="w",
                padx=(0, 4),
                pady=4,
            )
            name_label = tk.Label(
                self.protocol_preview_object_signatures,
                text=full_name,
                background=PROTOCOL_PREVIEW_BACKGROUND,
                foreground=PROTOCOL_PREVIEW_FOREGROUND,
                font=("Times New Roman", 10),
                anchor="w",
            )
            name_label._protocol_preview_base_font = (
                "Times New Roman",
                10,
            )
            name_label.grid(row=row, column=1, sticky="w", pady=4)

        self.protocol_preview_acknowledgment_title.configure(
            text="ОЗНАКОМЛЕН:"
        )
        acknowledgments = snapshot.get("acknowledgments", [])
        if acknowledgments:
            self.protocol_preview_acknowledgment_title.grid()
            self.protocol_preview_acknowledgments.grid()
        else:
            self.protocol_preview_acknowledgment_title.grid_remove()
            self.protocol_preview_acknowledgments.grid_remove()
        for widget in self.protocol_preview_acknowledgments.winfo_children():
            widget.destroy()
        self.protocol_preview_acknowledgment_labels.clear()
        for index, acknowledgment in enumerate(
            acknowledgments
        ):
            row, column = divmod(index, 2)
            block = tk.Frame(
                self.protocol_preview_acknowledgments,
                background=PROTOCOL_PREVIEW_BACKGROUND,
            )
            block.grid(
                row=row,
                column=column,
                sticky="new",
                padx=(0, 8) if column == 0 else (8, 0),
                pady=(0, 1),
            )
            block.columnconfigure(0, weight=1)
            signature, authority = _protocol_acknowledgment_parts(
                acknowledgment
            )
            for label_row, (text, font_size) in enumerate(
                (
                    (acknowledgment.get("organization", ""), 8),
                    (signature, 8),
                )
            ):
                label = tk.Label(
                    block,
                    text=text,
                    background=PROTOCOL_PREVIEW_BACKGROUND,
                    foreground=PROTOCOL_PREVIEW_FOREGROUND,
                    font=("Times New Roman", font_size),
                    justify="left",
                    anchor="w",
                    padx=0,
                    pady=0,
                )
                label._protocol_preview_base_font = (
                    "Times New Roman",
                    font_size,
                )
                label.grid(row=label_row, column=0, sticky="ew")
                self.protocol_preview_acknowledgment_labels.append(
                    (label, column)
                )
            if authority:
                authority_label = tk.Label(
                    block,
                    text=authority,
                    background=PROTOCOL_PREVIEW_BACKGROUND,
                    foreground=PROTOCOL_PREVIEW_FOREGROUND,
                    font=("Times New Roman", 8),
                    justify="left",
                    anchor="w",
                    padx=0,
                    pady=0,
                )
                authority_label._protocol_preview_base_font = (
                    "Times New Roman",
                    8,
                )
                authority_label.grid(row=2, column=0, sticky="ew")
                self.protocol_preview_acknowledgment_labels.append(
                    (authority_label, column)
                )

    def _get_protocol_basis_result_tasks(self):
        basis_tasks = []
        carried_tasks = []
        deferred_tasks = []
        for index, row_data in enumerate(
            self.protocol_basis_task_row_data,
            start=1,
        ):
            status = row_data["status_var"].get()
            if status not in (
                "Выполнено",
                "Не выполнено",
                "В работе",
                "На проверке",
            ):
                continue
            if row_data.get("manual_content_text") is not None:
                manual_task = self._serialize_protocol_manual_basis_task(
                    row_data
                )
                if not any(
                    (
                        manual_task["content"],
                        manual_task["organization"],
                        manual_task["responsible_person"],
                        manual_task["contract"],
                        manual_task["due_date"],
                    )
                ):
                    continue
                organization = manual_task["organization"]
                task = {
                    "content": manual_task["content"],
                    "organization": organization,
                    "responsible_person": manual_task[
                        "responsible_person"
                    ],
                    "organization_inn": self.protocol_organizations.get(
                        organization,
                        {},
                    ).get("inn", ""),
                    "contract": manual_task["contract"],
                    "due_date": manual_task["due_date"].replace("/", "."),
                }
            else:
                task = dict(row_data["task"])
            original_due_date = str(
                task.get("initial_due_date")
                or task.get("due_date")
                or ""
            ).strip()
            responsible_details = [
                str(task.get("organization") or "").strip(),
                str(task.get("responsible_person") or "").strip(),
                (
                    f"ИНН {task['organization_inn']}"
                    if task.get("organization_inn")
                    else ""
                ),
                str(task.get("contract") or "").strip(),
            ]
            basis_task = {
                "index": index,
                "organization": str(task.get("organization") or "").strip(),
                "content": str(task.get("content") or "").strip(),
                "contract_subject": self.protocol_organizations.get(
                    str(task.get("organization") or "").strip(),
                    {},
                ).get("contract_subjects", {}).get(
                    str(task.get("contract") or "").strip(),
                    "",
                ),
                "responsible": "\n".join(
                    value for value in responsible_details if value
                ),
                "due_date": original_due_date,
                "status": status,
            }
            if status == "Выполнено":
                basis_tasks.append(basis_task)
                continue

            if status == "На проверке":
                basis_task["status"] = status
                basis_tasks.append(basis_task)
                deferred_task = dict(task)
                deferred_task["initial_due_date"] = original_due_date
                deferred_task["previous_status"] = status
                deferred_tasks.append(deferred_task)
                continue

            new_due_date = self._get_protocol_date_value(
                row_data["new_due_date_entry"]
            ).replace("/", ".")
            if not new_due_date:
                continue

            if status == "В работе":
                basis_task["status"] = (
                    f"В работе\nНовый срок:\n{new_due_date}"
                )
                basis_tasks.append(basis_task)
                deferred_task = dict(task)
                deferred_task["initial_due_date"] = original_due_date
                deferred_task["due_date"] = new_due_date
                deferred_task["previous_status"] = status
                deferred_task["previous_due_date"] = new_due_date
                deferred_tasks.append(deferred_task)
                continue

            basis_task["status"] = (
                f"Не выполнено\nНовый срок:\n{new_due_date}"
            )
            basis_tasks.append(basis_task)

            carried_task = dict(task)
            carried_task["initial_due_date"] = original_due_date
            carried_task["due_date"] = new_due_date
            carried_task["previous_status"] = status
            carried_task["previous_due_date"] = new_due_date
            carried_tasks.append(carried_task)

        basis_tasks[:] = self._sort_protocol_task_dicts(basis_tasks)
        return basis_tasks, carried_tasks, deferred_tasks

    def _get_protocol_preview_tasks(self):
        tasks = []
        for index, row_data in enumerate(self.protocol_rows):
            content = self._get_widget_value(
                row_data["content_entry"]
            ).strip()
            organization_name = row_data["organization_var"].get().strip()
            responsible_person = row_data["responsible_var"].get().strip()
            contract = row_data["contract_var"].get().strip()
            due_date = self._get_protocol_date_value(
                row_data["due_date_entry"]
            ).replace("/", ".")
            if not any(
                (content, organization_name, responsible_person, contract, due_date)
            ):
                continue
            organization = self.protocol_organizations.get(
                organization_name,
                {},
            )
            tasks.append(
                {
                    "index": index,
                    "content": content,
                    "organization": organization_name,
                    "organization_inn": organization.get("inn", ""),
                    "responsible_person": responsible_person,
                    "authority_document": organization.get(
                        "authority_documents", {}
                    ).get(responsible_person, ""),
                    "contract": contract,
                    "due_date": due_date,
                }
            )
        tasks.sort(
            key=lambda task: self._contractor_sort_key(
                (task["index"], "", task["organization"])
            )
        )
        return tasks

    def _render_protocol_preview_task_table(self, tasks):
        for widget in self.protocol_preview_table.winfo_children():
            widget.destroy()
        self.protocol_preview_table_labels.clear()

        headers = PROTOCOL_TASK_TABLE_HEADERS
        for column, title in enumerate(headers):
            self._add_protocol_preview_table_cell(
                0,
                column,
                title,
                is_header=True,
            )

        if not tasks:
            return

        loading_label = tk.Label(
            self.protocol_preview_table,
            text="Загрузка строк…",
            background=PROTOCOL_PREVIEW_BACKGROUND,
            foreground=PROTOCOL_PREVIEW_FOREGROUND,
            font=("Times New Roman", 9),
            anchor="w",
            padx=4,
            pady=4,
        )
        loading_label.grid(
            row=1,
            column=0,
            columnspan=len(headers),
            sticky="w",
        )

        def render_task_row(task_index):
            task = tasks[task_index]
            row = task_index + 1
            responsibility_details = [
                task["organization"],
                task["responsible_person"],
                f"ИНН {task['organization_inn']}"
                if task["organization_inn"]
                else "",
                task["contract"],
            ]
            self._add_protocol_preview_table_cell(
                row,
                0,
                str(row),
            )
            self._add_protocol_preview_table_cell(
                row,
                1,
                task["content"],
                justify="fill",
                anchor="w",
            )
            self._add_protocol_preview_table_cell(
                row,
                2,
                "\n".join(
                    detail
                    for detail in responsibility_details
                    if detail
                ),
            )
            self._add_protocol_preview_table_cell(
                row,
                3,
                task["due_date"],
            )

        self._render_protocol_preview_rows_in_batches(
            self.protocol_preview_table,
            tasks,
            render_task_row,
            loading_label,
        )

    def _render_protocol_preview_appendix_table(self, tasks):
        for widget in self.protocol_preview_appendix_table.winfo_children():
            widget.destroy()
        self.protocol_preview_appendix_table_labels.clear()
        appendix_organizations = [
            _format_protocol_appendix_organizations(task)
            for task in tasks
        ]
        self.protocol_preview_appendix_column_weights = (
            PROTOCOL_APPENDIX_ALL_CONTRACTORS_WIDTHS
            if tasks
            and all(
                organization == "Подрядчикам"
                for organization in appendix_organizations
            )
            else PROTOCOL_TASK_TABLE_WIDTHS
        )
        for column, weight in enumerate(
            self.protocol_preview_appendix_column_weights
        ):
            self.protocol_preview_appendix_table.columnconfigure(
                column,
                weight=weight,
                uniform="protocol_preview_appendix_columns",
            )
        if not tasks:
            self.protocol_preview_appendix_title.grid_remove()
            self.protocol_preview_appendix_table.grid_remove()
            if self.protocol_preview_appendix_window is not None:
                self.protocol_preview_canvas.delete(
                    self.protocol_preview_appendix_window
                )
                self.protocol_preview_appendix_window = None
            return

        self.protocol_preview_appendix_title.configure(
            text="ПОСТОЯННЫЕ ЗАДАЧИ:"
        )
        self.protocol_preview_appendix_title.grid()
        self.protocol_preview_appendix_table.grid()
        if self.protocol_preview_appendix_window is None:
            self.protocol_preview_appendix_window = (
                self.protocol_preview_canvas.create_window(
                    (0, 0),
                    window=self.protocol_preview_appendix_document,
                    anchor="nw",
                )
            )
        headers = PROTOCOL_APPENDIX_TABLE_HEADERS
        for column, title in enumerate(headers):
            self._add_protocol_preview_table_cell(
                0,
                column,
                title,
                is_header=True,
                table=self.protocol_preview_appendix_table,
                label_collection=self.protocol_preview_appendix_table_labels,
            )

        loading_label = tk.Label(
            self.protocol_preview_appendix_table,
            text="Загрузка строк…",
            background=PROTOCOL_PREVIEW_BACKGROUND,
            foreground=PROTOCOL_PREVIEW_FOREGROUND,
            font=("Times New Roman", 9),
            anchor="w",
            padx=4,
            pady=4,
        )
        loading_label.grid(
            row=1,
            column=0,
            columnspan=len(headers),
            sticky="w",
        )

        def render_appendix_row(task_index):
            task = tasks[task_index]
            organizations = appendix_organizations[task_index]
            row = task_index + 1
            self._add_protocol_preview_table_cell(
                row,
                0,
                str(row),
                table=self.protocol_preview_appendix_table,
                label_collection=self.protocol_preview_appendix_table_labels,
            )
            self._add_protocol_preview_table_cell(
                row,
                1,
                task.get("content", ""),
                justify="fill",
                anchor="w",
                table=self.protocol_preview_appendix_table,
                label_collection=self.protocol_preview_appendix_table_labels,
            )
            self._add_protocol_preview_table_cell(
                row,
                2,
                organizations,
                table=self.protocol_preview_appendix_table,
                label_collection=self.protocol_preview_appendix_table_labels,
            )
            self._add_protocol_preview_table_cell(
                row,
                3,
                "Постоянно",
                table=self.protocol_preview_appendix_table,
                label_collection=self.protocol_preview_appendix_table_labels,
            )

        self._render_protocol_preview_rows_in_batches(
            self.protocol_preview_appendix_table,
            tasks,
            render_appendix_row,
            loading_label,
        )

    def _render_protocol_preview_rows_in_batches(
        self,
        table,
        rows,
        render_row,
        loading_label,
    ):
        generation = self._protocol_preview_render_generation
        next_row = 0
        batch_size = 10

        def render_next_batch():
            nonlocal next_row
            if (
                self._closing
                or generation != self._protocol_preview_render_generation
                or not table.winfo_exists()
            ):
                return

            end_row = min(next_row + batch_size, len(rows))
            for row_index in range(next_row, end_row):
                render_row(row_index)
            next_row = end_row
            if next_row < len(rows):
                self.after(1, render_next_batch)
                return

            loading_label.destroy()
            self.after_idle(self._update_protocol_preview_scrollregion)

        self.after(1, render_next_batch)

    def _add_protocol_preview_table_cell(
        self,
        row,
        column,
        text,
        is_header=False,
        justify="center",
        anchor="center",
        table=None,
        label_collection=None,
    ):
        table_widget = (
            self.protocol_preview_table if table is None else table
        )
        labels = (
            self.protocol_preview_table_labels
            if label_collection is None
            else label_collection
        )
        font = (
            ("Times New Roman", 9, "bold")
            if is_header
            else ("Times New Roman", 10)
        )
        if justify == "fill":
            cell = tk.Frame(
                table_widget,
                background=PROTOCOL_PREVIEW_BACKGROUND,
                highlightbackground=PROTOCOL_PREVIEW_FOREGROUND,
                highlightthickness=1,
            )
            cell.grid(
                row=row,
                column=column,
                sticky="nsew",
            )
            label = JustifiedParagraph(
                cell,
                font,
                foreground=PROTOCOL_PREVIEW_FOREGROUND,
                horizontal_padding=4,
                vertical_padding=2,
            )
            label.set_text(text)
            label.pack(fill="both", expand=True)
        else:
            label = tk.Label(
                table_widget,
                text=text,
                background=PROTOCOL_PREVIEW_BACKGROUND,
                foreground=PROTOCOL_PREVIEW_FOREGROUND,
                highlightbackground=PROTOCOL_PREVIEW_FOREGROUND,
                highlightthickness=1,
                font=font,
                justify=justify,
                anchor=anchor,
                wraplength=250,
                padx=3,
                pady=2 if column == 2 else 4,
            )
            label.grid(
                row=row,
                column=column,
                sticky="nsew",
            )
        if not isinstance(label, JustifiedParagraph):
            label._protocol_preview_base_font = font
        labels.append((label, column))

    def _resize_protocol_preview_labels(self, event):
        content_width = max(
            1,
            event.width - 2 * self.protocol_preview_page_margin,
        )
        for label in self.protocol_preview_labels:
            label.configure(wraplength=max(80, content_width - 24))
        for labels, column_weights in (
            (self.protocol_preview_table_labels, (7, 36, 40, 17)),
            (
                self.protocol_preview_appendix_table_labels,
                self.protocol_preview_appendix_column_weights,
            ),
            (
                self.protocol_preview_basis_table_labels,
                (6, 30, 35, 13, 16),
            ),
        ):
            total_weight = sum(column_weights)
            for label, column in labels:
                if isinstance(label, JustifiedParagraph):
                    continue
                column_width = (
                    content_width * column_weights[column] // total_weight
                )
                label.configure(wraplength=max(24, column_width - 20))
        if hasattr(self, "protocol_preview_acknowledgment_labels"):
            for label, column in self.protocol_preview_acknowledgment_labels:
                label.configure(
                    wraplength=max(
                        80,
                        int(content_width * 0.5) - 12,
                    )
                )

    def _build_settings_page(self, parent):
        self.settings_view = ttk.Frame(parent, style="App.TFrame")
        self.settings_view.grid(
            row=0,
            column=0,
            rowspan=3,
            sticky="nsew",
        )
        self.settings_view.grid_remove()
        self.settings_view.columnconfigure(0, weight=1)
        self.settings_view.rowconfigure(1, weight=1)

        header = ttk.Frame(self.settings_view, style="App.TFrame")
        header.grid(row=0, column=0, sticky="ew", padx=32, pady=(26, 18))
        ttk.Label(header, text="Настройки", style="PageTitle.TLabel").pack(anchor="w")
        ttk.Label(
            header,
            text="Параметры подключения внешних сервисов",
            style="PageSubtitle.TLabel",
        ).pack(anchor="w", pady=(4, 0))

        settings_content = ttk.Frame(self.settings_view, style="App.TFrame")
        settings_content.grid(
            row=1,
            column=0,
            sticky="nsew",
            padx=32,
            pady=(14, 32),
        )
        settings_content.columnconfigure(0, weight=1)
        settings_content.rowconfigure(0, weight=1)
        self.settings_canvas = tk.Canvas(
            settings_content,
            background=COLORS["window"],
            highlightthickness=0,
            borderwidth=0,
        )
        self.settings_canvas.grid(row=0, column=0, sticky="nsew")
        settings_scrollbar = ttk.Scrollbar(
            settings_content,
            orient="vertical",
            command=self.settings_canvas.yview,
            style="FieldNote.Vertical.TScrollbar",
        )
        settings_scrollbar.grid(row=0, column=1, sticky="ns")
        self.settings_canvas.configure(yscrollcommand=settings_scrollbar.set)
        card = tk.Frame(
            self.settings_canvas,
            background=COLORS["surface"],
            highlightbackground=COLORS["border"],
            highlightthickness=1,
        )
        card_window = self.settings_canvas.create_window(
            (0, 0),
            window=card,
            anchor="nw",
        )
        card.bind(
            "<Configure>",
            lambda _event: self.settings_canvas.configure(
                scrollregion=self.settings_canvas.bbox("all")
            ),
        )
        self.settings_canvas.bind(
            "<Configure>",
            lambda event: self.settings_canvas.itemconfigure(
                card_window,
                width=event.width,
            ),
        )
        card.columnconfigure(0, weight=1)

        feedback = ttk.Frame(
            card,
            style="Surface.TFrame",
            padding=(24, 24, 24, 20),
        )
        feedback.grid(row=0, column=0, sticky="ew")
        feedback.columnconfigure(0, weight=1)
        ttk.Label(
            feedback,
            text="Обратная связь",
            style="Section.TLabel",
        ).grid(row=0, column=0, sticky="w")
        feedback_message = tk.Label(
            feedback,
            text=(
                "Я развиваю этот проект в одиночку и буду рад любой обратной "
                "связи. Если столкнулись с ошибкой, по возможности "
                "прикрепите скриншот и опишите, что пошло не так — это очень "
                "поможет всё исправить."
            ),
            background=COLORS["surface"],
            foreground=COLORS["text"],
            font=("Segoe UI", 10),
            anchor="w",
            justify="left",
            wraplength=600,
        )
        feedback_message.grid(
            row=1,
            column=0,
            sticky="ew",
            pady=(10, 0),
        )
        feedback.bind(
            "<Configure>",
            lambda event: feedback_message.configure(
                wraplength=max(300, event.width - 48)
            ),
        )
        feedback_contact = ttk.Frame(feedback, style="Surface.TFrame")
        feedback_contact.grid(
            row=2,
            column=0,
            sticky="w",
            pady=(16, 0),
        )
        ttk.Label(
            feedback_contact,
            text="Пишите по адресу:",
            style="Section.TLabel",
        ).grid(row=0, column=0, sticky="w", padx=(0, 10))
        tk.Label(
            feedback_contact,
            text=FEEDBACK_EMAIL,
            background=COLORS["surface"],
            foreground=COLORS["accent"],
            font=("Segoe UI", 10, "bold"),
        ).grid(row=0, column=1, sticky="w", padx=(0, 14))
        tk.Button(
            feedback_contact,
            text="Скопировать почту",
            command=self._copy_feedback_email,
            background=COLORS["surface_alt"],
            foreground=COLORS["text"],
            activebackground=COLORS["border"],
            activeforeground=COLORS["text"],
            borderwidth=0,
            relief="flat",
            font=("Segoe UI", 9),
            padx=14,
            pady=8,
            cursor="hand2",
        ).grid(row=0, column=2, sticky="w")
        self.feedback_copy_status = tk.Label(
            feedback,
            text="",
            background=COLORS["surface"],
            foreground=COLORS["accent"],
            font=("Segoe UI", 9),
            anchor="w",
        )
        self.feedback_copy_status.grid(
            row=3,
            column=0,
            sticky="w",
            pady=(8, 0),
        )
        tk.Frame(card, height=1, background=COLORS["border"]).grid(
            row=1,
            column=0,
            sticky="ew",
            padx=24,
        )

        form = ttk.Frame(card, style="Surface.TFrame")
        form.grid(row=2, column=0, sticky="ew", padx=24, pady=24)
        form.columnconfigure(0, weight=1)

        ttk.Label(
            form,
            text="Подключение данных ЕГРЮЛ через dadata.ru",
            style="Section.TLabel",
        ).grid(row=0, column=0, sticky="w")
        tk.Label(
            form,
            text="API",
            background=COLORS["surface"],
            foreground=COLORS["muted"],
            font=("Segoe UI", 9),
            anchor="w",
        ).grid(row=1, column=0, sticky="ew", pady=(18, 6))

        self.api_key_entry = ttk.Entry(
            form,
            style="Dark.TEntry",
            show="*",
        )
        self.api_key_entry.grid(row=2, column=0, sticky="ew")
        self.api_key_saved = API_KEY_PATH.exists()
        self.api_key_length = 0
        if self.api_key_saved:
            try:
                self.api_key_length = len(self._load_api_key())
            except (OSError, UnicodeDecodeError) as error:
                messagebox.showerror(
                    "Не удалось прочитать ключ",
                    str(error),
                    parent=self,
                )
        self.api_key_is_masked = self.api_key_saved
        if self.api_key_is_masked:
            self.api_key_entry.insert(0, "*" * self.api_key_length)
        self.api_key_entry.bind("<FocusIn>", self._edit_api_key)
        self.api_key_entry.bind("<FocusOut>", self._mask_api_key)
        self._bind_paste(self.api_key_entry, lambda _widget: None)

        tk.Label(
            form,
            text="Ключ хранится в зашифрованном виде и доступен только вашей учетной записи Windows.",
            background=COLORS["surface"],
            foreground=COLORS["muted"],
            font=("Segoe UI", 9),
            anchor="w",
            wraplength=700,
            justify="left",
        ).grid(row=3, column=0, sticky="ew", pady=(8, 18))

        actions = ttk.Frame(form, style="Surface.TFrame")
        actions.grid(row=4, column=0, sticky="ew")
        tk.Button(
            actions,
            text="Сохранить",
            command=self._save_api_key_from_form,
            background=COLORS["accent"],
            foreground="#0B1220",
            activebackground=COLORS["accent_hover"],
            activeforeground="#0B1220",
            borderwidth=0,
            relief="flat",
            font=("Segoe UI", 9, "bold"),
            padx=14,
            pady=8,
            cursor="hand2",
        ).pack(side="left")
        tk.Button(
            actions,
            text="Удалить ключ",
            command=self._clear_api_key,
            background=COLORS["surface_alt"],
            foreground=COLORS["text"],
            activebackground=COLORS["border"],
            activeforeground=COLORS["text"],
            borderwidth=0,
            relief="flat",
            font=("Segoe UI", 9),
            padx=14,
            pady=8,
            cursor="hand2",
        ).pack(side="left", padx=(10, 0))
        tk.Button(
            actions,
            text="Инструкция",
            command=self._show_dadata_instruction,
            background=COLORS["surface_alt"],
            foreground=COLORS["text"],
            activebackground=COLORS["border"],
            activeforeground=COLORS["text"],
            borderwidth=0,
            relief="flat",
            font=("Segoe UI", 9),
            padx=14,
            pady=8,
            cursor="hand2",
        ).pack(side="left", padx=(10, 0))
        self.api_key_status = tk.Label(
            form,
            text="",
            background=COLORS["surface"],
            foreground=COLORS["muted"],
            font=("Segoe UI", 9),
            anchor="w",
        )
        self.api_key_status.grid(row=5, column=0, sticky="ew", pady=(12, 0))

        ttk.Separator(form, orient="horizontal").grid(
            row=6,
            column=0,
            sticky="ew",
            pady=(24, 20),
        )
        ttk.Label(
            form,
            text="Подключение Telegram-бота",
            style="Section.TLabel",
        ).grid(row=7, column=0, sticky="w")
        tk.Label(
            form,
            text="Токен бота",
            background=COLORS["surface"],
            foreground=COLORS["muted"],
            font=("Segoe UI", 9),
            anchor="w",
        ).grid(row=8, column=0, sticky="ew", pady=(18, 6))
        self.telegram_bot_token_entry = ttk.Entry(
            form,
            style="Dark.TEntry",
            show="*",
        )
        self.telegram_bot_token_entry.grid(row=9, column=0, sticky="ew")
        self.telegram_settings_saved = TELEGRAM_SETTINGS_PATH.exists()
        self.telegram_settings_configured = False
        self.telegram_token_length = 0
        telegram_settings = {}
        if self.telegram_settings_saved:
            try:
                telegram_settings = self._load_telegram_settings()
                self.telegram_token_length = len(
                    telegram_settings["bot_token"]
                )
            except (OSError, UnicodeDecodeError, ValueError) as error:
                self.telegram_settings_saved = False
                messagebox.showerror(
                    "Не удалось прочитать настройки Telegram",
                    str(error),
                    parent=self,
                )
        self.telegram_settings_configured = bool(
            telegram_settings.get("bot_token", "").strip()
            and telegram_settings.get("chat_id", "").strip()
        )
        self.telegram_token_is_masked = self.telegram_settings_saved
        if self.telegram_token_is_masked:
            self.telegram_bot_token_entry.insert(
                0,
                "*" * self.telegram_token_length,
            )
        self.telegram_bot_token_entry.bind(
            "<FocusIn>",
            self._edit_telegram_bot_token,
        )
        self.telegram_bot_token_entry.bind(
            "<FocusOut>",
            self._mask_telegram_bot_token,
        )
        self._bind_paste(
            self.telegram_bot_token_entry,
            lambda _widget: None,
        )

        tk.Label(
            form,
            text="ID чата",
            background=COLORS["surface"],
            foreground=COLORS["muted"],
            font=("Segoe UI", 9),
            anchor="w",
        ).grid(row=10, column=0, sticky="ew", pady=(14, 6))
        self.telegram_chat_id_entry = ttk.Entry(
            form,
            style="Dark.TEntry",
        )
        self.telegram_chat_id_entry.grid(row=11, column=0, sticky="ew")
        if telegram_settings:
            self.telegram_chat_id_entry.insert(
                0,
                telegram_settings["chat_id"],
            )
        self._bind_paste(
            self.telegram_chat_id_entry,
            lambda _widget: None,
        )

        tk.Label(
            form,
            text=(
                "Токен и ID чата хранятся локально в зашифрованном виде "
                "и доступны только вашей учетной записи Windows.\n"
                "Убедитесь, что указан верный ID чата и отправка сводок "
                "разрешена правилами безопасности вашей компании."
            ),
            background=COLORS["surface"],
            foreground=COLORS["muted"],
            font=("Segoe UI", 9),
            anchor="w",
            wraplength=700,
            justify="left",
        ).grid(row=12, column=0, sticky="ew", pady=(8, 18))

        telegram_actions = ttk.Frame(form, style="Surface.TFrame")
        telegram_actions.grid(row=13, column=0, sticky="ew")
        tk.Button(
            telegram_actions,
            text="Сохранить",
            command=self._save_telegram_settings,
            background=COLORS["accent"],
            foreground="#0B1220",
            activebackground=COLORS["accent_hover"],
            activeforeground="#0B1220",
            borderwidth=0,
            relief="flat",
            font=("Segoe UI", 9, "bold"),
            padx=14,
            pady=8,
            cursor="hand2",
        ).pack(side="left")
        tk.Button(
            telegram_actions,
            text="Удалить настройки",
            command=self._clear_telegram_settings,
            background=COLORS["surface_alt"],
            foreground=COLORS["text"],
            activebackground=COLORS["border"],
            activeforeground=COLORS["text"],
            borderwidth=0,
            relief="flat",
            font=("Segoe UI", 9),
            padx=14,
            pady=8,
            cursor="hand2",
        ).pack(side="left", padx=(10, 0))
        self.telegram_settings_status = tk.Label(
            form,
            text="",
            background=COLORS["surface"],
            foreground=COLORS["muted"],
            font=("Segoe UI", 9),
            anchor="w",
        )
        self.telegram_settings_status.grid(
            row=14,
            column=0,
            sticky="ew",
            pady=(12, 0),
        )
        ttk.Separator(form, orient="horizontal").grid(
            row=15,
            column=0,
            sticky="ew",
            pady=(24, 20),
        )
        ttk.Label(
            form,
            text="Резервная копия данных",
            style="Section.TLabel",
        ).grid(row=16, column=0, sticky="w")
        tk.Label(
            form,
            text=(
                "Экспортируйте базу приложения в файл SFieldNote с датой "
                "создания или восстановите данные из ранее сохранённой базы. "
                "Импорт заменит текущие данные."
            ),
            background=COLORS["surface"],
            foreground=COLORS["muted"],
            font=("Segoe UI", 9),
            anchor="w",
            wraplength=700,
            justify="left",
        ).grid(row=17, column=0, sticky="ew", pady=(8, 12))
        backup_actions = ttk.Frame(form, style="Surface.TFrame")
        backup_actions.grid(row=18, column=0, sticky="w")
        for label, command in (
            ("Экспортировать данные", self._export_application_data),
            ("Импортировать данные", self._import_application_data),
        ):
            tk.Button(
                backup_actions,
                text=label,
                command=command,
                background=COLORS["surface_alt"],
                foreground=COLORS["text"],
                activebackground=COLORS["border"],
                activeforeground=COLORS["text"],
                borderwidth=0,
                relief="flat",
                font=("Segoe UI", 9),
                padx=14,
                pady=8,
                cursor="hand2",
            ).pack(side="left", padx=(0, 8))

        ttk.Separator(form, orient="horizontal").grid(
            row=19,
            column=0,
            sticky="ew",
            pady=(24, 20),
        )
        ttk.Label(
            form,
            text="Лицензия MIT",
            style="Section.TLabel",
        ).grid(row=20, column=0, sticky="w")
        tk.Label(
            form,
            text="Можно повторно прочитать текст лицензии MIT.",
            background=COLORS["surface"],
            foreground=COLORS["muted"],
            font=("Segoe UI", 9),
            anchor="w",
        ).grid(row=21, column=0, sticky="ew", pady=(8, 12))
        tk.Button(
            form,
            text="Прочитать лицензию",
            command=self._show_license_from_settings,
            background=COLORS["surface_alt"],
            foreground=COLORS["text"],
            activebackground=COLORS["border"],
            activeforeground=COLORS["text"],
            borderwidth=0,
            relief="flat",
            font=("Segoe UI", 9),
            padx=14,
            pady=8,
            cursor="hand2",
        ).grid(row=22, column=0, sticky="w")

    @staticmethod
    def _validate_application_backup(path):
        required_columns = {
            "object_settings": {"key", "value"},
            "responsible_persons": {
                "id",
                "position",
                "organization",
                "full_name",
                "sort_order",
            },
            "contractors": {
                "id",
                "inn",
                "organization_name",
                "email",
                "legal_address",
                "is_our_organization",
            },
            "contractor_responsible_persons": {
                "id",
                "contractor_id",
                "full_name",
                "authority_document",
                "sort_order",
            },
            "contractor_contracts": {
                "id",
                "contractor_id",
                "contract_number",
                "contract_date",
                "contract_subject",
                "sort_order",
            },
            "protocols": {
                "id",
                "protocol_number",
                "protocol_date",
                "snapshot_json",
                "created_at",
            },
        }
        with closing(
            sqlite3.connect(
                f"{path.resolve().as_uri()}?mode=ro",
                uri=True,
            )
        ) as connection:
            integrity = connection.execute(
                "PRAGMA integrity_check"
            ).fetchone()
            if not integrity or integrity[0] != "ok":
                raise ValueError("Файл базы данных повреждён.")
            for table, expected_columns in required_columns.items():
                columns = {
                    row[1]
                    for row in connection.execute(
                        f"PRAGMA table_info({table})"
                    )
                }
                if not expected_columns.issubset(columns):
                    raise ValueError(
                        f"Файл не является резервной копией FieldNote: "
                        f"в таблице «{table}» отсутствуют данные."
                    )
            for (snapshot_json,) in connection.execute(
                "SELECT snapshot_json FROM protocols"
            ):
                snapshot = json.loads(snapshot_json)
                if not isinstance(snapshot, dict):
                    raise ValueError(
                        "В резервной копии найдены некорректные данные "
                        "протокола."
                    )

    @staticmethod
    def _restore_application_database(staging_path):
        with closing(sqlite3.connect(staging_path)) as source, closing(
            sqlite3.connect(DB_PATH)
        ) as destination:
            source.backup(destination)

    def _export_application_data(self):
        selected_path = filedialog.asksaveasfilename(
            parent=self,
            title="Экспортировать данные FieldNote",
            initialfile=f"SFieldNote ({datetime.now():%d.%m.%Y}).db",
            defaultextension=".db",
            filetypes=(("База данных SQLite", "*.db"),),
        )
        if not selected_path:
            return
        destination_path = Path(selected_path).resolve()
        if destination_path == DB_PATH.resolve():
            messagebox.showerror(
                "Неверный файл экспорта",
                "Нельзя перезаписать рабочую базу данных приложения.",
                parent=self,
            )
            return
        try:
            with closing(sqlite3.connect(DB_PATH)) as source, closing(
                sqlite3.connect(destination_path)
            ) as destination:
                source.backup(destination)
        except (OSError, sqlite3.Error) as error:
            messagebox.showerror(
                "Не удалось экспортировать данные",
                str(error),
                parent=self,
            )
            return
        messagebox.showinfo(
            "Экспорт завершён",
            f"Резервная копия сохранена:\n{destination_path}",
            parent=self,
        )

    def _import_application_data(self):
        selected_path = filedialog.askopenfilename(
            parent=self,
            title="Выберите резервную копию FieldNote",
            filetypes=(("База данных SQLite", "*.db *.sqlite *.sqlite3"),),
        )
        if not selected_path:
            return
        source_path = Path(selected_path).resolve()
        if source_path == DB_PATH.resolve():
            messagebox.showwarning(
                "Импорт данных",
                "Выбрана текущая рабочая база данных.",
                parent=self,
            )
            return
        if not messagebox.askyesno(
            "Заменить текущие данные?",
            (
                "Текущая база данных будет заменена выбранной резервной "
                "копией. Перед заменой файл будет проверен. Продолжить?"
            ),
            parent=self,
            yes_text="Импортировать",
            no_text="Отмена",
        ):
            return

        staging_path = DB_PATH.with_name(
            f"{DB_PATH.name}.import-{uuid.uuid4().hex}.tmp"
        )
        try:
            self._flush_pending_field_saves()
            self._validate_application_backup(source_path)
            with closing(sqlite3.connect(source_path)) as source, closing(
                sqlite3.connect(staging_path)
            ) as staging:
                source.backup(staging)
            self._validate_application_backup(staging_path)
            self._restore_application_database(staging_path)
            staging_path.unlink()
        except (
            OSError,
            sqlite3.Error,
            TypeError,
            ValueError,
        ) as error:
            if staging_path.exists():
                staging_path.unlink()
            messagebox.showerror(
                "Не удалось импортировать данные",
                str(error),
                parent=self,
            )
            return

        messagebox.showinfo(
            "Импорт завершён",
            (
                "Данные восстановлены. Приложение закроется, чтобы открыть "
                "импортированную базу при следующем запуске."
            ),
            parent=self,
        )
        self._closing = True
        self.destroy()

    def _show_dadata_instruction(self):
        dialog = tk.Toplevel(self)
        dialog.title("Инструкция по подключению DaData")
        dialog.configure(background=COLORS["window"])
        dialog.transient(self)
        dialog.resizable(True, True)
        dialog.minsize(580, 500)
        dialog.geometry("700x600")
        dialog.columnconfigure(0, weight=1)
        dialog.rowconfigure(0, weight=1)

        content = tk.Frame(
            dialog,
            background=COLORS["surface"],
            highlightbackground=COLORS["border"],
            highlightthickness=1,
            padx=22,
            pady=20,
        )
        content.grid(row=0, column=0, sticky="nsew", padx=1, pady=1)
        content.columnconfigure(0, weight=1)
        content.rowconfigure(2, weight=1)

        tk.Label(
            content,
            text="Как подключить данные ЕГРЮЛ",
            background=COLORS["surface"],
            foreground=COLORS["text"],
            font=("Segoe UI", 12, "bold"),
            anchor="w",
        ).grid(row=0, column=0, sticky="ew")
        tk.Label(
            content,
            text="Для подключения понадобится API-ключ DaData.",
            background=COLORS["surface"],
            foreground=COLORS["muted"],
            font=("Segoe UI", 9),
            anchor="w",
        ).grid(row=1, column=0, sticky="ew", pady=(5, 14))

        instructions_frame = tk.Frame(
            content,
            background=COLORS["surface_alt"],
        )
        instructions_frame.grid(row=2, column=0, sticky="nsew")
        instructions_frame.columnconfigure(0, weight=1)
        instructions_frame.rowconfigure(0, weight=1)
        instructions = tk.Text(
            instructions_frame,
            wrap="word",
            background=COLORS["surface_alt"],
            foreground=COLORS["text"],
            selectbackground=COLORS["accent"],
            selectforeground="#0B1220",
            relief="flat",
            borderwidth=0,
            padx=18,
            pady=16,
            font=("Segoe UI", 10),
            cursor="arrow",
        )
        instructions.grid(row=0, column=0, sticky="nsew")
        scrollbar = ttk.Scrollbar(
            instructions_frame,
            orient="vertical",
            command=instructions.yview,
            style="FieldNote.Vertical.TScrollbar",
        )
        scrollbar.grid(row=0, column=1, sticky="ns")
        instructions.configure(yscrollcommand=scrollbar.set)
        instructions.tag_configure(
            "step",
            foreground=COLORS["accent"],
            font=("Segoe UI", 10, "bold"),
            spacing1=8,
            spacing3=3,
        )
        instructions.tag_configure(
            "body",
            font=("Segoe UI", 10),
            spacing3=8,
        )
        instructions.tag_configure(
            "bullet",
            lmargin1=18,
            lmargin2=34,
            font=("Segoe UI", 9),
            spacing3=4,
        )
        instructions.tag_configure(
            "bullet_bold",
            lmargin1=18,
            lmargin2=34,
            font=("Segoe UI", 9, "bold"),
            spacing3=4,
        )
        for heading, paragraph in (
            (
                "1. Создайте аккаунт",
                "Перейдите на официальный сайт DaData.ru "
                "(https://dadata.ru/) и нажмите «Войти» или "
                "«Зарегистрироваться» в правом верхнем углу.",
            ),
            (
                "2. Подтвердите почту",
                "Укажите email, придумайте пароль и перейдите по ссылке "
                "из письма, которое придёт на указанную почту. После "
                "подтверждения API-ключ сгенерируется автоматически.",
            ),
            (
                "3. Скопируйте API-ключ",
                "В личном кабинете откройте «Профиль» → «API-ключи». "
                "Там будут указаны два ключа:",
            ),
        ):
            instructions.insert("end", heading + "\n", "step")
            instructions.insert("end", paragraph + "\n", "body")
            if heading.startswith("3."):
                instructions.insert(
                    "end",
                    "• API-ключ (40 символов) — основной ключ для получения "
                    "данных ЕГРЮЛ.\n",
                    "bullet_bold",
                )
                instructions.insert(
                    "end",
                    "• Секретный ключ — нужен только для платного API "
                    "стандартизации; для поиска по ЕГРЮЛ он не требуется.\n",
                    "bullet",
                )
        instructions.insert("end", "4. Вставьте API-ключ\n", "step")
        instructions.insert(
            "end",
            "Вставьте скопированный API-ключ в поле «API» в настройках "
            "приложения и нажмите «Сохранить».",
            "body",
        )
        instructions.configure(state="disabled")

        actions = tk.Frame(content, background=COLORS["surface"])
        actions.grid(row=3, column=0, sticky="e", pady=(14, 0))
        tk.Button(
            actions,
            text="Закрыть",
            command=dialog.destroy,
            background=COLORS["accent"],
            foreground="#0B1220",
            activebackground=COLORS["accent_hover"],
            activeforeground="#0B1220",
            borderwidth=0,
            relief="flat",
            font=("Segoe UI", 9, "bold"),
            padx=18,
            pady=8,
            cursor="hand2",
        ).pack()

        dialog.bind("<Escape>", lambda _event: dialog.destroy())
        dialog.protocol("WM_DELETE_WINDOW", dialog.destroy)
        dialog.update_idletasks()
        x = self.winfo_rootx() + (self.winfo_width() - dialog.winfo_width()) // 2
        y = self.winfo_rooty() + (self.winfo_height() - dialog.winfo_height()) // 2
        dialog.geometry(f"+{max(0, x)}+{max(0, y)}")
        self._darken_system_title_bar(dialog)
        dialog.grab_set()
        dialog.focus_set()
        self.wait_window(dialog)

    def _edit_api_key(self, _event):
        if self.api_key_is_masked:
            self.api_key_entry.delete(0, tk.END)
            self.api_key_is_masked = False

    def _mask_api_key(self, _event):
        if self.api_key_saved and not self.api_key_entry.get():
            self.api_key_entry.insert(0, "*" * self.api_key_length)
            self.api_key_is_masked = True

    def _save_api_key_from_form(self):
        if self.api_key_is_masked:
            return
        value = self.api_key_entry.get().strip()
        if not value:
            if not self.api_key_saved:
                messagebox.showwarning(
                    "Настройки",
                    "Введите API-ключ dadata.ru.",
                    parent=self,
                )
            return
        try:
            encrypted_value = _protect_api_key(value.encode("utf-8"))
            temporary_path = API_KEY_PATH.with_name(API_KEY_PATH.name + ".tmp")
            temporary_path.write_bytes(encrypted_value)
            temporary_path.replace(API_KEY_PATH)
        except OSError as error:
            messagebox.showerror(
                "Не удалось сохранить ключ",
                str(error),
                parent=self,
            )
            return

        self.api_key_saved = True
        self.api_key_length = len(value)
        self.api_key_is_masked = True
        self.api_key_entry.delete(0, tk.END)
        self.api_key_entry.insert(0, "*" * self.api_key_length)
        self.api_key_status.configure(text="Ключ сохранен в зашифрованном виде.")

    def _clear_api_key(self):
        try:
            if API_KEY_PATH.exists():
                API_KEY_PATH.unlink()
        except OSError as error:
            messagebox.showerror(
                "Не удалось удалить ключ",
                str(error),
                parent=self,
            )
            return

        self.api_key_saved = False
        self.api_key_length = 0
        self.api_key_is_masked = False
        self.api_key_entry.delete(0, tk.END)
        self.api_key_status.configure(text="Сохраненный ключ удален.")

    def _load_api_key(self):
        try:
            encrypted_value = API_KEY_PATH.read_bytes()
        except FileNotFoundError:
            return ""
        return _unprotect_api_key(encrypted_value).decode("utf-8")

    def _edit_telegram_bot_token(self, _event):
        if self.telegram_token_is_masked:
            self.telegram_bot_token_entry.delete(0, tk.END)
            self.telegram_token_is_masked = False

    def _mask_telegram_bot_token(self, _event):
        if (
            self.telegram_settings_saved
            and not self.telegram_bot_token_entry.get()
        ):
            self.telegram_bot_token_entry.insert(
                0,
                "*" * self.telegram_token_length,
            )
            self.telegram_token_is_masked = True

    def _save_telegram_settings(self):
        if self.telegram_token_is_masked:
            try:
                bot_token = self._load_telegram_settings()["bot_token"]
            except (OSError, UnicodeDecodeError, ValueError) as error:
                messagebox.showerror(
                    "Не удалось прочитать настройки Telegram",
                    str(error),
                    parent=self,
                )
                return
        else:
            bot_token = self.telegram_bot_token_entry.get().strip()
        chat_id = self.telegram_chat_id_entry.get().strip()

        if not bot_token or not chat_id:
            messagebox.showwarning(
                "Настройки Telegram",
                "Введите токен бота и ID чата.",
                parent=self,
            )
            return

        settings_json = json.dumps(
            {"bot_token": bot_token, "chat_id": chat_id},
            ensure_ascii=False,
        ).encode("utf-8")
        try:
            encrypted_value = _protect_local_secret(
                settings_json,
                "Sablin's FieldNote Telegram bot settings",
            )
            temporary_path = TELEGRAM_SETTINGS_PATH.with_name(
                TELEGRAM_SETTINGS_PATH.name + ".tmp"
            )
            temporary_path.write_bytes(encrypted_value)
            temporary_path.replace(TELEGRAM_SETTINGS_PATH)
        except OSError as error:
            messagebox.showerror(
                "Не удалось сохранить настройки Telegram",
                str(error),
                parent=self,
            )
            return

        self.telegram_settings_saved = True
        self.telegram_settings_configured = True
        self.telegram_token_length = len(bot_token)
        self.telegram_token_is_masked = True
        self.telegram_bot_token_entry.delete(0, tk.END)
        self.telegram_bot_token_entry.insert(
            0,
            "*" * self.telegram_token_length,
        )
        self.telegram_settings_status.configure(
            text="Настройки сохранены в зашифрованном виде."
        )
        self._update_protocol_telegram_button_visibility()

    def _clear_telegram_settings(self):
        try:
            if TELEGRAM_SETTINGS_PATH.exists():
                TELEGRAM_SETTINGS_PATH.unlink()
        except OSError as error:
            messagebox.showerror(
                "Не удалось удалить настройки Telegram",
                str(error),
                parent=self,
            )
            return

        self.telegram_settings_saved = False
        self.telegram_settings_configured = False
        self.telegram_token_length = 0
        self.telegram_token_is_masked = False
        self.telegram_bot_token_entry.delete(0, tk.END)
        self.telegram_chat_id_entry.delete(0, tk.END)
        self.telegram_settings_status.configure(
            text="Настройки Telegram удалены."
        )
        self._update_protocol_telegram_button_visibility()

    @staticmethod
    def _load_telegram_settings():
        try:
            encrypted_value = TELEGRAM_SETTINGS_PATH.read_bytes()
        except FileNotFoundError:
            return {"bot_token": "", "chat_id": ""}
        settings = json.loads(
            _unprotect_local_secret(encrypted_value).decode("utf-8")
        )
        if (
            not isinstance(settings, dict)
            or not isinstance(settings.get("bot_token"), str)
            or not isinstance(settings.get("chat_id"), str)
        ):
            raise ValueError("Настройки Telegram имеют неверный формат.")
        return settings

    def _send_protocol_analytics_to_telegram(self):
        snapshot = self.protocol_current_snapshot
        if snapshot is None or self.protocol_current_id is None:
            messagebox.showerror(
                "Не удалось отправить аналитику",
                "Сначала откройте сохранённый протокол из базы.",
                parent=self,
            )
            return

        try:
            telegram_settings = self._load_telegram_settings()
        except (OSError, UnicodeDecodeError, ValueError) as error:
            messagebox.showerror(
                "Не удалось прочитать настройки Telegram",
                str(error),
                parent=self,
            )
            return
        bot_token = telegram_settings["bot_token"].strip()
        chat_id = telegram_settings["chat_id"].strip()
        if not bot_token or not chat_id:
            messagebox.showwarning(
                "Telegram не настроен",
                "Укажите токен бота и ID чата в разделе «Настройки».",
                parent=self,
            )
            return

        try:
            analytics = _load_protocol_analytics_data(snapshot)
        except sqlite3.Error as error:
            messagebox.showerror(
                "Не удалось загрузить аналитику",
                str(error),
                parent=self,
            )
            return
        except (TypeError, ValueError) as error:
            messagebox.showerror(
                "Не удалось построить аналитику",
                str(error),
                parent=self,
            )
            return

        number = str(snapshot.get("protocol_number") or "—").strip() or "—"
        date = str(snapshot.get("protocol_date") or "—").strip() or "—"
        message = (
            f"АНАЛИТИКА ПРОТОКОЛА СОВЕЩАНИЯ №{number} от {date}г.\n\n"
            "Сводные данные по исполнительской дисциплине и срывам "
            "дедлайнов."
        )
        work_type_counts = _telegram_work_type_counts(snapshot)
        if work_type_counts:
            message += "\n\n" + "\n".join(
                f"{work_type}: {count} шт."
                for work_type, count in work_type_counts
            )
        confirmed = messagebox.askyesno(
            "Подтверждение отправки в Telegram",
            (
                f"Отправить аналитику протокола №{number} от {date}г. "
                f"в Telegram-чат {chat_id}?\n\n"
                "Будут отправлены текст с количеством задач по видам "
                "работ и изображение со сводными показателями и "
                "топ-10 антирейтинга."
            ),
            parent=self,
        )
        if not confirmed:
            return

        self.protocol_preview_telegram_button.configure(
            state="disabled",
            text="Отправка…",
        )
        self._run_in_background(
            lambda: self._send_telegram_analytics_background(
                bot_token,
                chat_id,
                message,
                analytics,
            ),
            self._on_telegram_analytics_sent,
        )

    @staticmethod
    def _send_telegram_analytics_background(
        bot_token,
        chat_id,
        message,
        analytics,
    ):
        try:
            return _send_telegram_analytics(
                bot_token,
                chat_id,
                message,
                analytics,
            )
        except (
            OSError,
            ValueError,
            KeyError,
            TypeError,
            UnicodeError,
            HTTPException,
        ) as error:
            error_message = str(error).replace(bot_token, "[скрыт]")
            return (
                "error",
                f"Не удалось отправить аналитику в Telegram: {error_message}",
            )

    def _on_telegram_analytics_sent(self, result):
        self.protocol_preview_telegram_button.configure(
            state="normal",
            text="Отправить аналитику в Telegram",
        )
        status, message = result
        if status == "success":
            messagebox.showinfo(
                "Telegram",
                message,
                parent=self,
            )
        elif status == "partial":
            messagebox.showwarning(
                "Telegram",
                message,
                parent=self,
            )
        else:
            messagebox.showerror(
                "Не удалось отправить аналитику",
                message,
                parent=self,
            )

    def _refresh_protocol_database(self):
        for widget in self.protocol_database_rows.winfo_children():
            widget.destroy()
        with sqlite3.connect(DB_PATH) as connection:
            protocols = connection.execute(
                """
                SELECT id, protocol_number, protocol_date
                FROM protocols
                ORDER BY id DESC
                """
            ).fetchall()

        if not protocols:
            ttk.Label(
                self.protocol_database_rows,
                text="Подтверждённые протоколы появятся здесь.",
                style="EmptyText.TLabel",
            ).grid(row=0, column=0, sticky="w", pady=8)
            return

        for row, (protocol_id, number, date) in enumerate(protocols):
            number_text = number.strip() or "—"
            date_text = date.strip() or "—"
            protocol_row = ttk.Frame(
                self.protocol_database_rows,
                style="Surface.TFrame",
            )
            protocol_row.grid(
                row=row,
                column=0,
                sticky="ew",
                pady=(0, 8),
            )
            protocol_row.columnconfigure(0, weight=1)
            button = tk.Button(
                protocol_row,
                text=self._protocol_display_name(number_text, date_text),
                command=lambda current_id=protocol_id:
                self._open_saved_protocol(current_id),
                background=COLORS["surface_alt"],
                foreground=COLORS["text"],
                activebackground=COLORS["border"],
                activeforeground=COLORS["text"],
                anchor="w",
                borderwidth=0,
                relief="flat",
                font=("Segoe UI", 10),
                padx=14,
                pady=12,
                cursor="hand2",
            )
            button.grid(row=0, column=0, sticky="nsew")
            delete_button = tk.Button(
                protocol_row,
                text="Удалить",
                command=lambda current_id=protocol_id:
                self._delete_saved_protocol(current_id),
                background=COLORS["surface_alt"],
                foreground="#FCA5A5",
                activebackground=COLORS["border"],
                activeforeground="#FECACA",
                borderwidth=0,
                relief="flat",
                font=("Segoe UI", 9),
                padx=8,
                pady=5,
                cursor="hand2",
            )
            protocol_row.grid_columnconfigure(1, minsize=80)
            delete_button.grid(
                row=0,
                column=1,
                sticky="nsew",
                padx=(8, 0),
            )
        self.protocol_database_rows.columnconfigure(0, weight=1)

    def _on_analytics_period_change(self, _event=None):
        if self.analytics_period_var.get() == "За выбранный период":
            self.analytics_custom_period.pack(
                side="left",
                before=self.analytics_period_apply_button,
            )
            return
        self.analytics_custom_period.pack_forget()
        self._refresh_general_analytics()

    def _refresh_general_analytics(self):
        self.analytics_period_filter.grid()
        self.protocol_analytics_export_button.configure(state="disabled")
        self.protocol_analytics_export_button.pack(
            side="left",
            padx=(0, 8),
        )
        self.protocol_analytics_return_button.pack_forget()

        period = self.analytics_period_var.get()
        try:
            with sqlite3.connect(DB_PATH) as connection:
                protocol_rows = connection.execute(
                    """
                    SELECT id, protocol_number, protocol_date, snapshot_json
                    FROM protocols
                    ORDER BY id DESC
                    """
                ).fetchall()
            protocols = []
            for protocol_id, number, protocol_date, snapshot_json in protocol_rows:
                snapshot = json.loads(snapshot_json)
                if not isinstance(snapshot, dict):
                    raise ValueError(
                        f"Данные протокола №{number} имеют неверный формат."
                    )
                protocols.append(
                    {
                        "id": protocol_id,
                        "number": number,
                        "date": protocol_date,
                        "snapshot": snapshot,
                        "parsed_date": _parse_analytics_date(protocol_date),
                    }
                )
        except sqlite3.Error as error:
            messagebox.showerror(
                "Не удалось загрузить аналитику",
                str(error),
                parent=self,
            )
            return False
        except (TypeError, ValueError) as error:
            messagebox.showerror(
                "Не удалось загрузить аналитику",
                str(error),
                parent=self,
            )
            return False

        start_date = None
        end_date = None
        if period == "За выбранный период":
            start_date = _parse_analytics_date(
                self.analytics_period_start_entry.get()
            )
            end_date = _parse_analytics_date(
                self.analytics_period_end_entry.get()
            )
        try:
            selected_protocols, period_description = (
                _analytics_protocols_for_period(
                    protocols,
                    period,
                    datetime.now().date(),
                    start_date,
                    end_date,
                )
            )
        except ValueError as error:
            messagebox.showerror(
                "Некорректный период",
                str(error),
                parent=self,
            )
            return False

        combined_snapshot = {
            "basis_tasks": [],
            "analytics_basis_tasks": [],
            "absent_organizations": [],
            "show_task_table": period == "По последнему протоколу",
        }
        for protocol in selected_protocols:
            snapshot = protocol["snapshot"]
            basis_tasks = snapshot.get("basis_tasks", [])
            absent_organizations = snapshot.get("absent_organizations", [])
            if not isinstance(basis_tasks, list) or any(
                not isinstance(task, dict) for task in basis_tasks
            ):
                messagebox.showerror(
                    "Не удалось построить аналитику",
                    "Таблица задач одного из протоколов имеет неверный формат.",
                    parent=self,
                )
                return False
            if not isinstance(absent_organizations, list) or any(
                not isinstance(name, str) for name in absent_organizations
            ):
                messagebox.showerror(
                    "Не удалось построить аналитику",
                    "Список отсутствовавших организаций одного из "
                    "протоколов имеет неверный формат.",
                    parent=self,
                )
                return False
            if period == "По последнему протоколу":
                combined_snapshot["basis_tasks"].extend(basis_tasks)
            else:
                combined_snapshot["basis_tasks"].extend(basis_tasks)
            combined_snapshot["absent_organizations"].extend(
                absent_organizations
            )
        if period != "По последнему протоколу":
            combined_snapshot["analytics_basis_tasks"] = (
                _deduplicate_analytics_basis_tasks(selected_protocols)
            )
            combined_snapshot["analytics_protocol_statistics"] = (
                _analytics_protocol_completion_statistics(selected_protocols)
            )
        else:
            combined_snapshot["analytics_basis_tasks"] = (
                combined_snapshot["basis_tasks"]
            )

        subtitle = period_description
        if not selected_protocols:
            subtitle += " · протоколов не найдено"
        refreshed = self._refresh_protocol_analytics(
            snapshot_override=combined_snapshot,
            title_override="Аналитика",
            subtitle_override=subtitle,
        )
        if refreshed and period == "За все время":
            first_protocol_date = min(
                (
                    protocol["parsed_date"]
                    for protocol in selected_protocols
                    if protocol["parsed_date"] is not None
                ),
                default=None,
            )
            if first_protocol_date is not None:
                self.protocol_analytics_pdf_subtitle = (
                    f"За все время (с {first_protocol_date:%d.%m.%Y})"
                )
        return refreshed

    def _refresh_protocol_analytics(
        self,
        snapshot_override=None,
        title_override=None,
        subtitle_override=None,
    ):
        self._protocol_analytics_render_generation += 1
        is_general_analytics = snapshot_override is not None
        if is_general_analytics:
            self.analytics_period_filter.grid()
            self.protocol_analytics_export_button.configure(state="disabled")
            self.protocol_analytics_export_button.pack(
                side="left",
                padx=(0, 8),
            )
            self.protocol_analytics_return_button.pack_forget()
            snapshot = snapshot_override
        else:
            self.analytics_period_filter.grid_remove()
            self.protocol_analytics_export_button.configure(state="normal")
            self.protocol_analytics_export_button.pack(
                side="left",
                padx=(0, 8),
            )
            self.protocol_analytics_return_button.pack(side="left")
            snapshot = self.protocol_current_snapshot
        if snapshot is None or (
            not is_general_analytics and self.protocol_current_id is None
        ):
            messagebox.showerror(
                "Не удалось открыть аналитику",
                "Сначала откройте сохранённый протокол из базы.",
                parent=self,
            )
            self._show_page("protocol_database")
            return False

        try:
            analytics = _load_protocol_analytics_data(snapshot)
        except sqlite3.Error as error:
            messagebox.showerror(
                "Не удалось загрузить справочники аналитики",
                str(error),
                parent=self,
            )
            if not is_general_analytics:
                self._show_page("saved_protocol")
            return False
        except (TypeError, ValueError) as error:
            messagebox.showerror(
                "Не удалось построить аналитику",
                str(error),
                parent=self,
            )
            if not is_general_analytics:
                self._show_page("saved_protocol")
            return False

        self.protocol_analytics_snapshot = snapshot
        self.protocol_analytics_data = analytics
        self.protocol_analytics_is_general = is_general_analytics
        self.protocol_analytics_pdf_title = (
            title_override
            if title_override is not None
            else (
                "Аналитика по протоколу №"
                f'{str(snapshot.get("protocol_number") or "").strip() or "—"} '
                f'от {str(snapshot.get("protocol_date") or "").strip() or "—"}г.'
            )
        )
        self.protocol_analytics_pdf_subtitle = (
            subtitle_override if is_general_analytics else ""
        )
        self.protocol_analytics_title.configure(
            text=self.protocol_analytics_pdf_title
        )
        self.protocol_analytics_subtitle.configure(
            text=(
                subtitle_override
                if subtitle_override is not None
                else (
                    "Статусы, сроки, нагрузка подрядчиков и возможные штрафы"
                )
            )
        )
        for widget in self.protocol_analytics_rows.winfo_children():
            widget.destroy()

        summary = ttk.Frame(
            self.protocol_analytics_rows,
            style="Surface.TFrame",
        )
        summary.pack(fill="x", pady=(0, 16))
        total_fines_text = (
            f'{analytics["total_fines"]:,.2f} ₽'.replace(",", " ")
        )
        if not analytics["fines_complete"]:
            total_fines_text += "*"
        average_shift = analytics["average_shift_days"]
        completion_percentage = (
            f'{analytics["completion_percentage"]:.1f}%'
            .replace(".0%", "%")
        )
        summary_values = (
            (
                "Всего задач",
                analytics["task_count"],
            ),
            (
                "Процент выполнения",
                completion_percentage,
            ),
            (
                "Актуальные задачи",
                analytics["active_task_count"],
            ),
            (
                "Средний сдвиг срока",
                f"{average_shift:.1f} дн. / "
                f'{analytics["average_shift_months"]:.1f} мес.',
            ),
            (
                "Возможные штрафы",
                total_fines_text,
            ),
        )
        for column, (label, value) in enumerate(summary_values):
            card = tk.Frame(
                summary,
                background=COLORS["surface_alt"],
                highlightbackground=COLORS["border"],
                highlightthickness=1,
                padx=14,
                pady=12,
            )
            card.grid(
                row=0,
                column=column,
                sticky="ew",
                padx=(0 if column == 0 else 8, 0),
            )
            summary.columnconfigure(column, weight=1)
            tk.Label(
                card,
                text=str(value),
                background=COLORS["surface_alt"],
                foreground=COLORS["text"],
                font=("Segoe UI", 18, "bold"),
                anchor="w",
            ).pack(fill="x")
            tk.Label(
                card,
                text=label,
                background=COLORS["surface_alt"],
                foreground=COLORS["muted"],
                font=("Segoe UI", 9),
            ).pack(anchor="w", pady=(3, 0))

        charts = ttk.Frame(
            self.protocol_analytics_rows,
            style="Surface.TFrame",
        )
        charts.pack(fill="x", pady=(0, 16))
        for column in range(2):
            charts.columnconfigure(
                column,
                weight=1,
                uniform="analytics_charts",
            )
        chart_data = (
            (
                "Воронка статусов",
                analytics["status_rows"],
                "bar",
            ),
            (
                "Воронка статусов (круговая)",
                analytics["status_rows"],
                "pie",
            ),
        )
        chart_cards = []
        for index, (title, values, chart_type) in enumerate(chart_data):
            column = index
            chart_card = tk.Frame(
                charts,
                background=COLORS["surface_alt"],
                highlightbackground=COLORS["border"],
                highlightthickness=1,
                padx=12,
                pady=10,
            )
            chart_card.grid(
                row=0,
                column=column,
                sticky="nsew",
                padx=(
                    0 if column == 0 else 8,
                    8 if column < len(chart_data) - 1 else 0,
                ),
            )
            chart_cards.append(chart_card)
            tk.Label(
                chart_card,
                text=title,
                background=COLORS["surface_alt"],
                foreground=COLORS["text"],
                font=("Segoe UI", 10, "bold"),
                anchor="w",
            ).pack(fill="x", pady=(0, 6))
            chart = tk.Canvas(
                chart_card,
                height=200,
                background=COLORS["surface"],
                highlightthickness=0,
                borderwidth=0,
            )
            chart.pack(fill="x", expand=True)
            draw_chart = (
                self._draw_protocol_analytics_pie_chart
                if chart_type == "pie"
                else self._draw_protocol_analytics_chart
            )
            chart.bind(
                "<Configure>",
                lambda _event, canvas=chart, rows=values, draw=draw_chart:
                draw(canvas, rows),
            )
            draw_chart(chart, values)

        current_chart_columns = [0]

        def resize_chart_grid(event):
            column_count = 2 if event.width >= 680 else 1
            if current_chart_columns[0] == column_count:
                return
            current_chart_columns[0] = column_count
            for column in range(2):
                charts.columnconfigure(
                    column,
                    weight=1 if column < column_count else 0,
                    uniform=(
                        "analytics_charts" if column < column_count else ""
                    ),
                )
            for index, card in enumerate(chart_cards):
                column = index % column_count
                card.grid_configure(
                    row=index // column_count,
                    column=column,
                    padx=(
                        0 if column == 0 else 8,
                        8 if column < column_count - 1 else 0,
                    ),
                )

        charts.bind("<Configure>", resize_chart_grid)

        antirating_rows = []
        antirating_cell_styles = []
        for (
            name,
            active,
            not_completed,
            shifted_count,
            average_shift,
        ) in analytics["contractor_rows"]:
            if not active:
                continue
            antirating_rows.append(
                (
                    name,
                    active,
                    not_completed,
                    shifted_count,
                    f"{average_shift:.1f}" if shifted_count else "—",
                )
            )
            neutral_style = (COLORS["surface"], COLORS["text"])
            colored_text = COLORS["text"]
            workload_style = ("#2A3857", colored_text)
            failure_style = ("#392B35", colored_text)
            clear_style = ("#263A35", colored_text)
            shift_style = ("#3B3428", colored_text)
            failed_style = failure_style if not_completed else clear_style
            shifted_style = shift_style if shifted_count else clear_style
            average_style = (
                failure_style
                if average_shift > 30
                else (
                    shift_style
                    if average_shift > 0
                    else clear_style
                )
            )
            antirating_cell_styles.append(
                [
                    neutral_style,
                    workload_style,
                    failed_style,
                    shifted_style,
                    average_style,
                ]
            )

        self._add_protocol_analytics_table(
            "Антирейтинг подрядчиков · нагрузка и срывы",
            (
                ("Подрядчик", 270),
                ("Актуальные задачи", 120),
                ("Не выполнено", 110),
                ("Сдвинуто сроков", 120),
                ("Средний сдвиг, дн.", 140),
            ),
            antirating_rows,
            cell_styles=antirating_cell_styles,
        )
        ttk.Label(
            self.protocol_analytics_rows,
            text=(
                "Невыполненные задачи · переносы сроков · без срывов"
            ),
            style="EmptyText.TLabel",
        ).pack(anchor="w", pady=(0, 12))
        self._add_protocol_analytics_table(
            "Расчёт штрафов по подрядчикам",
            (
                ("Подрядчик", 200),
                ("Непосещение", 100),
                ("Сумма за непосещение", 150),
                ("Не выполнено", 100),
                ("Сумма за задачи", 130),
                ("Итого", 130),
                ("Не рассчитано / причина", 250),
            ),
            analytics["fine_rows"],
        )
        if not analytics["fines_complete"]:
            ttk.Label(
                self.protocol_analytics_rows,
                text=(
                    "* Сумма штрафов неполная. Проверьте справочник: "
                    + "; ".join(analytics["unresolved_fines"])
                ),
                style="EmptyText.TLabel",
                wraplength=900,
            ).pack(anchor="w", pady=(0, 12))
        if snapshot.get("show_task_table", True):
            self._add_protocol_analytics_table(
                "Задачи",
                (
                    ("№ п/п", 55),
                    ("Содержание поручения", 300),
                    ("Подрядчик", 190),
                    ("Первоначальный срок", 125),
                    ("Статус", 125),
                    ("Новый срок", 125),
                    ("Сдвиг срока", 100),
                    ("Категория", 210),
                    ("Штраф за невыполнение", 150),
                ),
                analytics["task_rows"],
            )
        if "analytics_protocol_statistics" in snapshot:
            protocol_statistics = snapshot["analytics_protocol_statistics"]
            self._add_protocol_analytics_table(
                "Статистика процента выполнения задач по протоколам",
                (
                    ("№ протокола", 100),
                    ("Дата", 100),
                    ("Всего задач", 100),
                    ("Выполнено", 100),
                    ("Процент выполнения", 150),
                ),
                protocol_statistics,
            )
        self.protocol_analytics_canvas.configure(
            scrollregion=self.protocol_analytics_canvas.bbox("all")
        )
        if is_general_analytics:
            self.protocol_analytics_export_button.configure(state="normal")
        return True

    def _export_protocol_analytics_pdf(self):
        snapshot = getattr(self, "protocol_analytics_snapshot", None)
        analytics = getattr(self, "protocol_analytics_data", None)
        if snapshot is None or analytics is None:
            messagebox.showerror(
                "Не удалось экспортировать аналитику",
                "Сначала откройте аналитику сохранённого протокола.",
                parent=self,
            )
            return

        is_general_analytics = getattr(
            self,
            "protocol_analytics_is_general",
            False,
        )
        if is_general_analytics:
            report_title = self.protocol_analytics_pdf_title
            report_subtitle = self.protocol_analytics_pdf_subtitle
            initial_name = f"{report_title} · {report_subtitle}"
        else:
            number = (
                str(snapshot.get("protocol_number") or "").strip()
                or "без_номера"
            )
            date = (
                str(snapshot.get("protocol_date") or "").strip()
                or "без_даты"
            )
            report_title = (
                f"Аналитика по протоколу №{number} от {date}г."
            )
            report_subtitle = ""
            initial_name = f"Аналитика по протоколу №{number} от {date}"
        initial_name = re.sub(r'[<>:"/\\|?*]+', "_", initial_name)
        selected_path = filedialog.asksaveasfilename(
            parent=self,
            title="Экспорт аналитики в PDF",
            initialfile=initial_name,
            defaultextension=".pdf",
            filetypes=(("PDF (*.pdf)", "*.pdf"),),
        )
        if not selected_path:
            return

        export_path = Path(selected_path)
        if export_path.suffix.casefold() != ".pdf":
            export_path = export_path.with_suffix(".pdf")
        try:
            export_path.write_bytes(
                self._create_protocol_analytics_pdf(
                    snapshot,
                    analytics,
                    report_title=report_title,
                    report_subtitle=report_subtitle,
                )
            )
        except (OSError, ValueError) as error:
            messagebox.showerror(
                "Не удалось экспортировать аналитику",
                str(error),
                parent=self,
            )
            return
        self._show_export_success(export_path)

    def _draw_protocol_analytics_chart(self, canvas, rows):
        canvas.delete("all")
        width = max(canvas.winfo_width(), 240)
        chart_height = max(176, 38 + len(rows) * 30)
        canvas.configure(height=chart_height)
        canvas.create_line(150, 12, 150, chart_height - 12, fill=COLORS["border"])
        if not rows:
            canvas.create_text(
                width // 2,
                chart_height // 2,
                text="Нет данных",
                fill=COLORS["muted"],
                font=("Segoe UI", 9),
            )
            return

        max_count = max(max(count for _, count in rows), 1)
        label_width = min(130, max(76, int(width * 0.35)))
        bar_x = label_width + 22
        bar_width = max(32, width - bar_x - 48)
        canvas.create_line(
            bar_x - 5,
            12,
            bar_x - 5,
            chart_height - 12,
            fill=COLORS["border"],
        )
        for index, (label, count) in enumerate(rows):
            y = 28 + index * 30
            canvas.create_text(
                8,
                y,
                text=label,
                fill=COLORS["muted"],
                font=("Segoe UI", 8),
                anchor="w",
                width=label_width,
            )
            current_width = bar_width * count // max_count
            if current_width:
                canvas.create_rectangle(
                    bar_x,
                    y - 8,
                    bar_x + current_width,
                    y + 8,
                    fill=COLORS["accent"],
                    outline="",
                )
            canvas.create_text(
                bar_x + current_width + 8,
                y,
                text=str(count),
                fill=COLORS["text"],
                font=("Segoe UI", 8, "bold"),
                anchor="w",
            )

    def _draw_protocol_analytics_pie_chart(self, canvas, rows):
        canvas.delete("all")
        width = max(canvas.winfo_width(), 240)
        active_rows = [
            (index, label, count)
            for index, (label, count) in enumerate(rows)
            if count > 0
        ]
        chart_height = max(220, 34 + 42 * len(active_rows))
        canvas.configure(height=chart_height)
        total = sum(max(count, 0) for _, count in rows)
        if not total:
            canvas.create_text(
                width // 2,
                chart_height // 2,
                text="Нет данных",
                fill=COLORS["muted"],
                font=("Segoe UI", 9),
            )
            return

        palette = (
            COLORS["accent"],
            "#C5A15F",
            "#B8757C",
            "#58A892",
        )
        start_angle = 90
        diameter = min(144, max(96, int(width * 0.4)))
        radius = diameter // 2
        center_x, center_y = radius + 10, chart_height // 2
        legend_x = center_x + radius + 20
        legend_width = max(80, width - legend_x - 10)
        legend_index = 0
        for index, label, count in active_rows:
            extent = 360 * count / total
            color_index = ANALYTICS_STATUS_PALETTE_INDEX.get(
                str(label).strip(),
                index,
            )
            color = palette[color_index % len(palette)]
            if len(active_rows) == 1:
                canvas.create_oval(
                    center_x - radius,
                    center_y - radius,
                    center_x + radius,
                    center_y + radius,
                    fill=color,
                    outline=COLORS["surface"],
                    width=2,
                )
            else:
                segments = max(3, int(extent / 4))
                points = [center_x, center_y]
                for segment in range(segments + 1):
                    angle = math.radians(
                        start_angle + extent * segment / segments
                    )
                    points.extend(
                        (
                            center_x + radius * math.cos(angle),
                            center_y - radius * math.sin(angle),
                        )
                    )
                canvas.create_polygon(
                    *points,
                    fill=color,
                    outline=COLORS["surface"],
                    width=2,
                )
            start_angle += extent
            legend_y = 24 + legend_index * 42
            legend_index += 1
            canvas.create_rectangle(
                legend_x,
                legend_y - 6,
                legend_x + 12,
                legend_y + 6,
                fill=color,
                outline="",
            )
            canvas.create_text(
                legend_x + 20,
                legend_y - 6,
                text=label.replace(
                    "Строительно-монтажные",
                    "Строительно-\nмонтажные",
                ).replace(
                    "Исполнительная документация",
                    "Исполнительная\nдокументация",
                ),
                fill=COLORS["text"],
                font=("Segoe UI", 8),
                anchor="w",
                width=max(75, legend_width - 20),
            )
            canvas.create_text(
                legend_x + 20,
                legend_y + 13,
                text=f"{count} задач · {count / total:.0%}",
                fill=COLORS["muted"],
                font=("Segoe UI", 8),
                anchor="w",
            )

    def _add_protocol_analytics_table(
        self,
        title,
        columns,
        rows,
        cell_styles=None,
    ):
        section = ttk.Frame(
            self.protocol_analytics_rows,
            style="Surface.TFrame",
        )
        section.pack(fill="x", pady=(0, 16))
        ttk.Label(
            section,
            text=title,
            style="Section.TLabel",
        ).pack(anchor="w", pady=(0, 8))
        if not rows:
            ttk.Label(
                section,
                text="Нет данных для отображения.",
                style="EmptyText.TLabel",
            ).pack(anchor="w")
            return

        table_frame = ttk.Frame(section, style="Surface.TFrame")
        table_frame.pack(fill="x")
        column_weights = tuple(max(width, 1) for _, width in columns)
        total_weight = sum(column_weights)
        labels_to_resize = []
        for column, ((heading, _width), weight) in enumerate(
            zip(columns, column_weights)
        ):
            table_frame.columnconfigure(
                column,
                weight=0,
                minsize=1,
            )
            label = tk.Label(
                table_frame,
                text=heading,
                background=COLORS["surface_alt"],
                foreground=COLORS["text"],
                highlightbackground=COLORS["border"],
                highlightthickness=1,
                font=("Segoe UI", 9, "bold"),
                justify="left",
                anchor="w",
                width=1,
                wraplength=max(80, _width - 16),
                padx=10,
                pady=12,
            )
            label.grid(row=0, column=column, sticky="nsew")
            labels_to_resize.append((label, weight))

        def resize_table(event):
            column_widths = [
                max(1, int(event.width * weight / total_weight))
                for weight in column_weights
            ]
            column_widths[-1] += event.width - sum(column_widths)
            for column, column_width in enumerate(column_widths):
                table_frame.columnconfigure(
                    column,
                    weight=0,
                    minsize=column_width,
                )
            for label, weight in labels_to_resize:
                label.configure(
                    wraplength=max(
                        40,
                        int(event.width * weight / total_weight) - 16,
                    )
                )

        table_frame.bind("<Configure>", resize_table)
        loading_label = ttk.Label(
            section,
            text="Загрузка строк…",
            style="EmptyText.TLabel",
        )
        loading_label.pack(anchor="w", pady=(8, 0))
        next_row = 0
        batch_size = 10
        generation = self._protocol_analytics_render_generation

        def render_next_batch():
            nonlocal next_row
            if (
                self._closing
                or generation != self._protocol_analytics_render_generation
                or not table_frame.winfo_exists()
            ):
                return

            end_row = min(next_row + batch_size, len(rows))
            for row_index in range(next_row, end_row):
                labels_to_resize.extend(
                    self._create_protocol_analytics_row(
                        table_frame,
                        row_index + 1,
                        rows[row_index],
                        column_weights,
                        (
                            cell_styles[row_index]
                            if cell_styles is not None
                            else None
                        ),
                    )
                )
            next_row = end_row
            if next_row < len(rows):
                self.after(1, render_next_batch)
            else:
                loading_label.destroy()

        self.after(1, render_next_batch)

    @staticmethod
    def _create_protocol_analytics_row(
        table_frame,
        row_index,
        row,
        column_weights,
        cell_styles=None,
    ):
        labels = []
        for column, value in enumerate(row):
            background, foreground = (
                cell_styles[column]
                if cell_styles is not None
                else (COLORS["surface"], COLORS["text"])
            )
            label = tk.Label(
                table_frame,
                text=str(value),
                background=background,
                foreground=foreground,
                highlightbackground=COLORS["border"],
                highlightthickness=1,
                font=("Segoe UI", 9),
                justify="left",
                anchor="w",
                width=1,
                padx=8,
                pady=8,
            )
            label.grid(
                row=row_index,
                column=column,
                sticky="nsew",
                pady=(0, 4),
            )
            labels.append((label, column_weights[column]))
        return labels

    @staticmethod
    def _protocol_display_name(number, date):
        return f"Протокол совещания №{number} от {date}г."

    def _refresh_protocol_basis_button(self):
        with sqlite3.connect(DB_PATH) as connection:
            has_protocols = connection.execute(
                "SELECT EXISTS(SELECT 1 FROM protocols)"
            ).fetchone()[0]
        if has_protocols:
            self.protocol_basis_frame.grid()
        else:
            self.protocol_basis_frame.grid_remove()
            self.protocol_task_sort_frame.pack_forget()
        if not has_protocols or self.protocol_manual_basis_var.get():
            self.protocol_manual_basis_checkbox.grid()
        else:
            self.protocol_manual_basis_checkbox.grid_remove()

    def _open_protocol_basis_selector(self):
        try:
            with sqlite3.connect(DB_PATH) as connection:
                protocols = connection.execute(
                    """
                    SELECT id, protocol_number, protocol_date
                    FROM protocols
                    ORDER BY id DESC
                    """
                ).fetchall()
        except sqlite3.Error as error:
            messagebox.showerror(
                "Не удалось открыть базу протоколов",
                str(error),
                parent=self,
            )
            return

        if not protocols:
            self._refresh_protocol_basis_button()
            return

        dialog = tk.Toplevel(self)
        dialog.title("Выбор протокола")
        dialog.configure(background=COLORS["window"])
        dialog.transient(self)
        dialog.resizable(True, True)
        dialog.minsize(480, 260)
        dialog.columnconfigure(0, weight=1)
        dialog.rowconfigure(0, weight=1)
        content = tk.Frame(
            dialog,
            background=COLORS["surface"],
            highlightbackground=COLORS["border"],
            highlightthickness=1,
            padx=18,
            pady=16,
        )
        content.grid(row=0, column=0, sticky="nsew", padx=1, pady=1)
        content.columnconfigure(0, weight=1)
        content.rowconfigure(1, weight=1)
        tk.Label(
            content,
            text="Выберите протокол из базы",
            background=COLORS["surface"],
            foreground=COLORS["text"],
            font=("Segoe UI", 10, "bold"),
            anchor="w",
        ).grid(row=0, column=0, sticky="ew", pady=(0, 10))

        list_frame = tk.Frame(content, background=COLORS["surface"])
        list_frame.grid(row=1, column=0, sticky="nsew")
        list_frame.columnconfigure(0, weight=1)
        list_frame.rowconfigure(0, weight=1)
        protocol_list = tk.Listbox(
            list_frame,
            height=min(12, max(4, len(protocols))),
            background=COLORS["surface_alt"],
            foreground=COLORS["text"],
            selectbackground=COLORS["accent"],
            selectforeground="#0B1220",
            highlightthickness=0,
            borderwidth=0,
            activestyle="none",
            font=("Segoe UI", 9),
            exportselection=False,
        )
        protocol_list.grid(row=0, column=0, sticky="nsew")
        scrollbar = ttk.Scrollbar(
            list_frame,
            orient="vertical",
            command=protocol_list.yview,
            style="FieldNote.Vertical.TScrollbar",
        )
        scrollbar.grid(row=0, column=1, sticky="ns")
        protocol_list.configure(yscrollcommand=scrollbar.set)
        for _, number, date in protocols:
            protocol_list.insert(
                tk.END,
                self._protocol_display_name(
                    number.strip() or "—",
                    date.strip() or "—",
                ),
            )

        actions = tk.Frame(content, background=COLORS["surface"])
        actions.grid(row=2, column=0, sticky="e", pady=(14, 0))

        def close_dialog():
            if dialog.winfo_exists():
                dialog.destroy()

        def choose_protocol():
            selected = protocol_list.curselection()
            if not selected:
                return
            protocol_id, number, date = protocols[selected[0]]
            try:
                next_number = str(int(number.strip()) + 1)
            except ValueError:
                messagebox.showerror(
                    "Невозможно создать на основании",
                    f"Номер протокола «{number}» не является целым числом.",
                    parent=dialog,
                )
                return

            try:
                with sqlite3.connect(DB_PATH) as connection:
                    snapshot_row = connection.execute(
                        "SELECT snapshot_json FROM protocols WHERE id = ?",
                        (protocol_id,),
                    ).fetchone()
                if snapshot_row is None:
                    raise ValueError(
                        "Выбранный протокол больше не найден в базе данных."
                    )
                snapshot = json.loads(snapshot_row[0])
                if not isinstance(snapshot, dict):
                    raise ValueError(
                        "Данные выбранного протокола имеют неверный формат."
                    )
                tasks = snapshot.get("tasks", [])
                if not isinstance(tasks, list) or any(
                    not isinstance(task, dict) for task in tasks
                ):
                    raise ValueError(
                        "Таблица «ПОСТАНОВИЛИ» выбранного протокола "
                        "имеет неверный формат."
                    )
                deferred_tasks = snapshot.get("deferred_tasks", [])
                if not isinstance(deferred_tasks, list) or any(
                    not isinstance(task, dict) for task in deferred_tasks
                ):
                    raise ValueError(
                        "Список задач, перенесенных на следующий протокол, "
                        "имеет неверный формат."
                    )
                appendix_tasks = snapshot.get("appendix_tasks", [])
                if not isinstance(appendix_tasks, list) or any(
                    not isinstance(task, dict) for task in appendix_tasks
                ):
                    raise ValueError(
                        "Раздел «Задачи приложения к протоколу» "
                        "выбранного протокола имеет неверный формат."
                    )
                if any(
                    not isinstance(task.get("contractors", []), list)
                    or any(
                        not isinstance(contractor, (dict, str))
                        for contractor in task.get("contractors", [])
                    )
                    for task in appendix_tasks
                ):
                    raise ValueError(
                        "Список подрядчиков в задачах приложения "
                        "выбранного протокола имеет неверный формат."
                    )
            except (sqlite3.Error, TypeError, ValueError) as error:
                messagebox.showerror(
                    "Невозможно создать на основании",
                    str(error),
                    parent=dialog,
                )
                return

            self.protocol_number_entry.configure(state="normal")
            self.protocol_number_entry.delete(0, tk.END)
            self.protocol_number_entry.insert(0, next_number)
            self.protocol_number_entry.configure(state="readonly")
            self.protocol_manual_basis_var.set(False)
            self.protocol_manual_basis_fields.grid_remove()
            self.protocol_previous_number_entry.delete(0, tk.END)
            self.protocol_previous_date_entry.delete(0, tk.END)
            self._restore_protocol_date_placeholder(
                self.protocol_previous_date_entry
            )
            self.protocol_basis_task_manual_mode = False
            self.protocol_basis_id = protocol_id
            self.protocol_basis_snapshot = snapshot
            self.protocol_basis_number = number.strip() or "—"
            self.protocol_basis_date = date.strip() or "—"
            self.protocol_basis_label.configure(
                text=self._protocol_display_name(
                    self.protocol_basis_number,
                    self.protocol_basis_date,
                )
            )
            self.protocol_task_sort_var.set("По алфавитному порядку")
            self.protocol_task_sort_frame.pack(side="right")
            self._render_protocol_basis_tasks()
            self._load_protocol_basis_appendix_tasks(appendix_tasks)
            close_dialog()

        tk.Button(
            actions,
            text="Отмена",
            command=close_dialog,
            background=COLORS["surface_alt"],
            foreground=COLORS["text"],
            activebackground=COLORS["border"],
            activeforeground=COLORS["text"],
            borderwidth=0,
            relief="flat",
            font=("Segoe UI", 9),
            padx=16,
            pady=8,
            cursor="hand2",
        ).pack(side="left", padx=(0, 8))
        tk.Button(
            actions,
            text="Выбрать",
            command=choose_protocol,
            background=COLORS["accent"],
            foreground="#0B1220",
            activebackground=COLORS["accent_hover"],
            activeforeground="#0B1220",
            borderwidth=0,
            relief="flat",
            font=("Segoe UI", 9, "bold"),
            padx=16,
            pady=8,
            cursor="hand2",
        ).pack(side="left")
        protocol_list.bind("<Double-Button-1>", lambda _event: choose_protocol())
        dialog.bind("<Return>", lambda _event: choose_protocol())
        dialog.bind("<Escape>", lambda _event: close_dialog())
        dialog.protocol("WM_DELETE_WINDOW", close_dialog)
        dialog.update_idletasks()
        x = self.winfo_rootx() + (self.winfo_width() - dialog.winfo_reqwidth()) // 2
        y = self.winfo_rooty() + (self.winfo_height() - dialog.winfo_reqheight()) // 2
        dialog.geometry(f"+{max(0, x)}+{max(0, y)}")
        self._darken_system_title_bar(dialog)
        dialog.grab_set()
        dialog.focus_set()
        self.wait_window(dialog)

    def _delete_saved_protocol(self, protocol_id):
        try:
            with closing(sqlite3.connect(DB_PATH)) as connection:
                with connection:
                    protocol = connection.execute(
                        """
                        SELECT protocol_number, protocol_date
                        FROM protocols
                        WHERE id = ?
                        """,
                        (protocol_id,),
                    ).fetchone()
        except sqlite3.Error as error:
            messagebox.showerror(
                "Не удалось удалить протокол",
                str(error),
                parent=self,
            )
            return

        if protocol is None:
            messagebox.showerror(
                "Протокол не найден",
                "Выбранный протокол уже отсутствует в базе данных.",
                parent=self,
            )
            self._refresh_protocol_database()
            return

        number = protocol[0].strip() or "—"
        date = protocol[1].strip() or "—"
        if not messagebox.askyesno(
            "Подтверждение удаления",
            (
                f"Удалить {self._protocol_display_name(number, date)}?\n"
                "Это действие нельзя отменить."
            ),
            parent=self,
            yes_text="Удалить",
            no_text="Отмена",
        ):
            return

        try:
            with closing(sqlite3.connect(DB_PATH)) as connection:
                with connection:
                    cursor = connection.execute(
                        "DELETE FROM protocols WHERE id = ?",
                        (protocol_id,),
                    )
        except sqlite3.Error as error:
            messagebox.showerror(
                "Не удалось удалить протокол",
                str(error),
                parent=self,
            )
            return

        if cursor.rowcount != 1:
            messagebox.showerror(
                "Протокол не найден",
                "Выбранный протокол уже отсутствует в базе данных.",
                parent=self,
            )
            self._refresh_protocol_database()
            return

        if self.protocol_current_id == protocol_id:
            self.protocol_current_snapshot = None
            self.protocol_current_id = None
        if self.protocol_basis_id == protocol_id:
            self.protocol_basis_id = None
            self.protocol_basis_snapshot = None
            self.protocol_basis_number = ""
            self.protocol_basis_date = ""
            self.protocol_basis_task_manual_mode = False
            self.protocol_number_entry.configure(state="normal")
            self.protocol_number_entry.delete(0, tk.END)
            self.protocol_basis_label.configure(text="")
            self.protocol_task_sort_var.set("По алфавитному порядку")
            self.protocol_task_sort_frame.pack_forget()
            self._show_protocol_step("general")
        self._refresh_protocol_database()
        self._refresh_protocol_basis_button()

    def _open_saved_protocol(self, protocol_id):
        try:
            with sqlite3.connect(DB_PATH) as connection:
                row = connection.execute(
                    "SELECT snapshot_json FROM protocols WHERE id = ?",
                    (protocol_id,),
                ).fetchone()
        except sqlite3.Error as error:
            messagebox.showerror(
                "Не удалось открыть протокол",
                str(error),
                parent=self,
            )
            return
        if not row:
            messagebox.showerror(
                "Протокол не найден",
                "Не удалось найти выбранный протокол в базе данных.",
                parent=self,
            )
            self._refresh_protocol_database()
            return
        try:
            snapshot = json.loads(row[0])
        except (TypeError, ValueError) as error:
            messagebox.showerror(
                "Не удалось открыть протокол",
                str(error),
                parent=self,
            )
            return

        if not isinstance(snapshot, dict):
            messagebox.showerror(
                "Не удалось открыть протокол",
                "Данные выбранного протокола имеют неверный формат.",
                parent=self,
            )
            return

        self.protocol_current_snapshot = snapshot
        self.protocol_current_id = protocol_id
        self._show_page("saved_protocol")
        self._render_protocol_snapshot(snapshot)
        self._show_protocol_preview_page(is_saved=True)

    def _show_page(self, page_name):
        internal_pages = {
            "saved_protocol": "create_protocol",
            "protocol_analytics": "protocol_analytics",
        }
        if (
            page_name not in self.navigation_buttons
            and page_name not in internal_pages
        ):
            raise ValueError(f"Неизвестная страница: {page_name}")
        if page_name != "saved_protocol":
            self._protocol_preview_render_generation += 1
        if page_name not in ("analytics", "protocol_analytics"):
            self._protocol_analytics_render_generation += 1

        self.settings_view.grid_remove()
        for page in self.empty_pages.values():
            page.grid_remove()
        self.reference_header.grid_remove()
        self.reference_tabs.grid_remove()
        self.reference_content.grid_remove()

        if page_name == "reference":
            self.reference_header.grid()
            self.reference_tabs.grid()
            self.reference_content.grid()
        elif page_name == "settings":
            self.settings_canvas.yview_moveto(0)
            self.settings_view.grid()
            self.settings_view.tkraise()
        else:
            if page_name == "create_protocol":
                self._refresh_protocol_organizations()
                self._refresh_protocol_basis_button()
                if self.protocol_current_id is not None:
                    self.protocol_current_snapshot = None
                    self.protocol_current_id = None
                    self._show_protocol_step("general")
                self.protocol_page_title.configure(text="Создать протокол")
            elif page_name == "protocol_database":
                self._refresh_protocol_database()
            elif page_name == "protocol_analytics":
                if not self._refresh_protocol_analytics():
                    return
            elif page_name == "analytics":
                self._refresh_general_analytics()
            elif page_name == "claims":
                if not self._refresh_claim_options():
                    return
            page_key = internal_pages.get(page_name, page_name)
            page = self.empty_pages[page_key]
            page.grid()
            page.tkraise()

        active_page = (
            "protocol_database"
            if page_name in internal_pages
            else page_name
        )
        for name, button in self.navigation_buttons.items():
            is_active = name == active_page
            button.configure(
                background="#2A3857" if is_active else COLORS["sidebar"],
                foreground="#FFFFFF" if is_active else COLORS["sidebar_muted"],
                font=(
                    ("Segoe UI", 10, "bold")
                    if is_active
                    else ("Segoe UI", 10)
                ),
            )

    def _build_object_page(self):
        canvas = tk.Canvas(
            self.object_page,
            background=COLORS["surface"],
            highlightthickness=0,
            borderwidth=0,
        )
        self.object_canvas = canvas
        scrollbar = ttk.Scrollbar(
            self.object_page,
            orient="vertical",
            command=canvas.yview,
            style="FieldNote.Vertical.TScrollbar",
        )
        form = ttk.Frame(canvas, style="Surface.TFrame")
        form.bind(
            "<Configure>",
            lambda _event: canvas.configure(scrollregion=canvas.bbox("all")),
        )
        form_window = canvas.create_window((0, 0), window=form, anchor="nw")
        canvas.bind(
            "<Configure>",
            lambda event: canvas.itemconfigure(form_window, width=event.width),
        )
        canvas.configure(yscrollcommand=scrollbar.set)
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        form.columnconfigure(0, weight=1)

        inner = ttk.Frame(form, style="Surface.TFrame")
        inner.pack(fill="x", padx=24, pady=24)
        inner.columnconfigure(1, weight=1)

        ttk.Label(
            inner,
            text="Наша организация",
            style="Section.TLabel",
        ).grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, 8))

        tk.Label(
            inner,
            text="ИНН",
            background=COLORS["surface"],
            foreground=COLORS["text"],
            font=("Segoe UI", 10),
        ).grid(row=1, column=0, columnspan=2, sticky="w", pady=(7, 0))

        inn_controls = ttk.Frame(inner, style="Surface.TFrame")
        inn_controls.grid(row=2, column=0, columnspan=2, sticky="ew")
        inn_controls.columnconfigure(0, weight=1)
        self.org_inn_entry = ttk.Entry(
            inn_controls,
            style="Dark.TEntry",
            validate="key",
            validatecommand=(
                self.register(self._validate_inn_input),
                "%P",
            ),
        )
        self.org_inn_entry.grid(row=0, column=0, sticky="ew", padx=(0, 8))
        self.org_inn_entry.insert(0, self._load_setting("our_org_inn"))
        self.org_inn_entry.bind(
            "<KeyRelease>",
            lambda _event: self._save_setting(
                "our_org_inn",
                self.org_inn_entry.get(),
            ),
        )
        self.org_inn_entry.bind("<FocusOut>", self._on_org_inn_focus_out)
        self._bind_paste(
            self.org_inn_entry,
            lambda _widget: self._save_setting(
                "our_org_inn",
                self.org_inn_entry.get(),
            ),
        )

        self.org_refresh_button = tk.Button(
            inn_controls,
            text="Обновить",
            command=lambda: self._lookup_organization(force=True),
            background=COLORS["surface_alt"],
            foreground=COLORS["text"],
            activebackground=COLORS["border"],
            activeforeground=COLORS["text"],
            borderwidth=0,
            relief="flat",
            font=("Segoe UI", 9),
            padx=10,
            pady=6,
            cursor="hand2",
            takefocus=0,
        )
        self.org_refresh_button.grid(row=0, column=1, sticky="e")
        self.org_refresh_tooltip = None
        self.org_refresh_tooltip_label = None
        self.org_refresh_button.bind(
            "<Enter>",
            self._show_org_refresh_tooltip,
        )
        self.org_refresh_button.bind(
            "<Leave>",
            self._hide_org_refresh_tooltip,
        )
        self.org_refresh_status = tk.Label(
            inner,
            text=self._organization_refresh_text(),
            background=COLORS["surface"],
            foreground=COLORS["muted"],
            font=("Segoe UI", 9),
            anchor="w",
        )
        self.org_refresh_status.grid(
            row=3,
            column=0,
            columnspan=2,
            sticky="ew",
            pady=(5, 0),
        )

        self.org_name_entry = self._create_labeled_entry(
            inner, 4, "Полное наименование организации", "our_org_name"
        )
        self.org_short_name_entry = self._create_labeled_entry(
            inner,
            6,
            "Краткое наименование организации",
            "our_org_short_name",
        )
        self.org_kpp_entry = self._create_labeled_entry(
            inner, 8, "КПП", "our_org_kpp"
        )
        self.org_ogrn_entry = self._create_labeled_entry(
            inner, 10, "ОГРН", "our_org_ogrn"
        )
        self.org_address_entry = self._create_labeled_entry(
            inner,
            12,
            "Юридический адрес",
            "our_org_address",
            auto_grow=True,
        )

        ttk.Separator(inner, orient="horizontal").grid(
            row=14,
            column=0,
            columnspan=2,
            sticky="ew",
            pady=(18, 14),
        )

        self.object_name_entry = self._create_labeled_entry(
            inner,
            15,
            "Наименование объекта",
            "object_name",
            "В соответствии с разрешением на строительство",
            auto_grow=True,
        )
        self._create_labeled_entry(
            inner,
            17,
            "МВЗ",
            "mvz",
            "Место возникновения затрат",
        )
        self.protocol_city_entry = self._create_labeled_entry(
            inner,
            19,
            "Город составления протокола",
            "object_city",
        )

        ttk.Separator(inner, orient="horizontal").grid(
            row=22,
            column=0,
            columnspan=2,
            sticky="ew",
            pady=(18, 14),
        )

        responsible_header = ttk.Frame(inner, style="Surface.TFrame")
        responsible_header.grid(row=23, column=0, columnspan=2, sticky="ew")
        ttk.Label(
            responsible_header,
            text="Ответственные лица организации",
            style="Section.TLabel",
        ).pack(side="left")

        add_button = tk.Button(
            responsible_header,
            text="+ Добавить",
            command=self._add_responsible,
            background=COLORS["accent"],
            foreground="#0B1220",
            activebackground=COLORS["accent_hover"],
            activeforeground="#0B1220",
            borderwidth=0,
            relief="flat",
            font=("Segoe UI", 9, "bold"),
            padx=12,
            pady=6,
            cursor="hand2",
        )
        add_button.pack(side="right")

        columns = ttk.Frame(inner, style="Surface.TFrame")
        columns.grid(row=24, column=0, columnspan=2, sticky="ew", pady=(12, 6))
        columns.columnconfigure(0, weight=1)
        columns.columnconfigure(1, weight=1)
        columns.columnconfigure(2, weight=1)

        for column, text in enumerate(
            ("Должность сотрудника", "Организация", "ФИО")
        ):
            tk.Label(
                columns,
                text=text,
                background=COLORS["surface"],
                foreground=COLORS["muted"],
                font=("Segoe UI", 9),
                anchor="w",
            ).grid(row=0, column=column, sticky="ew", padx=(0, 10))

        self.responsible_rows = ttk.Frame(inner, style="Surface.TFrame")
        self.responsible_rows.grid(row=25, column=0, columnspan=2, sticky="ew")

        ttk.Separator(inner, orient="horizontal").grid(
            row=26,
            column=0,
            columnspan=2,
            sticky="ew",
            pady=(18, 14),
        )

        self._create_labeled_entry(
            inner,
            27,
            "Размер штрафа за просрочку по задаче (руб.)",
            "fine_task_delay",
            numeric=True,
            correction_fields=True,
        )
        self._create_labeled_entry(
            inner,
            29,
            "Размер штрафа за непосещение совещания (руб.)",
            "fine_meeting_absence",
            numeric=True,
            correction_fields=True,
        )
        self._create_labeled_entry(
            inner,
            31,
            "Размер штрафа за непредоставление исполнительной документации (руб.)",
            "fine_executive_docs",
            numeric=True,
            correction_fields=True,
        )
        self.protocol_contract_text_entry = self._create_labeled_entry(
            inner,
            33,
            "Текст со ссылкой на договор для вставки в протокол",
            "protocol_contract_text",
            auto_grow=True,
        )

        self._render_responsible_rows()

    @staticmethod
    def _validate_inn_input(value):
        return len(value) <= 12 and all("0" <= digit <= "9" for digit in value)

    def _organization_refresh_text(self):
        updated_at = self._load_setting("our_org_updated_at")
        return (
            f"Последнее обновление: {updated_at}"
            if updated_at
            else "Последнее обновление: не выполнялось"
        )

    def _show_org_refresh_tooltip(self, _event):
        if self.org_refresh_tooltip:
            return
        self.org_refresh_tooltip = tk.Toplevel(self.org_refresh_button)
        self.org_refresh_tooltip.wm_overrideredirect(True)
        self.org_refresh_tooltip.configure(background=COLORS["border"])
        self.org_refresh_tooltip_label = tk.Label(
            self.org_refresh_tooltip,
            text=self._organization_refresh_text(),
            background=COLORS["border"],
            foreground=COLORS["text"],
            font=("Segoe UI", 9),
            padx=10,
            pady=7,
        )
        self.org_refresh_tooltip_label.pack()
        x = self.org_refresh_button.winfo_rootx()
        button_y = self.org_refresh_button.winfo_rooty()
        y = button_y + self.org_refresh_button.winfo_height()
        _position_tooltip(
            self.org_refresh_tooltip,
            x,
            y,
            anchor_y=button_y,
        )

    def _hide_org_refresh_tooltip(self, _event):
        if self.org_refresh_tooltip:
            self.org_refresh_tooltip.destroy()
            self.org_refresh_tooltip = None
            self.org_refresh_tooltip_label = None

    def _on_org_inn_focus_out(self, _event):
        inn = self.org_inn_entry.get()
        self._save_setting("our_org_inn", inn)
        if not inn:
            return
        if not _is_valid_inn(inn):
            messagebox.showwarning(
                "Проверка ИНН",
                "Введите корректный ИНН из 10 или 12 цифр с верными контрольными цифрами.",
                parent=self,
            )
            return
        self._lookup_organization()

    def _lookup_organization(self, force=False):
        if self._closing:
            return
        inn = self.org_inn_entry.get().strip()
        if force:
            self._organization_warning_inn = None
            self._dismissed_warning_keys.discard(
                (
                    "warning",
                    "Отсутствует API Dadata",
                    (
                        "API Dadata не настроен. Заполните наименование "
                        "организации, КПП, ОГРН и юридический адрес вручную."
                    ),
                    inn,
                )
            )
        if not _is_valid_inn(inn):
            if self._organization_warning_inn == inn:
                return
            self._organization_warning_inn = inn
            messagebox.showwarning(
                "Проверка ИНН",
                "Введите корректный ИНН из 10 или 12 цифр с верными контрольными цифрами.",
                parent=self,
            )
            return

        self._save_setting("our_org_inn", inn)
        last_lookup_inn = self._load_setting("our_org_last_lookup_inn")
        if not force and last_lookup_inn == inn:
            return
        if inn in self._organization_lookup_in_progress:
            return

        try:
            api_key = self._load_api_key()
        except (OSError, UnicodeDecodeError) as error:
            messagebox.showerror(
                "Не удалось прочитать ключ Dadata",
                str(error),
                parent=self,
            )
            return
        if not api_key:
            if self._organization_warning_inn == inn:
                return
            self._organization_warning_inn = inn
            messagebox.showwarning(
                "Отсутствует API Dadata",
                "API Dadata не настроен. Заполните наименование организации, КПП, ОГРН и юридический адрес вручную.",
                parent=self,
                warning_key=inn,
            )
            return

        self._organization_warning_inn = None
        payload = json.dumps({"query": inn}).encode("utf-8")
        api_request = request.Request(
            "https://suggestions.dadata.ru/suggestions/api/4_1/rs/findById/party",
            data=payload,
            headers={
                "Authorization": f"Token {api_key}",
                "Content-Type": "application/json",
                "Accept": "application/json",
            },
            method="POST",
        )
        entries = {
            "our_org_name": self.org_name_entry,
            "our_org_short_name": self.org_short_name_entry,
            "our_org_kpp": self.org_kpp_entry,
            "our_org_ogrn": self.org_ogrn_entry,
            "our_org_address": self.org_address_entry,
        }
        initial_values = {
            key: self._get_widget_value(entry)
            for key, entry in entries.items()
        }
        self._organization_lookup_in_progress.add(inn)
        self._run_in_background(
            lambda: _fetch_dadata_response(api_request),
            lambda result: self._on_organization_lookup_complete(
                inn,
                entries,
                initial_values,
                result,
            ),
        )
        return True

    def _on_organization_lookup_complete(
        self,
        inn,
        entries,
        initial_values,
        response,
    ):
        self._organization_lookup_in_progress.discard(inn)
        if self.org_inn_entry.get().strip() != inn:
            return

        status, result = response
        if status == "http_error":
            messagebox.showerror(
                "Ошибка Dadata",
                result,
                parent=self,
            )
            return
        if status == "request_error":
            messagebox.showerror(
                "Не удалось обновить данные организации",
                result,
                parent=self,
            )
            return

        suggestions = result.get("suggestions", [])
        if not suggestions:
            messagebox.showwarning(
                "Организация не найдена",
                "Dadata не вернула организацию с указанным ИНН.",
                parent=self,
            )
            return

        data = suggestions[0].get("data") or {}
        name_data = data.get("name") or {}
        address_data = data.get("address") or {}
        values = {
            "our_org_name": name_data.get("full_with_opf") or "",
            "our_org_short_name": (
                name_data.get("short_with_opf")
                or name_data.get("full_with_opf")
                or ""
            ),
            "our_org_kpp": data.get("kpp") or "",
            "our_org_ogrn": data.get("ogrn") or "",
            "our_org_address": (
                address_data.get("unrestricted_value")
                or address_data.get("value")
                or ""
            ),
        }
        for setting_key, value in values.items():
            entry = entries[setting_key]
            if self._get_widget_value(entry) != initial_values[setting_key]:
                continue
            self._save_setting(setting_key, value)
            if isinstance(entry, tk.Text):
                entry.delete("1.0", tk.END)
                entry.insert("1.0", value)
                self._schedule_text_resize(entry)
            else:
                entry.delete(0, tk.END)
                entry.insert(0, value)

        self._save_setting("our_org_last_lookup_inn", inn)
        updated_at = datetime.now().astimezone().strftime("%d.%m.%Y %H:%M")
        self._save_setting("our_org_updated_at", updated_at)
        self.org_refresh_status.configure(
            text=f"Последнее обновление: {updated_at}"
        )
        if self.org_refresh_tooltip_label:
            self.org_refresh_tooltip_label.configure(
                text=f"Последнее обновление: {updated_at}"
            )

    def _create_labeled_entry(
        self,
        parent,
        row,
        label,
        key,
        hint=None,
        auto_grow=False,
        numeric=False,
        correction_fields=False,
        compact=False,
        entry_width=20,
        placeholder=None,
        show_label=True,
        entry_column=0,
        expand=False,
        entry_padx=0,
        calendar_picker=False,
    ):
        label_frame = None
        title_row = None
        fields_frame = None
        if correction_fields:
            label_frame = ttk.Frame(parent, style="Surface.TFrame")
            label_frame.grid(
                row=row,
                column=0,
                columnspan=2,
                sticky="ew" if correction_fields else "w",
                pady=7,
            )
            label_frame.columnconfigure(0, weight=1)
            title_row = ttk.Frame(label_frame, style="Surface.TFrame")
            title_row.grid(row=0, column=0, sticky="ew")
            title_row.columnconfigure(0, weight=1)
            fields_frame = ttk.Frame(label_frame, style="Surface.TFrame")
            fields_frame.grid(row=1, column=0, sticky="ew", pady=(8, 0))
            fields_frame.columnconfigure(0, weight=1)
        elif show_label:
            label_frame = ttk.Frame(parent, style="Surface.TFrame")
            label_frame.grid(row=row, column=0, columnspan=2, sticky="w", pady=7)

        label_parent = title_row if correction_fields else label_frame
        if show_label and label_parent is not None:
            label_widget = tk.Label(
                label_parent,
                text=label,
                background=COLORS["surface"],
                foreground=COLORS["text"],
                font=("Segoe UI", 10),
            )
            if correction_fields:
                label_widget.pack(side="left")
            else:
                label_widget.grid(row=0, column=0, sticky="w")

        if hint and label_parent is not None:
            hint_label = tk.Label(
                label_parent,
                text="?",
                background=COLORS["surface_alt"],
                foreground=COLORS["accent"],
                font=("Segoe UI", 9, "bold"),
                width=2,
                padx=2,
                pady=1,
                cursor="hand2",
            )
            if correction_fields:
                hint_label.pack(side="left", padx=(8, 0))
            else:
                hint_label.grid(row=0, column=1, sticky="w", padx=(8, 0))
            tooltip = [None]

            def show_hint(event, hint_text=hint):
                if tooltip[0]:
                    return
                tooltip[0] = tk.Toplevel(hint_label)
                tooltip[0].wm_overrideredirect(True)
                tooltip[0].configure(background=COLORS["border"])
                tk.Label(
                    tooltip[0],
                    text=hint_text,
                    background=COLORS["border"],
                    foreground=COLORS["text"],
                    font=("Segoe UI", 9),
                    padx=10,
                    pady=7,
                ).pack()
                _position_tooltip(
                    tooltip[0],
                    event.x_root + 12,
                    event.y_root + 12,
                    anchor_y=event.y_root,
                )

            def hide_hint(_event):
                if tooltip[0]:
                    tooltip[0].destroy()
                    tooltip[0] = None

            hint_label.bind("<Enter>", show_hint)
            hint_label.bind("<Leave>", hide_hint)

        entry_parent = fields_frame if correction_fields else parent
        if correction_fields:
            fields_frame.columnconfigure(1, weight=0)
            fields_frame.columnconfigure(2, weight=0)

        calendar_container = None
        if auto_grow:
            entry = tk.Text(
                entry_parent,
                height=1,
                width=1,
                wrap="word",
                background=COLORS["surface_alt"],
                foreground=COLORS["text"],
                insertbackground=COLORS["text"],
                selectbackground=COLORS["accent"],
                selectforeground=COLORS["sidebar"],
                highlightbackground=COLORS["border"],
                highlightcolor=COLORS["accent"],
                highlightthickness=1,
                borderwidth=0,
                padx=10,
                pady=8,
                font=("Segoe UI", 10),
            )
        elif calendar_picker:
            calendar_container = ttk.Frame(
                entry_parent,
                style="Surface.TFrame",
            )
            entry = ttk.Entry(
                calendar_container,
                style="Dark.TEntry",
                width=entry_width,
            )
        else:
            entry = ttk.Entry(
                entry_parent,
                style="Dark.TEntry",
                width=entry_width,
            )
        if correction_fields:
            entry.grid(row=1, column=0, sticky="ew", padx=(0, 8))
            current_header = tk.Label(
                fields_frame,
                text="Текущий размер (руб.)",
                background=COLORS["surface"],
                foreground=COLORS["muted"],
                font=("Segoe UI", 10),
            )
            current_header.grid(row=0, column=0, sticky="w", padx=(0, 8))
            date_header = tk.Label(
                fields_frame,
                text="Дата начала действия",
                background=COLORS["surface"],
                foreground=COLORS["muted"],
                font=("Segoe UI", 10),
            )
            date_header.grid(row=0, column=1, sticky="w", padx=8)
            previous_header = tk.Label(
                fields_frame,
                text="Прошлый размер (руб.)",
                background=COLORS["surface"],
                foreground=COLORS["muted"],
                font=("Segoe UI", 10),
            )
            previous_header.grid(row=0, column=2, sticky="w", padx=(8, 0))
            date_entry = self._create_labeled_entry(
                fields_frame,
                1,
                "",
                f"{key}_effective_date",
                compact=True,
                entry_width=12,
                placeholder="ДД/ММ/ГГГГ",
                show_label=False,
                entry_column=1,
                expand=True,
                entry_padx=8,
                calendar_picker=True,
            )
            previous_entry = self._create_labeled_entry(
                fields_frame,
                1,
                "",
                f"{key}_previous",
                numeric=True,
                compact=True,
                entry_width=16,
                show_label=False,
                entry_column=2,
                expand=True,
                entry_padx=(8, 0),
            )
            was_adjusted = self._load_setting(f"{key}_adjusted") == "1"
            adjusted = tk.BooleanVar(value=was_adjusted)

            def toggle_correction_fields(
                setting_key=key,
                variable=adjusted,
                date_container=getattr(
                    date_entry,
                    "_date_picker_container",
                    date_entry,
                ),
                previous_field=previous_entry,
                fields=fields_frame,
                date_label=date_header,
                previous_label=previous_header,
            ):
                is_adjusted = variable.get()
                self._save_setting(
                    f"{setting_key}_adjusted",
                    "1" if is_adjusted else "0",
                )
                if is_adjusted:
                    fields.columnconfigure(0, weight=2)
                    fields.columnconfigure(1, weight=1)
                    fields.columnconfigure(2, weight=1)
                    date_container.grid()
                    previous_field.grid()
                    date_label.grid()
                    previous_label.grid()
                else:
                    fields.columnconfigure(0, weight=1)
                    fields.columnconfigure(1, weight=0)
                    fields.columnconfigure(2, weight=0)
                    date_container.grid_remove()
                    previous_field.grid_remove()
                    date_label.grid_remove()
                    previous_label.grid_remove()

            tk.Checkbutton(
                title_row,
                text="Размер штрафа корректировался",
                variable=adjusted,
                command=toggle_correction_fields,
                background=COLORS["surface"],
                foreground=COLORS["text"],
                activebackground=COLORS["surface"],
                activeforeground=COLORS["text"],
                selectcolor=COLORS["surface_alt"],
                font=("Segoe UI", 9),
                cursor="hand2",
            ).pack(side="right")
            if not was_adjusted:
                getattr(
                    date_entry,
                    "_date_picker_container",
                    date_entry,
                ).grid_remove()
                previous_entry.grid_remove()
                date_header.grid_remove()
                previous_header.grid_remove()
            else:
                fields_frame.columnconfigure(0, weight=2)
                fields_frame.columnconfigure(1, weight=1)
                fields_frame.columnconfigure(2, weight=1)
        elif calendar_picker:
            calendar_container.grid(
                row=row + (1 if show_label else 0),
                column=entry_column,
                columnspan=1 if compact else 2,
                sticky="ew" if expand or not compact else "w",
                pady=0 if compact else (0, 7),
                padx=entry_padx,
            )
            entry._date_picker_container = calendar_container
            entry.pack(side="left", fill="x", expand=True)
            self._bind_date_picker(entry)
        else:
            entry.grid(
                row=row + (1 if show_label else 0),
                column=entry_column,
                columnspan=1 if compact else 2,
                sticky="ew" if expand or not compact else "w",
                pady=0 if compact else (0, 7),
                padx=entry_padx,
            )
        value = self._load_setting(key)
        if numeric:
            value = self._format_number(value)
        placeholder_active = [False]
        if isinstance(entry, tk.Text):
            entry.insert("1.0", value)
            entry.bind(
                "<KeyRelease>",
                lambda _event, setting_key=key, widget=entry:
                self._schedule_field_save(
                    widget,
                    lambda: self._save_setting(
                        setting_key,
                        self._get_widget_value(widget),
                    ),
                ),
            )
            entry.bind(
                "<KeyRelease>",
                lambda _event, widget=entry: self._schedule_text_resize(widget),
                add="+",
            )
            entry.bind(
                "<Configure>",
                lambda _event, widget=entry:
                self._schedule_text_resize(widget),
                add="+",
            )
        else:
            if placeholder and not value:
                entry.insert(0, placeholder)
                entry.configure(foreground=COLORS["muted"])
                placeholder_active[0] = True
            else:
                entry.insert(0, value)

        if placeholder and not isinstance(entry, tk.Text):
            def clear_placeholder(_event=None):
                if placeholder_active[0]:
                    entry.delete(0, tk.END)
                    entry.configure(foreground=COLORS["text"])
                    placeholder_active[0] = False

            entry._fieldnote_clear_placeholder = clear_placeholder
            entry.bind("<FocusIn>", clear_placeholder)

        if numeric:
            entry.bind(
                "<FocusOut>",
                lambda _event, widget=entry, setting_key=key:
                self._flush_field_save(
                    widget,
                    lambda: self._format_and_save_number(
                        widget,
                        setting_key,
                    ),
                ),
            )
        else:
            if placeholder:
                def save_text_setting(
                    _event=None,
                    setting_key=key,
                    widget=entry,
                    placeholder_text=placeholder,
                    placeholder_state=placeholder_active,
                ):
                    value_to_save = (
                        "" if placeholder_state[0]
                        else self._get_widget_value(widget)
                    )
                    self._save_setting(setting_key, value_to_save)
                    if not value_to_save:
                        widget.delete(0, tk.END)
                        widget.insert(0, placeholder_text)
                        widget.configure(foreground=COLORS["muted"])
                        placeholder_state[0] = True

                entry.bind(
                    "<FocusOut>",
                    lambda _event, widget=entry, save=save_text_setting:
                    self._flush_field_save(
                        widget,
                        lambda: save(),
                    ),
                )
            else:
                entry.bind(
                    "<FocusOut>",
                    lambda _event, setting_key=key, widget=entry:
                    self._flush_field_save(
                        widget,
                        lambda: self._save_setting(
                            setting_key,
                            self._get_widget_value(widget),
                        ),
                    ),
                )
        self._bind_paste(
            entry,
            lambda widget: self._save_setting(
                key,
                self._get_widget_value(widget),
            ),
            value_formatter=self._format_number_entry if numeric else None,
        )
        if numeric:
            entry.bind(
                "<KeyRelease>",
                lambda _event, widget=entry, setting_key=key:
                self._schedule_field_save(
                    widget,
                    lambda: self._format_and_save_number(
                        widget,
                        setting_key,
                    ),
                ),
                add="+",
            )
        if isinstance(entry, tk.Text):
            self._schedule_text_resize(entry)
        return entry

    def _get_widget_value(self, widget):
        if isinstance(widget, tk.Text):
            return widget.get("1.0", "end-1c")
        return widget.get()

    def _resize_text_widget(self, widget):
        if not widget.winfo_exists():
            return
        line_count = widget.count("1.0", "end", "displaylines")
        height = max(1, line_count[0] if line_count else 1)
        if int(widget.cget("height")) != height:
            widget.configure(height=height)

    def _schedule_text_resize(self, widget):
        self.after_idle(lambda: self._resize_text_widget(widget))

    def _bind_date_picker(self, entry):
        if not hasattr(self, "_date_entry_validate_command"):
            self._date_entry_validate_command = (
                self.register(_is_valid_date_input),
                "%P",
            )
        entry.configure(
            validate="key",
            validatecommand=self._date_entry_validate_command,
        )
        entry._fieldnote_input_validator = _is_valid_date_input
        entry._fieldnote_paste_validator = self._validate_contract_date
        self._bind_paste(
            entry,
            lambda widget: widget.event_generate("<<DateSelected>>"),
        )

        def open_date_picker_on_entry_click(_event):
            self.after_idle(lambda: self._open_date_picker(entry))

        entry.bind("<Button-1>", open_date_picker_on_entry_click, add="+")

    def _open_date_picker(self, entry):
        current_popup = getattr(self, "_date_picker_popup", None)
        if current_popup and current_popup.winfo_exists():
            if getattr(self, "_date_picker_entry", None) is entry:
                current_popup.destroy()
                self._date_picker_popup = None
                self._date_picker_entry = None
                return
            if current_popup.grab_current() == current_popup:
                current_popup.grab_release()
            current_popup.destroy()

        selected_text = entry.get().strip()
        try:
            selected_date = datetime.strptime(
                selected_text,
                "%d/%m/%Y" if "/" in selected_text else "%d.%m.%Y",
            )
        except ValueError:
            selected_date = datetime.now()
        displayed_month = [
            datetime(selected_date.year, selected_date.month, 1)
        ]

        popup = tk.Toplevel(self)
        self._date_picker_popup = popup
        self._date_picker_entry = entry
        popup.transient(self)
        popup.configure(background=COLORS["border"])
        popup.resizable(False, False)
        popup.wm_overrideredirect(True)

        def close_popup():
            if popup.grab_current() == popup:
                popup.grab_release()
            popup.destroy()
            if getattr(self, "_date_picker_popup", None) is popup:
                self._date_picker_popup = None
                self._date_picker_entry = None
            entry.focus_force()

        popup.bind("<Escape>", lambda _event: close_popup())

        content = tk.Frame(
            popup,
            background=COLORS["surface"],
            padx=8,
            pady=6,
        )
        content.pack(padx=1, pady=1)
        calendar_body = ttk.Frame(content, style="Surface.TFrame")
        calendar_body.grid(
            row=2,
            column=0,
            columnspan=7,
            sticky="ew",
        )
        calendar_body.columnconfigure(0, weight=1)
        calendar_canvas = tk.Canvas(
            calendar_body,
            background=COLORS["surface"],
            highlightthickness=0,
            borderwidth=0,
            width=280,
        )
        calendar_canvas.grid(row=0, column=0, sticky="nsew")
        calendar_scrollbar = ttk.Scrollbar(
            calendar_body,
            orient="vertical",
            command=calendar_canvas.yview,
            style="FieldNote.Vertical.TScrollbar",
        )
        calendar_canvas.configure(
            yscrollcommand=calendar_scrollbar.set,
        )
        calendar_grid = tk.Frame(
            calendar_canvas,
            background=COLORS["surface"],
        )
        for column in range(7):
            calendar_grid.columnconfigure(
                column,
                weight=1,
                uniform="fieldnote_calendar",
            )
        calendar_window = calendar_canvas.create_window(
            (0, 0),
            window=calendar_grid,
            anchor="nw",
        )
        calendar_grid.bind(
            "<Configure>",
            lambda _event: calendar_canvas.configure(
                scrollregion=calendar_canvas.bbox("all")
            ),
        )
        calendar_canvas.bind(
            "<Configure>",
            lambda event: calendar_canvas.itemconfigure(
                calendar_window,
                width=event.width,
            ),
        )

        def scroll_calendar(event):
            if getattr(event, "num", None) == 4:
                direction = -1
            elif getattr(event, "num", None) == 5:
                direction = 1
            else:
                direction = -1 if event.delta > 0 else 1
            calendar_canvas.yview_scroll(direction * 3, "units")
            return "break"

        calendar_canvas.bind("<MouseWheel>", scroll_calendar, add="+")
        calendar_canvas.bind("<Button-4>", scroll_calendar, add="+")
        calendar_canvas.bind("<Button-5>", scroll_calendar, add="+")

        month_names = (
            "Январь", "Февраль", "Март", "Апрель", "Май", "Июнь",
            "Июль", "Август", "Сентябрь", "Октябрь", "Ноябрь", "Декабрь",
        )
        title_bar = tk.Frame(content, background=COLORS["surface"])
        title_bar.grid(row=0, column=0, columnspan=7, sticky="ew")
        for column in range(7):
            title_bar.grid_columnconfigure(column, weight=1)
        tk.Button(
            title_bar,
            text="‹",
            command=lambda: move_month(-1),
            background=COLORS["surface_alt"],
            foreground=COLORS["text"],
            activebackground=COLORS["border"],
            borderwidth=0,
            relief="flat",
            font=("Segoe UI", 12),
            padx=8,
            cursor="hand2",
        ).grid(row=0, column=0, sticky="w")
        month_title = tk.Label(
            title_bar,
            text="",
            background=COLORS["surface"],
            foreground=COLORS["text"],
            font=("Segoe UI", 10, "bold"),
        )
        month_title.grid(row=0, column=1, columnspan=5)
        tk.Button(
            title_bar,
            text="›",
            command=lambda: move_month(1),
            background=COLORS["surface_alt"],
            foreground=COLORS["text"],
            activebackground=COLORS["border"],
            borderwidth=0,
            relief="flat",
            font=("Segoe UI", 12),
            padx=8,
            cursor="hand2",
        ).grid(row=0, column=6, sticky="e")

        weekdays = ("Пн", "Вт", "Ср", "Чт", "Пт", "Сб", "Вс")
        for column, weekday in enumerate(weekdays):
            content.columnconfigure(
                column,
                weight=1,
                uniform="fieldnote_calendar",
            )
            tk.Label(
                content,
                text=weekday,
                background=COLORS["surface"],
                foreground=COLORS["muted"],
                font=("Segoe UI", 8, "bold"),
                width=4,
                pady=4,
            ).grid(row=1, column=column)

        def move_month(offset):
            month = displayed_month[0]
            month_index = month.month - 1 + offset
            year = month.year + month_index // 12
            month_number = month_index % 12 + 1
            displayed_month[0] = datetime(year, month_number, 1)
            render_month()

        def choose_day(day):
            date_value = displayed_month[0].replace(day=day)
            clear_placeholder = getattr(
                entry,
                "_fieldnote_clear_placeholder",
                None,
            )
            if clear_placeholder:
                clear_placeholder()
            elif hasattr(entry, "_protocol_placeholder"):
                self._clear_protocol_date_placeholder(entry)
            entry.delete(0, tk.END)
            entry.insert(0, date_value.strftime("%d/%m/%Y"))
            entry.configure(foreground=COLORS["text"])
            entry.event_generate("<<DateSelected>>")
            entry.event_generate("<FocusOut>")
            close_popup()

        def render_month():
            for child in calendar_grid.winfo_children():
                child.destroy()

            month_title.configure(
                text=(
                    f"{month_names[displayed_month[0].month - 1]} "
                    f"{displayed_month[0].year}"
                )
            )

            weeks = calendar.Calendar(firstweekday=0).monthdayscalendar(
                displayed_month[0].year,
                displayed_month[0].month,
            )
            for week_index, week in enumerate(weeks):
                for column, day in enumerate(week):
                    if not day:
                        continue
                    is_today = (
                        displayed_month[0].year == datetime.now().year
                        and displayed_month[0].month == datetime.now().month
                        and day == datetime.now().day
                    )
                    day_button = tk.Button(
                        calendar_grid,
                        text=str(day),
                        command=lambda value=day: choose_day(value),
                        background=(
                            COLORS["accent"] if is_today
                            else COLORS["surface_alt"]
                        ),
                        foreground=(
                            "#0B1220" if is_today else COLORS["text"]
                        ),
                        activebackground=COLORS["accent_hover"],
                        activeforeground="#0B1220",
                        borderwidth=0,
                        relief="flat",
                        font=("Segoe UI", 9),
                        width=3,
                        pady=2,
                        cursor="hand2",
                    )
                    day_button.grid(
                        row=week_index,
                        column=column,
                        padx=2,
                        pady=1,
                        sticky="nsew",
                    )
                    for sequence in (
                        "<MouseWheel>",
                        "<Button-4>",
                        "<Button-5>",
                    ):
                        day_button.bind(
                            sequence,
                            scroll_calendar,
                            add="+",
                        )

            calendar_grid.update_idletasks()
            if len(weeks) > 5:
                visible_height = calendar_grid.grid_bbox(
                    0,
                    0,
                    6,
                    4,
                )[3]
                calendar_canvas.configure(height=visible_height)
                calendar_scrollbar.grid(row=0, column=1, sticky="ns")
            else:
                calendar_canvas.configure(
                    height=calendar_grid.winfo_reqheight(),
                )
                calendar_scrollbar.grid_remove()
            calendar_canvas.configure(
                scrollregion=calendar_canvas.bbox("all"),
            )
            calendar_canvas.yview_moveto(0)

        render_month()
        popup.update_idletasks()
        x = entry.winfo_rootx()
        y = entry.winfo_rooty() + entry.winfo_height()
        width = popup.winfo_reqwidth()
        height = popup.winfo_reqheight()
        bottom = self._get_monitor_work_area(entry)[3]
        if y + height > bottom:
            y = entry.winfo_rooty() - height
        popup.geometry(f"{width}x{height}")
        self._place_popup_near_widget(
            popup,
            entry,
            x,
            y,
            width,
            height,
        )
        popup.lift()

    @staticmethod
    def _format_number(value):
        value = value.strip()
        compact = "".join(
            character
            for character in value
            if character not in " \u00a0\u202f"
        )
        if not compact:
            return ""

        sign = ""
        if compact[0] in "+-":
            sign, compact = compact[0], compact[1:]
        if not compact:
            return sign

        separators = [
            separator for separator in ".,"
            if separator in compact
        ]
        if len(separators) > 1 or (
            separators and compact.count(separators[0]) > 1
        ):
            return value

        decimal_separator = separators[0] if separators else ""
        if decimal_separator:
            integer, fraction = compact.split(decimal_separator, 1)
            if not integer:
                integer = "0"
            if not integer.isdigit() or (
                fraction and not fraction.isdigit()
            ):
                return value
        else:
            integer, fraction = compact, ""
            if not integer.isdigit():
                return value

        groups = []
        while integer:
            groups.insert(0, integer[-3:])
            integer = integer[:-3]
        formatted = sign + " ".join(groups)
        if decimal_separator:
            formatted += decimal_separator + fraction
        return formatted

    def _format_number_entry(self, entry):
        value = entry.get()
        cursor = entry.index(tk.INSERT)
        compact_left = "".join(
            character
            for character in value[:cursor]
            if character not in " \u00a0\u202f"
        )
        formatted = self._format_number(value)
        if formatted == value:
            return formatted

        entry.delete(0, tk.END)
        entry.insert(0, formatted)
        digit_count = sum(character.isdigit() for character in compact_left)
        if any(character in compact_left for character in ".,"):
            separator = next(
                character for character in compact_left if character in ".,"
            )
            fraction_count = sum(
                character.isdigit()
                for character in compact_left.split(separator, 1)[1]
            )
            position = formatted.find(separator) + 1
            while (
                position < len(formatted)
                and fraction_count
                and formatted[position].isdigit()
            ):
                position += 1
                fraction_count -= 1
        else:
            position = 1 if compact_left.startswith(("+", "-")) else 0
            digits_seen = 0
            while position < len(formatted) and digits_seen < digit_count:
                if formatted[position].isdigit():
                    digits_seen += 1
                position += 1
        entry.icursor(position)
        return formatted

    def _format_and_save_number(self, entry, key):
        value = self._format_number_entry(entry)
        self._save_setting(key, value)

    def _bind_paste(self, entry, save_callback, value_formatter=None):
        def paste(_event=None):
            text = self._get_clipboard_text()
            if text is None:
                return "break"

            clear_placeholder = getattr(
                entry,
                "_fieldnote_clear_placeholder",
                None,
            )
            paste_validator = getattr(
                entry,
                "_fieldnote_paste_validator",
                None,
            )
            if paste_validator:
                if not text or not paste_validator(text):
                    return "break"
                if clear_placeholder:
                    clear_placeholder()
                entry.delete(0, tk.END)
                entry.insert(0, text)
                entry.configure(foreground=COLORS["text"])
                entry.event_generate("<<DateSelected>>")
            else:
                if clear_placeholder:
                    clear_placeholder()

            if (
                isinstance(entry, ttk.Combobox)
                and entry.cget("state") == "readonly"
            ):
                values = entry.cget("values")
                if isinstance(values, str):
                    values = self.tk.splitlist(values)
                pasted_value = text.strip().casefold()
                selected_index = next(
                    (
                        index for index, value in enumerate(values)
                        if str(value).strip().casefold() == pasted_value
                    ),
                    None,
                )
                if selected_index is None:
                    return "break"
                entry.current(selected_index)
                entry.event_generate("<<ComboboxSelected>>")

            input_validator = getattr(
                entry,
                "_fieldnote_input_validator",
                None,
            )
            if input_validator and not paste_validator and not isinstance(
                entry,
                tk.Text,
            ):
                current_value = entry.get()
                insert_position = entry.index("insert")
                selection_start = insert_position
                selection_end = insert_position
                if entry.selection_present():
                    selection_start = entry.index("sel.first")
                    selection_end = entry.index("sel.last")
                candidate = (
                    current_value[:selection_start]
                    + text
                    + current_value[selection_end:]
                )
                if not input_validator(candidate):
                    return "break"

            if (
                not paste_validator
                and not (
                    isinstance(entry, ttk.Combobox)
                    and entry.cget("state") == "readonly"
                )
            ):
                if isinstance(entry, tk.Text):
                    selection = entry.tag_ranges("sel")
                    if selection:
                        entry.delete(selection[0], selection[1])
                    entry.insert("insert", text)
                    self._schedule_text_resize(entry)
                else:
                    if entry.selection_present():
                        entry.delete("sel.first", "sel.last")
                    entry.insert("insert", text)
            if value_formatter:
                value_formatter(entry)
            self._flush_field_save(
                entry,
                lambda: save_callback(entry),
            )
            return "break"

        def paste_from_control_key(event):
            key = event.keysym.casefold()
            keycode = getattr(event, "keycode", None)
            if keycode == 86 or key in ("v", "м", "cyrillic_em"):
                return paste(event)
            return None

        entry._fieldnote_paste_callback = paste
        entry.bind("<Control-KeyPress-v>", paste)
        entry.bind("<Control-KeyPress-V>", paste)
        entry.bind("<Control-KeyPress-м>", paste)
        entry.bind("<Control-KeyPress-М>", paste)
        entry.bind("<Control-Shift-KeyPress-v>", paste)
        entry.bind("<Control-Shift-KeyPress-V>", paste)
        entry.bind(
            "<Control-KeyPress>",
            paste_from_control_key,
            add="+",
        )
        entry.bind("<Shift-KeyPress-Insert>", paste)
        entry.bind(
            "<<Paste>>",
            lambda _event: paste(),
        )

        context_menu = getattr(
            entry,
            "_fieldnote_paste_context_menu",
            None,
        )
        if context_menu is None:
            context_menu = tk.Menu(
                entry,
                tearoff=0,
                background=COLORS["surface_alt"],
                foreground=COLORS["text"],
                activebackground=COLORS["accent"],
                activeforeground="#0B1220",
                borderwidth=0,
            )
            context_menu.add_command(label="Вставить", command=paste)
            entry._fieldnote_paste_context_menu = context_menu
        else:
            context_menu.entryconfigure(0, command=paste)

        def open_context_menu(event):
            try:
                context_menu.tk_popup(event.x_root, event.y_root)
            finally:
                context_menu.grab_release()

        entry.bind("<Button-3>", open_context_menu)

    def _get_clipboard_text(self):
        try:
            text = self.clipboard_get()
            if text is not None:
                return str(text).replace("\r\n", "\n")
        except (tk.TclError, RuntimeError):
            pass

        if not hasattr(ctypes, "windll"):
            return None

        try:
            user32 = ctypes.windll.user32
            kernel32 = ctypes.windll.kernel32
            CF_UNICODETEXT = 13

            if not user32.OpenClipboard(None):
                return None
            try:
                handle = user32.GetClipboardData(CF_UNICODETEXT)
                if not handle:
                    return None
                pointer = kernel32.GlobalLock(handle)
                if not pointer:
                    return None
                try:
                    size = kernel32.GlobalSize(handle)
                    if size <= 0:
                        return None
                    buffer = ctypes.create_string_buffer(size)
                    ctypes.memmove(buffer, pointer, size)
                    text = buffer.raw.decode("utf-16-le").split("\x00", 1)[0]
                    return text.replace("\r\n", "\n")
                finally:
                    kernel32.GlobalUnlock(handle)
            finally:
                user32.CloseClipboard()
        except (OSError, UnicodeDecodeError, AttributeError):
            return None

    def _render_responsible_rows(self):
        self._flush_pending_field_saves()
        for widget in self.responsible_rows.winfo_children():
            widget.destroy()

        with sqlite3.connect(DB_PATH) as connection:
            rows = connection.execute(
                """
                SELECT id, position, organization, full_name
                FROM responsible_persons
                ORDER BY sort_order, id
                """
            ).fetchall()

        if not rows:
            rows = [(None, "", "", "")]

        self.responsible_rows.columnconfigure(0, weight=1)
        self.responsible_rows.columnconfigure(1, weight=1)
        self.responsible_rows.columnconfigure(2, weight=1)

        for index, (person_id, position, organization, full_name) in enumerate(rows):
            row = ttk.Frame(self.responsible_rows, style="Surface.TFrame")
            row.grid(row=index, column=0, columnspan=4, sticky="ew", pady=(0, 8))
            row.columnconfigure(0, weight=1)
            row.columnconfigure(1, weight=1)
            row.columnconfigure(2, weight=1)

            values = []
            for column, value in enumerate((position, organization, full_name)):
                entry = ttk.Entry(row, style="Dark.TEntry")
                entry.grid(row=0, column=column, sticky="ew", padx=(0, 10))
                entry.insert(0, value)
                values.append(entry)

            person_id_ref = [person_id]

            def remove_row(current_id=person_id_ref):
                if current_id[0] is not None:
                    self._remove_responsible(current_id[0])

            remove = tk.Button(
                row,
                text="Удалить",
                command=remove_row,
                background=COLORS["surface_alt"],
                foreground="#FCA5A5",
                activebackground=COLORS["border"],
                activeforeground="#FECACA",
                borderwidth=0,
                relief="flat",
                font=("Segoe UI", 9),
                padx=8,
                pady=5,
                cursor="hand2",
            )
            if person_id is not None:
                remove.grid(row=0, column=3)

            fields = ("position", "organization", "full_name")
            for field_name, entry in zip(fields, values):
                def save_responsible(
                    _event=None,
                    widget=entry,
                    current_field=field_name,
                    current_id=person_id_ref,
                    row_values=values,
                    remove_button=remove,
                ):
                    if current_id[0] is None:
                        current_values = [
                            self._get_widget_value(field) for field in row_values
                        ]
                        if not any(current_values):
                            return
                        current_id[0] = self._insert_responsible(
                            *current_values
                        )
                        remove_button.grid(row=0, column=3)
                    self._update_responsible(
                        current_id[0],
                        current_field,
                        self._get_widget_value(widget),
                    )

                entry.bind(
                    "<KeyRelease>",
                    lambda _event, widget=entry, save=save_responsible:
                    self._schedule_field_save(widget, save),
                )
                entry.bind(
                    "<FocusOut>",
                    lambda _event, widget=entry, save=save_responsible:
                    self._flush_field_save(widget, save),
                    add="+",
                )
                self._bind_paste(
                    entry,
                    lambda widget, save=save_responsible:
                    save(widget=widget),
                )

    def _insert_responsible(self, position, organization, full_name):
        with sqlite3.connect(DB_PATH) as connection:
            sort_order = connection.execute(
                "SELECT COALESCE(MAX(sort_order), -1) + 1 FROM responsible_persons"
            ).fetchone()[0]
            cursor = connection.execute(
                """
                INSERT INTO responsible_persons
                    (position, organization, full_name, sort_order)
                VALUES (?, ?, ?, ?)
                """,
                (position, organization, full_name, sort_order),
            )
            person_id = cursor.lastrowid
        return person_id

    def _add_responsible(self):
        self._insert_responsible("", "", "")
        self._render_responsible_rows()

    def _update_responsible(self, person_id, field_name, value):
        allowed_fields = {
            "position": "position",
            "organization": "organization",
            "full_name": "full_name",
        }
        column = allowed_fields.get(field_name)
        if not column:
            return
        with sqlite3.connect(DB_PATH) as connection:
            connection.execute(
                f"UPDATE responsible_persons SET {column} = ? WHERE id = ?",
                (value, person_id),
            )

    def _remove_responsible(self, person_id):
        with sqlite3.connect(DB_PATH) as connection:
            connection.execute(
                "DELETE FROM responsible_persons WHERE id = ?",
                (person_id,),
            )
        self._render_responsible_rows()

    def _build_contractors_page(self):
        header = ttk.Frame(self.contractors_page, style="Surface.TFrame")
        header.pack(fill="x", padx=24, pady=(20, 12))
        ttk.Label(
            header,
            text="Список подрядчиков",
            style="Section.TLabel",
        ).pack(side="left")

        self.contractors_refresh_button = tk.Button(
            header,
            text="Обновить",
            command=self._refresh_all_contractors,
            background=COLORS["surface_alt"],
            foreground=COLORS["text"],
            activebackground=COLORS["border"],
            activeforeground=COLORS["text"],
            borderwidth=0,
            relief="flat",
            font=("Segoe UI", 9),
            padx=10,
            pady=6,
            cursor="hand2",
            takefocus=0,
        )
        self.contractors_refresh_button.pack(side="right", padx=(8, 0))
        self.contractors_refresh_button.bind(
            "<Enter>",
            lambda _event: self._show_contractors_refresh_tooltip(),
        )
        self.contractors_refresh_button.bind(
            "<Leave>",
            lambda _event: self._hide_contractor_refresh_tooltip(),
        )

        tk.Button(
            header,
            text="Экспортировать",
            command=self._export_contractors,
            background=COLORS["surface_alt"],
            foreground=COLORS["text"],
            activebackground=COLORS["border"],
            activeforeground=COLORS["text"],
            borderwidth=0,
            relief="flat",
            font=("Segoe UI", 9),
            padx=10,
            pady=6,
            cursor="hand2",
        ).pack(side="right", padx=(8, 0))

        tk.Button(
            header,
            text="+ Добавить",
            command=self._add_contractor,
            background=COLORS["accent"],
            foreground="#0B1220",
            activebackground=COLORS["accent_hover"],
            activeforeground="#0B1220",
            borderwidth=0,
            relief="flat",
            font=("Segoe UI", 9, "bold"),
            padx=12,
            pady=6,
            cursor="hand2",
        ).pack(side="right")

        table = ttk.Frame(self.contractors_page, style="Surface.TFrame")
        table.pack(fill="both", expand=True, padx=24, pady=(0, 24))

        hscroll = ttk.Scrollbar(
            table,
            orient="horizontal",
            style="FieldNote.Horizontal.TScrollbar",
        )
        hscroll.pack(side="bottom", fill="x")
        vscroll = ttk.Scrollbar(
            table,
            orient="vertical",
            command=None,
            style="FieldNote.Vertical.TScrollbar",
        )
        vscroll.pack(side="right", fill="y")

        header_canvas = tk.Canvas(
            table,
            background=COLORS["surface"],
            highlightthickness=0,
            borderwidth=0,
            height=0,
        )
        self.contractors_header_canvas = header_canvas
        header_canvas.pack(side="top", fill="x")

        canvas = tk.Canvas(
            table,
            background=COLORS["surface"],
            highlightthickness=0,
            borderwidth=0,
            xscrollcommand=hscroll.set,
        )
        self.contractors_canvas = canvas
        canvas.pack(side="top", fill="both", expand=True)
        hscroll.configure(command=self._scroll_contractors_horizontally)
        canvas.configure(yscrollcommand=vscroll.set)
        vscroll.configure(command=canvas.yview)

        self.contractors_rows = ttk.Frame(canvas, style="Surface.TFrame")
        canvas_window = canvas.create_window(
            (0, 0),
            window=self.contractors_rows,
            anchor="nw",
        )
        self.contractors_rows.bind(
            "<Configure>",
            lambda _event: self._update_contractors_scrollregion(),
        )
        canvas.bind(
            "<Configure>",
            lambda _event: self._update_contractors_scrollregion(),
        )
        self.contractors_empty = ttk.Frame(
            self.contractors_rows,
            style="Surface.TFrame",
        )
        self.contractors_empty.grid(row=0, column=0, sticky="ew")
        ttk.Label(
            self.contractors_empty,
            text="Список подрядчиков пуст",
            style="EmptyTitle.TLabel",
        ).pack(pady=(36, 8))
        ttk.Label(
            self.contractors_empty,
            text="Нажмите «Добавить», чтобы создать организацию-подрядчика.",
            style="EmptyText.TLabel",
        ).pack()

        self._render_contractor_rows()

    def _get_contractor_export_records(self):
        with sqlite3.connect(DB_PATH) as connection:
            contractors = connection.execute(
                """
                SELECT id, inn, organization_name, director_position,
                       director_full_name, director_basis, email,
                       contract_number, contract_date, contract_subject,
                       legal_address
                FROM contractors
                """
            ).fetchall()
            responsible_people = connection.execute(
                """
                SELECT contractor_id, position, full_name,
                       authority_document, email
                FROM contractor_responsible_persons
                ORDER BY contractor_id, sort_order, id
                """
            ).fetchall()
            contracts = connection.execute(
                """
                SELECT contractor_id, contract_number, contract_date,
                       contract_subject
                FROM contractor_contracts
                ORDER BY contractor_id, sort_order, id
                """
            ).fetchall()

        contractors.sort(key=self._contractor_sort_key)
        people_by_contractor = {}
        for (
            contractor_id,
            position,
            full_name,
            document,
            email,
        ) in responsible_people:
            parts = [
                f"Должность: {position}" if position else "",
                f"ФИО: {full_name}" if full_name else "",
                f"Действует на основании: {document}" if document else "",
                f"Email: {email}" if email else "",
            ]
            entry = "\n".join(part for part in parts if part)
            if entry:
                people_by_contractor.setdefault(contractor_id, []).append(entry)

        contracts_by_contractor = {}
        for contractor_id, number, date, subject in contracts:
            if number or date or subject:
                contracts_by_contractor.setdefault(contractor_id, []).append(
                    (number, date, subject)
                )

        records = []
        for row in contractors:
            (
                contractor_id,
                inn,
                organization_name,
                director_position,
                director_full_name,
                director_basis,
                email,
                contract_number,
                contract_date,
                contract_subject,
                legal_address,
            ) = row
            contractor_contracts = []
            if contract_number or contract_date or contract_subject:
                contractor_contracts.append(
                    (contract_number, contract_date, contract_subject)
                )
            contractor_contracts.extend(
                contracts_by_contractor.get(contractor_id, [])
            )
            if not contractor_contracts:
                contractor_contracts.append(("", "", ""))

            for number, date, subject in contractor_contracts:
                records.append(
                    {
                        "ИНН": inn,
                        "Наименование организации": organization_name,
                        "Должность руководителя": director_position,
                        "ФИО руководителя": director_full_name,
                        "Основание полномочий": director_basis,
                        "Email": email,
                        "Номер договора": number,
                        "Дата договора": date,
                        "Предмет договора": subject,
                        "Юридический адрес": legal_address,
                        "Прочие ответственные лица": "\n".join(
                            people_by_contractor.get(contractor_id, [])
                        ),
                    }
                )
        return records

    @staticmethod
    def _create_contractors_workbook(records):
        workbook = Workbook()
        worksheet = workbook.active
        worksheet.title = "Подрядчики"
        worksheet.append(CONTRACTOR_EXPORT_HEADERS)

        header_fill = PatternFill("solid", fgColor="263A5A")
        for cell in worksheet[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = header_fill
            cell.alignment = Alignment(
                horizontal="center",
                vertical="top",
                wrap_text=True,
            )
        for values in records:
            worksheet.append(
                [values[header] for header in CONTRACTOR_EXPORT_HEADERS]
            )
        for row in worksheet.iter_rows(min_row=2):
            for cell in row:
                cell.data_type = "s"
                cell.alignment = Alignment(vertical="top", wrap_text=True)
        contract_number_width = min(
            255,
            max(
                20,
                len(CONTRACTOR_EXPORT_HEADERS[6]) + 2,
                max(
                    (
                        len(str(values[CONTRACTOR_EXPORT_HEADERS[6]]))
                        for values in records
                    ),
                    default=0,
                ) + 2,
            ),
        )
        column_widths = (
            16,
            36,
            24,
            28,
            32,
            30,
            contract_number_width,
            18,
            38,
            48,
            52,
        )
        for index, width in enumerate(column_widths, start=1):
            worksheet.column_dimensions[
                worksheet.cell(row=1, column=index).column_letter
            ].width = width
        worksheet.row_dimensions[1].height = 32
        worksheet.freeze_panes = "A2"
        worksheet.auto_filter.ref = worksheet.dimensions
        workbook.properties.title = "Список подрядчиков"
        output = BytesIO()
        workbook.save(output)
        return output.getvalue()

    @staticmethod
    def _create_contractors_pdf(records):
        font_path = _windows_font_path("arial.ttf")
        bold_font_path = _windows_font_path("arialbd.ttf")
        font_name = "FieldNoteArial"
        bold_font_name = "FieldNoteArialBold"
        if font_name not in pdfmetrics.getRegisteredFontNames():
            pdfmetrics.registerFont(TTFont(font_name, str(font_path)))
        if bold_font_name not in pdfmetrics.getRegisteredFontNames():
            pdfmetrics.registerFont(TTFont(bold_font_name, str(bold_font_path)))

        output = BytesIO()
        document = SimpleDocTemplate(
            output,
            pagesize=landscape(A3),
            rightMargin=12 * mm,
            leftMargin=12 * mm,
            topMargin=12 * mm,
            bottomMargin=15 * mm,
            title="Список подрядчиков",
        )
        styles = getSampleStyleSheet()
        title_style = ParagraphStyle(
            "ContractorExportTitle",
            parent=styles["Title"],
            fontName=font_name,
            fontSize=16,
            leading=20,
            alignment=0,
            textColor=colors.HexColor("#172554"),
            spaceAfter=12,
        )
        header_style = ParagraphStyle(
            "ContractorExportHeader",
            parent=styles["BodyText"],
            fontName=bold_font_name,
            fontSize=6,
            leading=7,
            alignment=TA_CENTER,
            textColor=colors.white,
            wordWrap="CJK",
        )
        cell_style = ParagraphStyle(
            "ContractorExportCell",
            parent=styles["BodyText"],
            fontName=font_name,
            fontSize=6,
            leading=7,
            wordWrap="CJK",
        )

        story = [
            Paragraph("Список подрядчиков", title_style),
            Paragraph(
                f"Дата экспорта: {datetime.now().strftime('%d.%m.%Y')}",
                cell_style,
            ),
            Spacer(1, 8),
        ]
        table_rows = [
            [
                Paragraph(escape(header), header_style)
                for header in CONTRACTOR_EXPORT_HEADERS
            ]
        ]
        for values in records:
            table_rows.append(
                [
                    Paragraph(
                        escape(str(values[header])).replace("\n", "<br/>")
                        or "—",
                        cell_style,
                    )
                    for header in CONTRACTOR_EXPORT_HEADERS
                ]
            )
        available_width = landscape(A3)[0] - 24 * mm
        relative_widths = (40, 100, 65, 75, 75, 75, 70, 50, 95, 125, 115)
        width_scale = available_width / sum(relative_widths)
        table = Table(
            table_rows,
            colWidths=[width * width_scale for width in relative_widths],
            repeatRows=1,
            hAlign="LEFT",
        )
        table.setStyle(
            TableStyle(
                [
                    ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#263A5A")),
                    ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#CBD5E1")),
                    ("VALIGN", (0, 0), (-1, -1), "TOP"),
                    ("LEFTPADDING", (0, 0), (-1, -1), 3),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 3),
                    ("TOPPADDING", (0, 0), (-1, -1), 3),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
                ]
            )
        )
        story.append(table)

        def draw_page_number(canvas, _document):
            canvas.saveState()
            canvas.setFont(bold_font_name, 8)
            canvas.setFillColor(colors.HexColor("#263A5A"))
            canvas.drawRightString(
                landscape(A3)[0] - 12 * mm,
                landscape(A3)[1] - 6 * mm,
                "Sablin's FieldNote",
            )
            canvas.setFont("Helvetica", 8)
            canvas.setFillColor(colors.HexColor("#64748B"))
            canvas.drawRightString(
                landscape(A3)[0] - 12 * mm,
                7 * mm,
                str(canvas.getPageNumber()),
            )
            canvas.restoreState()

        document.build(
            story,
            onFirstPage=draw_page_number,
            onLaterPages=draw_page_number,
        )
        return output.getvalue()

    @staticmethod
    def _create_protocol_workbook(snapshot):
        workbook = Workbook()
        worksheet = workbook.active
        worksheet.title = "Протокол"
        worksheet.sheet_view.showGridLines = False
        worksheet.sheet_view.view = "pageBreakPreview"
        column_count = PROTOCOL_WORKBOOK_COLUMN_COUNT
        for column in range(1, column_count + 1):
            is_wide_column = (
                column * PROTOCOL_WORKBOOK_WIDE_COLUMN_COUNT // column_count
                > (column - 1)
                * PROTOCOL_WORKBOOK_WIDE_COLUMN_COUNT
                // column_count
            )
            worksheet.column_dimensions[
                get_column_letter(column)
            ].width = 1.04 if is_wide_column else 0.94

        def estimate_wrapped_lines(value, characters_per_line):
            lines = str(value).splitlines() or [""]
            return sum(
                max(
                    1,
                    (
                        len(line)
                        + characters_per_line
                        - 1
                    ) // characters_per_line,
                )
                for line in lines
            )

        thin_black = Side(style="thin", color="000000")
        cell_border = Border(
            left=thin_black,
            right=thin_black,
            top=thin_black,
            bottom=thin_black,
        )
        base_font = Font(name="Times New Roman", size=10, color="000000")

        def append_full_width(value, bold=False, size=10, align="left"):
            is_empty_sheet = (
                worksheet.max_row == 1
                and worksheet["A1"].value is None
                and not worksheet.merged_cells.ranges
            )
            row_number = 1 if is_empty_sheet else worksheet.max_row + 1
            worksheet.merge_cells(
                start_row=row_number,
                start_column=1,
                end_row=row_number,
                end_column=column_count,
            )
            cell = worksheet.cell(row=row_number, column=1, value=value)
            cell.font = Font(
                name="Times New Roman",
                size=size,
                bold=bold,
                color="000000",
            )
            cell.alignment = Alignment(
                horizontal=align,
                vertical="center",
                wrap_text=True,
            )
            characters_per_line = max(
                1,
                round(column_count * 10 / size),
            )
            estimated_lines = estimate_wrapped_lines(
                value,
                characters_per_line,
            )
            worksheet.row_dimensions[row_number].height = max(
                18,
                estimated_lines * max(16, size * 1.2),
            )
            return row_number

        def append_segmented_row(
            values,
            column_widths,
            sheet=worksheet,
        ):
            if len(values) != len(column_widths) or sum(
                column_widths
            ) != column_count:
                raise ValueError(
                    "Ширины столбцов таблицы должны составлять ширину листа."
                )
            row_number = sheet.max_row + 1
            cells = []
            first_column = 1
            for value, width in zip(values, column_widths):
                last_column = first_column + width - 1
                if last_column > first_column:
                    sheet.merge_cells(
                        start_row=row_number,
                        start_column=first_column,
                        end_row=row_number,
                        end_column=last_column,
                    )
                cells.append(
                    sheet.cell(
                        row=row_number,
                        column=first_column,
                        value=value,
                    )
                )
                first_column = last_column + 1
            return row_number, cells

        def apply_segmented_borders(
            row_number,
            column_widths,
            sheet=worksheet,
        ):
            first_column = 1
            for width in column_widths:
                for column in range(first_column, first_column + width):
                    sheet.cell(
                        row=row_number,
                        column=column,
                    ).border = cell_border
                first_column += width

        organization_name = snapshot.get("organization_name", "")
        short_name = snapshot.get("short_name", "")
        company_header_row = None
        if organization_name:
            company_header_row = append_full_width(
                organization_name,
                bold=True,
                size=15,
                align="center",
            )
        if short_name:
            company_header_row = append_full_width(
                f"({short_name})",
                bold=True,
                size=14,
                align="center",
            )
        if company_header_row is not None:
            for column in range(1, column_count + 1):
                worksheet.cell(
                    row=company_header_row,
                    column=column,
                ).border = Border(bottom=thin_black)
        address = snapshot.get("address", "")
        if address:
            address_row = append_full_width(
                f"Юридический адрес: {address}",
                align="center",
            )
            worksheet.row_dimensions[address_row].height = max(
                14,
                worksheet.row_dimensions[address_row].height - 4,
            )
        requisites = snapshot.get("requisites", [])
        if requisites:
            requisites_row = append_full_width(
                ", ".join(requisites),
                align="center",
            )
            worksheet.row_dimensions[requisites_row].height = max(
                14,
                worksheet.row_dimensions[requisites_row].height - 4,
            )
        protocol_branding_end_row = worksheet.max_row
        worksheet.append([""])
        worksheet.merge_cells(
            start_row=worksheet.max_row,
            start_column=1,
            end_row=worksheet.max_row,
            end_column=column_count,
        )
        append_full_width("ПРОТОКОЛ", bold=True, size=13, align="center")

        metadata_row = worksheet.max_row + 1
        worksheet.merge_cells(
            start_row=metadata_row,
            start_column=1,
            end_row=metadata_row,
            end_column=column_count // 2,
        )
        worksheet.merge_cells(
            start_row=metadata_row,
            start_column=column_count // 2 + 1,
            end_row=metadata_row,
            end_column=column_count,
        )
        worksheet.cell(
            row=metadata_row,
            column=1,
            value=f"Дата:   {snapshot.get('protocol_date', '')}",
        )
        worksheet.cell(
            row=metadata_row,
            column=column_count // 2 + 1,
            value=f"№   {snapshot.get('protocol_number', '')}",
        )
        worksheet.cell(row=metadata_row, column=1).alignment = Alignment(
            vertical="center"
        )
        worksheet.cell(
            row=metadata_row,
            column=column_count // 2 + 1,
        ).alignment = Alignment(
            horizontal="right",
            vertical="center",
        )
        metadata_font = Font(
            name="Times New Roman",
            size=10,
            bold=True,
            color="000000",
        )
        worksheet.cell(row=metadata_row, column=1).font = metadata_font
        worksheet.cell(
            row=metadata_row,
            column=column_count // 2 + 1,
        ).font = metadata_font
        city = snapshot.get("city", "")
        if city:
            append_full_width(f"г. {city}", align="center")
        meeting_row = None
        if snapshot.get("meeting_text"):
            meeting_row = append_full_width(
                _format_protocol_meeting_text(snapshot["meeting_text"]),
                align="justify",
            )
        basis_table_title = _protocol_basis_table_title(snapshot)
        if basis_table_title:
            append_full_width(basis_table_title, bold=True)
            basis_header_row, basis_header_cells = append_segmented_row(
                PROTOCOL_BASIS_TABLE_HEADERS,
                PROTOCOL_BASIS_TABLE_WIDTHS,
            )
            worksheet.row_dimensions[basis_header_row].height = 34
            apply_segmented_borders(
                basis_header_row,
                PROTOCOL_BASIS_TABLE_WIDTHS,
            )
            for cell in basis_header_cells:
                cell.font = Font(
                    name="Times New Roman",
                    size=9,
                    bold=True,
                    color="000000",
                )
                cell.alignment = Alignment(
                    horizontal="center",
                    vertical="center",
                    wrap_text=True,
                )
            for index, task in enumerate(
                snapshot.get("basis_tasks", []),
                start=1,
            ):
                basis_row, basis_cells = append_segmented_row(
                    [
                        str(index),
                        task.get("content", ""),
                        task.get("responsible", ""),
                        task.get("due_date", ""),
                        task.get("status", ""),
                    ],
                    PROTOCOL_BASIS_TABLE_WIDTHS,
                )
                apply_segmented_borders(
                    basis_row,
                    PROTOCOL_BASIS_TABLE_WIDTHS,
                )
                line_count = max(
                    estimate_wrapped_lines(
                        cell.value or "",
                        PROTOCOL_BASIS_TABLE_WIDTHS[column],
                    )
                    for column, cell in enumerate(basis_cells)
                )
                worksheet.row_dimensions[basis_row].height = max(
                    36,
                    12 * line_count + 6,
                )
                for column, cell in enumerate(basis_cells, start=1):
                    cell.font = base_font
                    cell.alignment = Alignment(
                        horizontal="justify" if column == 2 else "center",
                        vertical="center",
                        wrap_text=True,
                    )
        if snapshot.get("responsible_people"):
            append_full_width(snapshot["responsible_people"])
        resolution_row = append_full_width(
            _protocol_resolution_title(snapshot),
            bold=True,
        )
        worksheet.row_dimensions[resolution_row].height = 24

        headers = PROTOCOL_TASK_TABLE_HEADERS
        if not _protocol_has_no_new_tasks(snapshot):
            task_header_row, task_header_cells = append_segmented_row(
                headers,
                PROTOCOL_TASK_TABLE_WIDTHS,
            )
            worksheet.row_dimensions[task_header_row].height = 34
            apply_segmented_borders(
                task_header_row,
                PROTOCOL_TASK_TABLE_WIDTHS,
            )
            for cell in task_header_cells:
                cell.font = Font(
                    name="Times New Roman",
                    size=9,
                    bold=True,
                    color="000000",
                )
                cell.alignment = Alignment(
                    horizontal="center",
                    vertical="center",
                    wrap_text=True,
                )

        for index, task in enumerate(snapshot.get("tasks", []), start=1):
            responsibility_details = [
                task.get("organization", ""),
                task.get("responsible_person", ""),
                (
                    f"ИНН {task['organization_inn']}"
                    if task.get("organization_inn")
                    else ""
                ),
                task.get("contract", ""),
            ]
            row_number, values = append_segmented_row(
                [
                    str(index),
                    task.get("content", ""),
                    "\n".join(value for value in responsibility_details if value),
                    task.get("due_date", ""),
                ],
                PROTOCOL_TASK_TABLE_WIDTHS,
            )
            apply_segmented_borders(
                row_number,
                PROTOCOL_TASK_TABLE_WIDTHS,
            )
            row_lines = 1
            for column, cell in enumerate(values):
                cell.font = (
                    Font(
                        name="Times New Roman",
                        size=9,
                        color="000000",
                    )
                    if column == 2
                    else base_font
                )
                cell.border = cell_border
                cell.alignment = Alignment(
                    horizontal=(
                        "justify" if column == 1 else "center"
                    ),
                    vertical="center",
                    wrap_text=True,
                )
                row_lines = max(
                    row_lines,
                    estimate_wrapped_lines(
                        cell.value or "",
                        PROTOCOL_TASK_TABLE_WIDTHS[column],
                    ),
                )
            worksheet.row_dimensions[row_number].height = max(
                24,
                row_lines * 12 + 6,
            )

        append_full_width(
            "Задачи со сроком исполнения «Постоянно» указаны "
            "в приложении к настоящему протоколу."
        )
        absent_organizations = snapshot.get("absent_organizations", [])
        if absent_organizations:
            protocol_date = snapshot.get("protocol_date", "")
            date_text = f"{protocol_date}г. " if protocol_date else ""
            append_full_width(
                f"На совещании {date_text}отсутствовали уполномоченные "
                "представители следующих субподрядных организаций:"
            )
            for organization in absent_organizations:
                append_full_width(f"- {organization};")
            contract_text = snapshot.get("contract_text", "")
            if contract_text:
                append_full_width(
                    " ".join(contract_text.split()),
                    align="justify",
                )

        for full_name in snapshot.get("object_signatories", []):
            append_full_width(f"_________________  {full_name}")
        acknowledgments = snapshot.get("acknowledgments", [])
        if acknowledgments:
            append_full_width("ОЗНАКОМЛЕН:", bold=True)
        for index in range(0, len(acknowledgments), 2):
            row_number = worksheet.max_row + 1
            block_line_counts = []
            for block_index, acknowledgment in enumerate(
                acknowledgments[index:index + 2]
            ):
                column = 1 + block_index * (column_count // 2)
                end_column = column + column_count // 2 - 1
                worksheet.merge_cells(
                    start_row=row_number,
                    start_column=column,
                    end_row=row_number,
                    end_column=end_column,
                )
                cell = worksheet.cell(
                    row=row_number,
                    column=column,
                    value=_protocol_acknowledgment_block(acknowledgment),
                )
                cell.font = Font(
                    name="Times New Roman",
                    size=8,
                    color="000000",
                )
                cell.alignment = Alignment(
                    horizontal="left",
                    vertical="top",
                    wrap_text=True,
                )
                block_line_counts.append(
                    sum(
                        max(
                            1,
                            (
                                len(line)
                                + column_count // 2
                                - 1
                            ) // (column_count // 2),
                        )
                        for line in str(cell.value).splitlines()
                    )
                )
            worksheet.row_dimensions[row_number].height = max(
                22,
                max(block_line_counts, default=1) * 10 + 4,
            )

        for row in worksheet.iter_rows():
            for cell in row:
                if isinstance(cell, MergedCell):
                    continue
                if cell.font.name is None:
                    cell.font = base_font
                if isinstance(cell.value, str):
                    cell.data_type = "s"
        worksheet.print_title_rows = None
        worksheet.print_area = (
            f"A1:{get_column_letter(column_count)}{worksheet.max_row}"
        )
        worksheet.sheet_properties.pageSetUpPr.fitToPage = True
        worksheet.page_setup.fitToWidth = 1
        worksheet.page_setup.fitToHeight = 0
        worksheet.page_setup.orientation = "portrait"
        worksheet.page_setup.paperSize = worksheet.PAPERSIZE_A4
        margin_inches = PROTOCOL_PAGE_MARGIN_MM / 25.4
        worksheet.page_margins.left = margin_inches
        worksheet.page_margins.right = margin_inches
        worksheet.page_margins.top = margin_inches
        worksheet.page_margins.bottom = margin_inches
        worksheet.page_margins.footer = (
            PROTOCOL_PAGE_NUMBER_OFFSET_MM / 25.4
        )
        worksheet.oddFooter.right.text = "&P/&N"
        worksheet.oddFooter.right.size = 8
        worksheet.oddFooter.right.font = "Times New Roman"
        appendix_tasks = snapshot.get("appendix_tasks", [])
        if appendix_tasks:
            appendix_organizations = [
                _format_protocol_appendix_organizations(task)
                for task in appendix_tasks
            ]
            appendix_widths = (
                PROTOCOL_APPENDIX_ALL_CONTRACTORS_WIDTHS
                if all(
                    organization == "Подрядчикам"
                    for organization in appendix_organizations
                )
                else PROTOCOL_TASK_TABLE_WIDTHS
            )
            appendix_worksheet = workbook.create_sheet("Приложение")
            appendix_worksheet.sheet_view.showGridLines = False
            appendix_worksheet.sheet_view.view = "pageBreakPreview"
            for column in range(1, column_count + 1):
                is_wide_column = (
                    column * PROTOCOL_WORKBOOK_WIDE_COLUMN_COUNT
                    // column_count
                    > (column - 1)
                    * PROTOCOL_WORKBOOK_WIDE_COLUMN_COUNT
                    // column_count
                )
                appendix_worksheet.column_dimensions[
                    get_column_letter(column)
                ].width = 1.04 if is_wide_column else 0.94

            def copy_header_row(source_row, target_row):
                source_height = worksheet.row_dimensions[source_row].height
                if source_height is not None:
                    appendix_worksheet.row_dimensions[
                        target_row
                    ].height = source_height
                for merged_range in worksheet.merged_cells.ranges:
                    if merged_range.min_row == source_row:
                        appendix_worksheet.merge_cells(
                            start_row=target_row,
                            start_column=merged_range.min_col,
                            end_row=target_row,
                            end_column=merged_range.max_col,
                        )
                for column in range(1, column_count + 1):
                    source_cell = worksheet.cell(source_row, column)
                    target_cell = appendix_worksheet.cell(
                        target_row,
                        column,
                    )
                    if not isinstance(target_cell, MergedCell):
                        target_cell.value = source_cell.value
                    if source_cell.has_style:
                        target_cell._style = copy(source_cell._style)
                    if source_cell.number_format:
                        target_cell.number_format = source_cell.number_format

            for row_number in range(1, protocol_branding_end_row + 1):
                copy_header_row(row_number, row_number)
            appendix_title_row = protocol_branding_end_row + 1
            appendix_worksheet.merge_cells(
                start_row=appendix_title_row,
                start_column=1,
                end_row=appendix_title_row,
                end_column=column_count,
            )
            appendix_title = appendix_worksheet.cell(
                appendix_title_row,
                1,
                (
                    "ПРИЛОЖЕНИЕ К ПРОТОКОЛУ "
                    f"№ {snapshot.get('protocol_number', '')} "
                    f"от {snapshot.get('protocol_date', '')} Г."
                ),
            )
            appendix_title.font = Font(
                name="Times New Roman",
                size=13,
                bold=True,
                color="000000",
            )
            appendix_title.alignment = Alignment(
                horizontal="center",
                vertical="center",
                wrap_text=True,
            )
            appendix_worksheet.row_dimensions[
                appendix_title_row
            ].height = 24
            appendix_header_row = appendix_title_row + 1
            if meeting_row is not None:
                copy_header_row(meeting_row, appendix_header_row)
                appendix_header_row += 1
                appendix_worksheet.row_dimensions[
                    appendix_header_row
                ].height = 21
                appendix_header_row += 1
            appendix_tasks_title_row = appendix_header_row
            appendix_worksheet.merge_cells(
                start_row=appendix_tasks_title_row,
                start_column=1,
                end_row=appendix_tasks_title_row,
                end_column=column_count,
            )
            appendix_tasks_title = appendix_worksheet.cell(
                appendix_tasks_title_row,
                1,
                "ПОСТОЯННЫЕ ЗАДАЧИ:",
            )
            appendix_tasks_title.font = Font(
                name="Times New Roman",
                size=11,
                bold=True,
                color="000000",
            )
            appendix_tasks_title.alignment = Alignment(
                horizontal="left",
                vertical="center",
                wrap_text=True,
            )
            appendix_worksheet.row_dimensions[
                appendix_tasks_title_row
            ].height = 24
            appendix_header_row = appendix_tasks_title_row + 1
            appendix_header_row, appendix_header_cells = (
                append_segmented_row(
                    PROTOCOL_APPENDIX_TABLE_HEADERS,
                    appendix_widths,
                    sheet=appendix_worksheet,
                )
            )
            header_lines = max(
                estimate_wrapped_lines(header, appendix_widths[column])
                for column, header in enumerate(
                    PROTOCOL_APPENDIX_TABLE_HEADERS
                )
            )
            appendix_worksheet.row_dimensions[
                appendix_header_row
            ].height = max(34, header_lines * 12 + 6)
            apply_segmented_borders(
                appendix_header_row,
                appendix_widths,
                sheet=appendix_worksheet,
            )
            for cell in appendix_header_cells:
                cell.font = Font(
                    name="Times New Roman",
                    size=9,
                    bold=True,
                    color="000000",
                )
                cell.alignment = Alignment(
                    horizontal="center",
                    vertical="center",
                    wrap_text=True,
                )

            for index, (task, organizations) in enumerate(
                zip(appendix_tasks, appendix_organizations),
                start=1,
            ):
                row_number, cells = append_segmented_row(
                    [
                        str(index),
                        task.get("content", ""),
                        organizations,
                        "Постоянно",
                    ],
                    appendix_widths,
                    sheet=appendix_worksheet,
                )
                apply_segmented_borders(
                    row_number,
                    appendix_widths,
                    sheet=appendix_worksheet,
                )
                row_lines = 1
                for column, cell in enumerate(cells):
                    cell.font = (
                        Font(
                            name="Times New Roman",
                            size=9,
                            color="000000",
                        )
                        if column == 2
                        else base_font
                    )
                    cell.border = cell_border
                    cell.alignment = Alignment(
                        horizontal=(
                            "justify" if column == 1 else "center"
                        ),
                        vertical="center",
                        wrap_text=True,
                    )
                    row_lines = max(
                        row_lines,
                        estimate_wrapped_lines(
                            cell.value or "",
                            (
                                max(1, appendix_widths[column] * 2 // 3)
                                if column == 1
                                else appendix_widths[column]
                            ),
                        ),
                    )
                appendix_worksheet.row_dimensions[row_number].height = max(
                    24,
                    row_lines * 12 + 6,
                )
            appendix_worksheet.print_title_rows = (
                f"{appendix_header_row}:{appendix_header_row}"
            )
            appendix_worksheet.print_area = (
                f"A1:{get_column_letter(column_count)}"
                f"{appendix_worksheet.max_row}"
            )
            appendix_worksheet.sheet_properties.pageSetUpPr.fitToPage = True
            appendix_worksheet.page_setup.fitToWidth = 1
            appendix_worksheet.page_setup.fitToHeight = 0
            appendix_worksheet.page_setup.orientation = "portrait"
            appendix_worksheet.page_setup.paperSize = (
                appendix_worksheet.PAPERSIZE_A4
            )
            appendix_worksheet.page_margins.left = margin_inches
            appendix_worksheet.page_margins.right = margin_inches
            appendix_worksheet.page_margins.top = margin_inches
            appendix_worksheet.page_margins.bottom = margin_inches
            appendix_worksheet.page_margins.footer = (
                PROTOCOL_PAGE_NUMBER_OFFSET_MM / 25.4
            )
            appendix_worksheet.oddFooter.right.text = "&P/&N"
            appendix_worksheet.oddFooter.right.size = 8
            appendix_worksheet.oddFooter.right.font = "Times New Roman"
        workbook.properties.title = (
            f"Протокол №{snapshot.get('protocol_number', '')} "
            f"от {snapshot.get('protocol_date', '')}"
        )
        output = BytesIO()
        workbook.save(output)
        return output.getvalue()

    @staticmethod
    def _create_protocol_pdf(snapshot):
        font_path = _windows_font_path("times.ttf")
        bold_font_path = _windows_font_path("timesbd.ttf")
        font_name = "FieldNoteTimes"
        bold_font_name = "FieldNoteTimesBold"
        if font_name not in pdfmetrics.getRegisteredFontNames():
            pdfmetrics.registerFont(TTFont(font_name, str(font_path)))
        if bold_font_name not in pdfmetrics.getRegisteredFontNames():
            pdfmetrics.registerFont(TTFont(bold_font_name, str(bold_font_path)))

        output = BytesIO()
        document = SimpleDocTemplate(
            output,
            pagesize=A4,
            rightMargin=PROTOCOL_PAGE_MARGIN_MM * mm,
            leftMargin=PROTOCOL_PAGE_MARGIN_MM * mm,
            topMargin=PROTOCOL_PAGE_MARGIN_MM * mm,
            bottomMargin=PROTOCOL_PAGE_MARGIN_MM * mm,
            title=(
                f"Протокол №{snapshot.get('protocol_number', '')} "
                f"от {snapshot.get('protocol_date', '')}"
            ),
        )
        available_width = A4[0] - 2 * PROTOCOL_PAGE_MARGIN_MM * mm
        styles = getSampleStyleSheet()
        body_style = ParagraphStyle(
            "ProtocolExportBody",
            parent=styles["BodyText"],
            fontName=font_name,
            fontSize=10,
            leading=12,
            alignment=TA_JUSTIFY,
            textColor=colors.black,
            spaceAfter=3,
            wordWrap="CJK",
        )
        left_style = ParagraphStyle(
            "ProtocolExportLeft",
            parent=body_style,
            alignment=TA_LEFT,
        )
        centered_style = ParagraphStyle(
            "ProtocolExportCentered",
            parent=body_style,
            alignment=1,
        )
        header_detail_style = ParagraphStyle(
            "ProtocolExportHeaderDetail",
            parent=centered_style,
            fontSize=8,
            leading=9,
            spaceBefore=0,
            spaceAfter=0,
        )
        justified_style = ParagraphStyle(
            "ProtocolExportJustified",
            parent=body_style,
            alignment=TA_JUSTIFY,
            wordWrap=None,
        )
        title_style = ParagraphStyle(
            "ProtocolExportTitle",
            parent=body_style,
            fontName=bold_font_name,
            fontSize=13,
            leading=16,
            alignment=1,
            textColor=colors.black,
            spaceBefore=24,
            spaceAfter=8,
        )
        header_style = ParagraphStyle(
            "ProtocolExportHeader",
            parent=body_style,
            fontName=bold_font_name,
            fontSize=9,
            leading=11,
            textColor=colors.black,
            alignment=1,
            spaceAfter=0,
        )
        bold_style = ParagraphStyle(
            "ProtocolExportBold",
            parent=left_style,
            fontName=bold_font_name,
        )

        def paragraph(value, style=body_style):
            text = escape(str(value)).replace("\n", "<br/>")
            return Paragraph(text or "—", style)

        story = []
        if snapshot.get("organization_name"):
            company_style = ParagraphStyle(
                "ProtocolExportCompany",
                parent=bold_style,
                fontSize=15,
                leading=18,
                alignment=1,
                spaceAfter=2,
                spaceBefore=0,
            )
            story.append(paragraph(snapshot["organization_name"], company_style))
        if snapshot.get("short_name"):
            short_name_style = ParagraphStyle(
                "ProtocolExportShortName",
                parent=bold_style,
                fontSize=14,
                leading=17,
                alignment=1,
                spaceBefore=0,
                spaceAfter=2,
            )
            story.append(paragraph(f"({snapshot['short_name']})", short_name_style))
        story.append(HRFlowable(
            width="100%",
            thickness=0.7,
            color=colors.black,
            spaceBefore=0,
            spaceAfter=0,
        ))
        if snapshot.get("address"):
            story.append(
                paragraph(
                    f"Юридический адрес: {snapshot['address']}",
                    header_detail_style,
                )
            )
        requisites = snapshot.get("requisites", [])
        if requisites:
            story.append(
                paragraph(", ".join(requisites), header_detail_style)
            )
        appendix_header_story = deepcopy(story)
        appendix_header_story.append(
            paragraph(
                (
                    "ПРИЛОЖЕНИЕ К ПРОТОКОЛУ "
                    f"№ {snapshot.get('protocol_number', '')} "
                    f"от {snapshot.get('protocol_date', '')} Г."
                ),
                title_style,
            )
        )
        story.append(paragraph("ПРОТОКОЛ", title_style))
        metadata_style = ParagraphStyle(
            "ProtocolExportMetadata",
            parent=left_style,
            fontName=bold_font_name,
            fontSize=10,
            leading=12,
        )
        metadata_right_style = ParagraphStyle(
            "ProtocolExportMetadataRight",
            parent=metadata_style,
            alignment=2,
        )
        metadata = [[
            paragraph(
                f"Дата: {snapshot.get('protocol_date', '')}",
                metadata_style,
            ),
            paragraph(
                f"№ {snapshot.get('protocol_number', '')}",
                metadata_right_style,
            ),
        ]]
        metadata_table = Table(
            metadata,
            colWidths=[available_width / 2] * 2,
        )
        metadata_table.setStyle(
            TableStyle([
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("ALIGN", (1, 0), (1, 0), "RIGHT"),
                ("LEFTPADDING", (0, 0), (-1, -1), 0),
                ("RIGHTPADDING", (0, 0), (-1, -1), 0),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
            ])
        )
        story.append(metadata_table)
        if snapshot.get("city"):
            story.append(paragraph(f"г. {snapshot['city']}", centered_style))
        if snapshot.get("meeting_text"):
            meeting_paragraph = paragraph(
                _format_protocol_meeting_text(snapshot["meeting_text"]),
                justified_style,
            )
            story.append(meeting_paragraph)
            appendix_header_story.append(deepcopy(meeting_paragraph))
        basis_table_title = _protocol_basis_table_title(snapshot)
        if basis_table_title:
            story.append(paragraph(basis_table_title, bold_style))
            basis_relative_widths = (6, 30, 35, 13, 16)
            basis_width_scale = (
                available_width / sum(basis_relative_widths)
            )
            basis_table_rows = [
                [
                    paragraph(value, header_style)
                    for value in PROTOCOL_BASIS_TABLE_HEADERS
                ]
            ]
            for index, task in enumerate(
                snapshot.get("basis_tasks", []),
                start=1,
            ):
                basis_table_rows.append(
                    [
                        paragraph(str(index), centered_style),
                        paragraph(task.get("content", ""), justified_style),
                        paragraph(task.get("responsible", ""), centered_style),
                        paragraph(task.get("due_date", ""), centered_style),
                        paragraph(task.get("status", ""), centered_style),
                    ]
                )
            basis_table = Table(
                basis_table_rows,
                colWidths=[
                    width * basis_width_scale
                    for width in basis_relative_widths
                ],
                repeatRows=1,
                hAlign="LEFT",
                splitByRow=1,
            )
            basis_table.setStyle(
                TableStyle([
                    ("GRID", (0, 0), (-1, -1), 0.6, colors.black),
                    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                    ("LEFTPADDING", (0, 0), (-1, -1), 3),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 3),
                    ("TOPPADDING", (0, 0), (-1, -1), 2),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
                ])
            )
            story.extend([Spacer(1, 4), basis_table])
        if snapshot.get("responsible_people"):
            story.append(paragraph(snapshot["responsible_people"]))
        story.append(paragraph(
            _protocol_resolution_title(snapshot),
            bold_style,
        ))
        responsibility_style = ParagraphStyle(
            "ProtocolExportResponsibility",
            parent=centered_style,
            fontSize=10,
            leading=12,
            spaceAfter=0,
        )

        table_headers = PROTOCOL_TASK_TABLE_HEADERS
        table_rows = (
            []
            if _protocol_has_no_new_tasks(snapshot)
            else [[paragraph(value, header_style) for value in table_headers]]
        )
        for index, task in enumerate(snapshot.get("tasks", []), start=1):
            responsibility_details = [
                task.get("organization", ""),
                task.get("responsible_person", ""),
                (
                    f"ИНН {task['organization_inn']}"
                    if task.get("organization_inn")
                    else ""
                ),
                task.get("contract", ""),
            ]
            table_rows.append(
                [
                    paragraph(index, centered_style),
                    paragraph(task.get("content", ""), justified_style),
                    paragraph(
                        "\n".join(
                            value
                            for value in responsibility_details
                            if value
                        ),
                        responsibility_style,
                    ),
                    paragraph(task.get("due_date", ""), centered_style),
                ]
            )
        if table_rows:
            relative_widths = (7, 36, 40, 17)
            width_scale = available_width / sum(relative_widths)
            task_table = Table(
                table_rows,
                colWidths=[
                    width * width_scale for width in relative_widths
                ],
                repeatRows=1,
                hAlign="LEFT",
                splitByRow=1,
            )
            task_table.setStyle(
                TableStyle([
                    ("GRID", (0, 0), (-1, -1), 0.6, colors.black),
                    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                    ("LEFTPADDING", (0, 0), (-1, -1), 3),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 3),
                    ("TOPPADDING", (0, 0), (-1, -1), 2),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
                ])
            )
            story.extend([Spacer(1, 4), task_table])
        appendix_tasks = snapshot.get("appendix_tasks", [])
        appendix_story = []
        if appendix_tasks:
            appendix_organization_style = ParagraphStyle(
                "ProtocolExportAppendixOrganizations",
                parent=body_style,
                fontSize=9,
                leading=10,
                alignment=1,
                spaceAfter=0,
            )
            appendix_headers = PROTOCOL_APPENDIX_TABLE_HEADERS
            appendix_rows = [
                [
                    paragraph(value, header_style)
                    for value in appendix_headers
                ]
            ]
            appendix_organizations = [
                _format_protocol_appendix_organizations(task)
                for task in appendix_tasks
            ]
            appendix_relative_widths = (
                PROTOCOL_APPENDIX_ALL_CONTRACTORS_WIDTHS
                if all(
                    organization == "Подрядчикам"
                    for organization in appendix_organizations
                )
                else (7, 36, 40, 17)
            )
            appendix_width_scale = (
                available_width / sum(appendix_relative_widths)
            )
            for index, (task, organizations) in enumerate(
                zip(appendix_tasks, appendix_organizations),
                start=1,
            ):
                appendix_rows.append(
                    [
                        paragraph(index, centered_style),
                        paragraph(
                            task.get("content", ""),
                            justified_style,
                        ),
                        paragraph(
                            organizations,
                            appendix_organization_style,
                        ),
                        paragraph("Постоянно", centered_style),
                    ]
                )
            appendix_table = Table(
                appendix_rows,
                colWidths=[
                    width * appendix_width_scale
                    for width in appendix_relative_widths
                ],
                repeatRows=1,
                hAlign="LEFT",
                splitByRow=1,
            )
            appendix_table_style = [
                ("GRID", (0, 0), (-1, -1), 0.6, colors.black),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("LEFTPADDING", (0, 0), (-1, -1), 3),
                ("RIGHTPADDING", (0, 0), (-1, -1), 3),
                ("TOPPADDING", (0, 0), (-1, -1), 2),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
            ]
            appendix_table.setStyle(TableStyle(appendix_table_style))
            appendix_story.extend([
                PageBreak(),
                *appendix_header_story,
                Spacer(1, 6),
                paragraph("ПОСТОЯННЫЕ ЗАДАЧИ:", bold_style),
                appendix_table,
            ])
        story.extend([
            Spacer(1, 4),
            paragraph(
                "Задачи со сроком исполнения «Постоянно» указаны "
                "в приложении к настоящему протоколу."
            ),
        ])
        absent_organizations = snapshot.get("absent_organizations", [])
        if absent_organizations:
            protocol_date = snapshot.get("protocol_date", "")
            date_text = f"{protocol_date}г. " if protocol_date else ""
            story.append(paragraph(
                f"На совещании {date_text}отсутствовали уполномоченные "
                "представители следующих субподрядных организаций:"
            ))
            for organization in absent_organizations:
                story.append(paragraph(f"- {organization};"))
            if snapshot.get("contract_text"):
                story.append(
                    paragraph(
                        " ".join(snapshot["contract_text"].split()),
                        justified_style,
                    )
                )

        signature_style = ParagraphStyle(
            "ProtocolExportSignature",
            parent=left_style,
            leading=10,
            spaceAfter=3,
        )
        for full_name in snapshot.get("object_signatories", []):
            story.append(
                paragraph(f"_________________  {full_name}", signature_style)
            )
        acknowledgments = snapshot.get("acknowledgments", [])
        acknowledgment_story = []
        if acknowledgments:
            acknowledgment_story.append(
                paragraph("ОЗНАКОМЛЕН:", bold_style)
            )
        acknowledgment_style = ParagraphStyle(
            "ProtocolExportAcknowledgment",
            parent=body_style,
            fontSize=8,
            leading=8,
            spaceBefore=0,
            spaceAfter=0,
            alignment=0,
        )
        acknowledgment_rows = []
        for index in range(0, len(acknowledgments), 2):
            row = [
                paragraph(
                    _protocol_acknowledgment_block(acknowledgment),
                    acknowledgment_style,
                )
                for acknowledgment in acknowledgments[index:index + 2]
            ]
            if len(row) == 1:
                row.append(paragraph("", acknowledgment_style))
            acknowledgment_rows.append(row)
        if acknowledgment_rows:
            acknowledgment_table = Table(
                acknowledgment_rows,
                colWidths=[
                    available_width / 2,
                    available_width / 2,
                ],
                hAlign="LEFT",
            )
            acknowledgment_table_style = [
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("LEFTPADDING", (0, 0), (-1, -1), 2),
                ("RIGHTPADDING", (0, 0), (-1, -1), 4),
                ("TOPPADDING", (0, 0), (-1, -1), 0),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 0),
            ]
            if len(acknowledgment_rows) > 1:
                acknowledgment_table_style.append(
                    ("BOTTOMPADDING", (0, 0), (-1, -2), 8)
                )
            acknowledgment_table.setStyle(
                TableStyle(acknowledgment_table_style)
            )
            acknowledgment_story.append(acknowledgment_table)
        story.extend(acknowledgment_story)
        story.extend(appendix_story)

        class NumberedCanvas(Canvas):
            def __init__(self, *args, **kwargs):
                super().__init__(*args, **kwargs)
                self.saved_page_states = []

            def showPage(self):
                self.saved_page_states.append(dict(self.__dict__))
                self._startPage()

            def save(self):
                total_pages = len(self.saved_page_states)
                for page_number, state in enumerate(
                    self.saved_page_states,
                    start=1,
                ):
                    self.__dict__.update(state)
                    self.saveState()
                    self.setFont(font_name, 8)
                    self.drawRightString(
                        A4[0] - PROTOCOL_PAGE_MARGIN_MM * mm,
                        PROTOCOL_PAGE_NUMBER_OFFSET_MM * mm,
                        f"{page_number}/{total_pages}",
                    )
                    self.restoreState()
                    Canvas.showPage(self)
                Canvas.save(self)

        document.build(story, canvasmaker=NumberedCanvas)
        return output.getvalue()

    @staticmethod
    def _create_protocol_analytics_pdf(
        snapshot,
        analytics,
        report_title=None,
        report_subtitle="",
    ):
        font_path = _windows_font_path("arial.ttf")
        bold_font_path = _windows_font_path("arialbd.ttf")
        font_name = "FieldNoteAnalyticsArial"
        bold_font_name = "FieldNoteAnalyticsArialBold"
        if font_name not in pdfmetrics.getRegisteredFontNames():
            pdfmetrics.registerFont(TTFont(font_name, str(font_path)))
        if bold_font_name not in pdfmetrics.getRegisteredFontNames():
            pdfmetrics.registerFont(TTFont(bold_font_name, str(bold_font_path)))

        page_size = landscape(A3)
        margin = 12 * mm
        available_width = page_size[0] - 2 * margin
        output = BytesIO()
        protocol_number = str(snapshot.get("protocol_number") or "—")
        protocol_date = str(snapshot.get("protocol_date") or "—")
        report_title = report_title or (
            f"Аналитика по протоколу №{protocol_number} "
            f"от {protocol_date}г."
        )
        document_title = (
            f"{report_title} · {report_subtitle}"
            if report_subtitle
            else report_title
        )
        document = SimpleDocTemplate(
            output,
            pagesize=page_size,
            rightMargin=margin,
            leftMargin=margin,
            topMargin=10 * mm,
            bottomMargin=12 * mm,
            title=document_title,
        )
        base_styles = getSampleStyleSheet()
        title_style = ParagraphStyle(
            "ProtocolAnalyticsPdfTitle",
            parent=base_styles["Title"],
            fontName=bold_font_name,
            fontSize=16,
            leading=20,
            alignment=TA_LEFT,
            textColor=colors.HexColor("#172554"),
            spaceAfter=4,
        )
        section_style = ParagraphStyle(
            "ProtocolAnalyticsPdfSection",
            parent=base_styles["Heading2"],
            fontName=bold_font_name,
            fontSize=10,
            leading=13,
            textColor=colors.HexColor("#263A5A"),
            spaceBefore=8,
            spaceAfter=5,
        )
        header_style = ParagraphStyle(
            "ProtocolAnalyticsPdfHeader",
            parent=base_styles["BodyText"],
            fontName=bold_font_name,
            fontSize=7,
            leading=8,
            alignment=TA_LEFT,
            textColor=colors.white,
            wordWrap="CJK",
        )
        cell_style = ParagraphStyle(
            "ProtocolAnalyticsPdfCell",
            parent=base_styles["BodyText"],
            fontName=font_name,
            fontSize=7,
            leading=9,
            textColor=colors.HexColor("#1E293B"),
            wordWrap="CJK",
        )
        metric_value_style = ParagraphStyle(
            "ProtocolAnalyticsPdfMetricValue",
            parent=base_styles["BodyText"],
            fontName=bold_font_name,
            fontSize=13,
            leading=16,
            alignment=TA_CENTER,
            textColor=colors.HexColor("#263A5A"),
        )
        metric_label_style = ParagraphStyle(
            "ProtocolAnalyticsPdfMetricLabel",
            parent=cell_style,
            fontSize=7,
            leading=9,
            alignment=TA_CENTER,
            textColor=colors.HexColor("#475569"),
        )

        story = [
            Paragraph(escape(report_title), title_style),
        ]
        if report_subtitle:
            story.append(Paragraph(escape(report_subtitle), cell_style))
        story.extend(
            [
                Paragraph(
                    f"Дата экспорта: {datetime.now().strftime('%d.%m.%Y')}",
                    cell_style,
                ),
                Spacer(1, 8),
            ]
        )
        total_fines = f'{analytics["total_fines"]:,.2f} ₽'.replace(",", " ")
        if not analytics["fines_complete"]:
            total_fines += " (неполный расчёт)"
        completion_percentage = (
            f'{analytics["completion_percentage"]:.1f}%'
            .replace(".0%", "%")
        )
        metrics = (
            ("Всего задач", str(analytics["task_count"])),
            ("Процент выполнения", completion_percentage),
            ("Актуальные задачи", str(analytics["active_task_count"])),
            (
                "Средний сдвиг срока",
                f'{analytics["average_shift_days"]:.1f} дн. / '
                f'{analytics["average_shift_months"]:.1f} мес.',
            ),
            ("Возможные штрафы", total_fines),
        )
        metric_table = Table(
            [[
                [
                    Paragraph(escape(value), metric_value_style),
                    Paragraph(escape(label), metric_label_style),
                ]
                for label, value in metrics
            ]],
            colWidths=[available_width / len(metrics)] * len(metrics),
        )
        metric_table.setStyle(
            TableStyle(
                [
                    ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#EEF2F8")),
                    ("BOX", (0, 0), (-1, -1), 0.5, colors.HexColor("#CBD5E1")),
                    ("INNERGRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#CBD5E1")),
                    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                    ("TOPPADDING", (0, 0), (-1, -1), 9),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 9),
                ]
            )
        )
        story.extend((metric_table, Spacer(1, 10)))

        def chart_background(drawing):
            drawing.add(
                Rect(
                    0,
                    0,
                    drawing.width,
                    drawing.height,
                    fillColor=colors.HexColor("#F8FAFC"),
                    strokeColor=colors.HexColor("#CBD5E1"),
                    strokeWidth=0.5,
                )
            )

        def bar_drawing(rows, drawing_width, height=150):
            drawing = Drawing(drawing_width, height)
            chart_background(drawing)
            rows = list(rows[:7])
            if not rows:
                drawing.add(
                    String(
                        drawing_width / 2 - 22,
                        height / 2,
                        "Нет данных",
                        fontName=font_name,
                        fontSize=8,
                        fillColor=colors.HexColor("#64748B"),
                    )
                )
                return drawing

            label_width = min(138, drawing_width * 0.4)
            bar_x = label_width + 8
            bar_area = max(28, drawing_width - bar_x - 30)
            max_count = max(max(count for _, count in rows), 1)
            row_height = (height - 12) / len(rows)
            bar_color = colors.HexColor("#9DAFD4")
            for index, (label, count) in enumerate(rows):
                y = height - (index + 1) * row_height + row_height / 2
                label_text = str(label)
                while (
                    label_text
                    and pdfmetrics.stringWidth(
                        label_text,
                        font_name,
                        7,
                    ) > label_width - 8
                ):
                    label_text = label_text[:-2].rstrip() + "…"
                drawing.add(
                    String(
                        5,
                        y - 2,
                        label_text,
                        fontName=font_name,
                        fontSize=7,
                        fillColor=colors.HexColor("#334155"),
                    )
                )
                current_width = bar_area * count / max_count
                if current_width:
                    drawing.add(
                        Rect(
                            bar_x,
                            y - 4,
                            current_width,
                            8,
                            fillColor=bar_color,
                            strokeColor=bar_color,
                        )
                    )
                drawing.add(
                    String(
                        bar_x + current_width + 4,
                        y - 2,
                        str(count),
                        fontName=bold_font_name,
                        fontSize=7,
                        fillColor=colors.HexColor("#334155"),
                    )
                )
            return drawing

        def pie_drawing(rows, drawing_width, height=150):
            active_rows = [
                (label, count)
                for label, count in rows
                if count > 0
            ]
            height = max(height, 34 + 42 * len(active_rows))
            drawing = Drawing(drawing_width, height)
            chart_background(drawing)
            total = sum(count for _, count in active_rows)
            if not total:
                drawing.add(
                    String(
                        drawing_width / 2 - 22,
                        height / 2,
                        "Нет данных",
                        fontName=font_name,
                        fontSize=8,
                        fillColor=colors.HexColor("#64748B"),
                    )
                )
                return drawing

            palette = (
                colors.HexColor("#9DAFD4"),
                colors.HexColor("#E6D28F"),
                colors.HexColor("#C28B91"),
                colors.HexColor("#79B3A1"),
            )
            radius = min(52, height * 0.34, drawing_width * 0.17)
            center_x = radius + 12
            center_y = height / 2
            legend_x = center_x + radius + 18
            start_angle = 90
            for index, (label, count) in enumerate(active_rows):
                extent = 360 * count / total
                color_index = ANALYTICS_STATUS_PALETTE_INDEX.get(
                    str(label).strip(),
                    index,
                )
                fill_color = palette[color_index % len(palette)]
                if len(active_rows) == 1:
                    drawing.add(
                        Circle(
                            center_x,
                            center_y,
                            radius,
                            fillColor=fill_color,
                            strokeColor=colors.white,
                            strokeWidth=0.7,
                        )
                    )
                else:
                    segments = max(3, int(extent / 5))
                    points = [center_x, center_y]
                    for segment in range(segments + 1):
                        angle = math.radians(
                            start_angle + extent * segment / segments
                        )
                        points.extend(
                            (
                                center_x + radius * math.cos(angle),
                                center_y + radius * math.sin(angle),
                            )
                        )
                    drawing.add(
                        Polygon(
                            points,
                            fillColor=fill_color,
                            strokeColor=colors.white,
                            strokeWidth=0.7,
                        )
                    )
                start_angle += extent
                label_lines = (
                    ("Строительно-", "монтажные работы")
                    if label == "Строительно-монтажные работы"
                    else (
                        ("Исполнительная", "документация")
                        if label == "Исполнительная документация"
                        else (str(label),)
                    )
                )
                label_y, count_y = _analytics_pie_legend_positions(
                    height,
                    index,
                )
                drawing.add(
                    Rect(
                        legend_x,
                        label_y - 4,
                        8,
                        8,
                        fillColor=fill_color,
                        strokeColor=fill_color,
                    )
                )
                for line_index, line in enumerate(label_lines):
                    drawing.add(
                        String(
                            legend_x + 13,
                            label_y - line_index * 9,
                            line,
                            fontName=font_name,
                            fontSize=7,
                            fillColor=colors.HexColor("#334155"),
                        )
                    )
                drawing.add(
                    String(
                        legend_x + 13,
                        count_y,
                        f"{count} задач · {count / total:.0%}",
                        fontName=font_name,
                        fontSize=7,
                        fillColor=colors.HexColor("#64748B"),
                    )
                )
            return drawing

        chart_width = available_width / 2
        chart_drawing_width = chart_width - 16
        chart_panels = (
            (
                "Воронка статусов",
                bar_drawing(analytics["status_rows"], chart_drawing_width),
            ),
            (
                "Воронка статусов (круговая)",
                pie_drawing(analytics["status_rows"], chart_drawing_width),
            ),
        )
        chart_title_style = ParagraphStyle(
            "ProtocolAnalyticsPdfChartTitle",
            parent=cell_style,
            fontName=bold_font_name,
            fontSize=8,
            leading=10,
            textColor=colors.HexColor("#263A5A"),
        )
        chart_cells = []
        for chart_title, drawing in chart_panels:
            panel = Table(
                [
                    [Paragraph(escape(chart_title), chart_title_style)],
                    [drawing],
                ],
                colWidths=[chart_width - 8],
            )
            panel.setStyle(
                TableStyle(
                    [
                        ("BACKGROUND", (0, 0), (-1, -1), colors.white),
                        ("BOX", (0, 0), (-1, -1), 0.5, colors.HexColor("#CBD5E1")),
                        ("LEFTPADDING", (0, 0), (-1, -1), 4),
                        ("RIGHTPADDING", (0, 0), (-1, -1), 4),
                        ("TOPPADDING", (0, 0), (-1, -1), 4),
                        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
                    ]
                )
            )
            chart_cells.append(panel)
        charts_table = Table(
            [chart_cells],
            colWidths=[chart_width] * 2,
            hAlign="LEFT",
        )
        charts_table.setStyle(
            TableStyle(
                [
                    ("VALIGN", (0, 0), (-1, -1), "TOP"),
                    ("LEFTPADDING", (0, 0), (-1, -1), 0),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 4),
                    ("TOPPADDING", (0, 0), (-1, -1), 0),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 0),
                ]
            )
        )
        story.extend((charts_table, Spacer(1, 10)))

        def append_table(title, headers, rows, relative_widths, row_tints=None):
            story.append(Paragraph(escape(title), section_style))
            widths_scale = available_width / sum(relative_widths)
            column_widths = [
                width * widths_scale for width in relative_widths
            ]
            table_rows = [
                [
                    Paragraph(escape(str(header)), header_style)
                    for header in headers
                ]
            ]
            for row in rows:
                table_rows.append(
                    [
                        Paragraph(
                            escape(str(value)).replace("\n", "<br/>") or "—",
                            cell_style,
                        )
                        for value in row
                    ]
                )
            if not rows:
                table_rows.append(
                    [
                        Paragraph("Нет данных для отображения.", cell_style)
                    ]
                    + [""] * (len(headers) - 1)
                )
            table = Table(
                table_rows,
                colWidths=column_widths,
                repeatRows=1,
                hAlign="LEFT",
            )
            table_styles = [
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#263A5A")),
                ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#CBD5E1")),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F8FAFC")]),
                ("LEFTPADDING", (0, 0), (-1, -1), 4),
                ("RIGHTPADDING", (0, 0), (-1, -1), 4),
                ("TOPPADDING", (0, 0), (-1, -1), 4),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
            ]
            if row_tints:
                for row_index, tint in enumerate(row_tints, start=1):
                    for column_index, tint_color in enumerate(tint):
                        if tint_color is not None:
                            table_styles.append(
                                (
                                    "BACKGROUND",
                                    (column_index, row_index),
                                    (column_index, row_index),
                                    tint_color,
                                )
                            )
            table.setStyle(TableStyle(table_styles))
            story.extend((table, Spacer(1, 8)))

        antirating_rows = [
            (
                name,
                active,
                not_completed,
                shifted_count,
                f"{average_shift:.1f}" if shifted_count else "—",
            )
            for (
                name,
                active,
                not_completed,
                shifted_count,
                average_shift,
            ) in analytics["contractor_rows"]
            if active
        ]
        tint_failure = colors.HexColor("#F0DBE1")
        tint_shift = colors.HexColor("#F1E3C8")
        tint_clear = colors.HexColor("#E2EEE8")
        antirating_tints = []
        for row in antirating_rows:
            average_shift = float(row[4]) if row[4] != "—" else 0
            antirating_tints.append(
                [
                    None,
                    colors.HexColor("#E2E9F7"),
                    tint_failure if row[2] else tint_clear,
                    tint_shift if row[3] else tint_clear,
                    (
                        tint_failure
                        if average_shift > 30
                        else tint_shift
                        if average_shift > 0
                        else tint_clear
                    ),
                ]
            )
        append_table(
            "Антирейтинг подрядчиков · нагрузка и срывы",
            (
                "Подрядчик",
                "Актуальные задачи",
                "Не выполнено",
                "Сдвинуто сроков",
                "Средний сдвиг, дн.",
            ),
            antirating_rows,
            (280, 110, 110, 120, 130),
            row_tints=antirating_tints,
        )
        append_table(
            "Расчёт штрафов по подрядчикам",
            (
                "Подрядчик",
                "Непосещение",
                "Сумма за непосещение",
                "Не выполнено",
                "Сумма за задачи",
                "Итого",
                "Не рассчитано / причина",
            ),
            analytics["fine_rows"],
            (190, 75, 120, 75, 110, 100, 220),
        )
        if not analytics["fines_complete"]:
            story.append(
                Paragraph(
                    escape(
                        "Внимание: расчёт штрафов неполный. "
                        + "; ".join(analytics["unresolved_fines"])
                    ),
                    cell_style,
                )
            )
        if snapshot.get("show_task_table", True):
            append_table(
                "Задачи",
                (
                    "№ п/п",
                    "Содержание поручения",
                    "Подрядчик",
                    "Первоначальный срок",
                    "Статус",
                    "Новый срок",
                    "Сдвиг срока",
                    "Категория",
                    "Штраф за невыполнение",
                ),
                analytics["task_rows"],
                (35, 270, 135, 95, 105, 95, 75, 180, 125),
            )
        if "analytics_protocol_statistics" in snapshot:
            protocol_statistics = snapshot["analytics_protocol_statistics"]
            append_table(
                "Статистика процента выполнения задач по протоколам",
                (
                    "№ протокола",
                    "Дата",
                    "Всего задач",
                    "Выполнено",
                    "Процент выполнения",
                ),
                protocol_statistics,
                (100, 100, 100, 100, 130),
            )

        def draw_page_number(canvas, _document):
            canvas.saveState()
            canvas.setFont(bold_font_name, 8)
            canvas.setFillColor(colors.HexColor("#263A5A"))
            canvas.drawRightString(
                page_size[0] - margin,
                page_size[1] - 6 * mm,
                "Sablin's FieldNote",
            )
            canvas.setFont("Helvetica", 8)
            canvas.setFillColor(colors.HexColor("#64748B"))
            canvas.drawRightString(
                page_size[0] - margin,
                6 * mm,
                str(canvas.getPageNumber()),
            )
            canvas.restoreState()

        document.build(
            story,
            onFirstPage=draw_page_number,
            onLaterPages=draw_page_number,
        )
        return output.getvalue()

    def _export_current_protocol(self):
        snapshot = self.protocol_current_snapshot
        if not snapshot:
            messagebox.showerror(
                "Не удалось экспортировать протокол",
                "Нет сформированного протокола для экспорта.",
                parent=self,
            )
            return
        selected_type = tk.StringVar(self, value="Excel (*.xlsx)")
        number = snapshot.get("protocol_number", "").strip() or "без_номера"
        date = snapshot.get("protocol_date", "").strip() or "без_даты"
        initial_name = re.sub(
            r'[<>:"/\\|?*]+',
            "_",
            f"Протокол №{number} от {date}",
        )
        selected_path = filedialog.asksaveasfilename(
            parent=self,
            title="Экспорт протокола",
            initialfile=initial_name,
            defaultextension=".xlsx",
            filetypes=(
                ("Excel (*.xlsx)", "*.xlsx"),
                ("PDF (*.pdf)", "*.pdf"),
            ),
            typevariable=selected_type,
        )
        if not selected_path:
            return

        extension = (
            ".pdf"
            if selected_type.get() == "PDF (*.pdf)"
            else ".xlsx"
        )
        export_path = Path(selected_path)
        if export_path.suffix.casefold() != extension:
            export_path = export_path.with_suffix(extension)
        try:
            if extension == ".pdf":
                export_path.write_bytes(
                    self._create_protocol_pdf(snapshot)
                )
            else:
                export_path.write_bytes(
                    self._create_protocol_workbook(snapshot)
                )
        except (OSError, ValueError) as error:
            messagebox.showerror(
                "Не удалось экспортировать протокол",
                str(error),
                parent=self,
            )
            return
        self._show_export_success(export_path)

    def _export_contractors(self):
        selected_type = tk.StringVar(self, value="Excel (*.xlsx)")
        selected_path = filedialog.asksaveasfilename(
            parent=self,
            title="Экспорт списка подрядчиков",
            initialfile="Список подрядчиков",
            defaultextension=".xlsx",
            filetypes=(
                ("Excel (*.xlsx)", "*.xlsx"),
                ("PDF (*.pdf)", "*.pdf"),
            ),
            typevariable=selected_type,
        )
        if not selected_path:
            return

        records = self._get_contractor_export_records()
        if not records:
            messagebox.showinfo(
                "Экспорт подрядчиков",
                "Список подрядчиков пуст.",
                parent=self,
            )
            return

        extension = (
            ".pdf"
            if selected_type.get() == "PDF (*.pdf)"
            else ".xlsx"
        )
        export_path = Path(selected_path)
        if export_path.suffix.casefold() != extension:
            export_path = export_path.with_suffix(extension)

        try:
            if extension == ".pdf":
                export_path.write_bytes(self._create_contractors_pdf(records))
            else:
                export_path.write_bytes(
                    self._create_contractors_workbook(records)
                )
        except (OSError, ValueError) as error:
            messagebox.showerror(
                "Не удалось экспортировать подрядчиков",
                str(error),
                parent=self,
            )
            return

        self._show_export_success(export_path)

    def _show_export_success(self, export_path):
        dialog = tk.Toplevel(self)
        dialog.title("Экспорт завершён")
        dialog.configure(background=COLORS["window"])
        dialog.resizable(False, False)
        dialog.transient(self)

        content = ttk.Frame(dialog, style="Surface.TFrame", padding=20)
        content.pack(fill="both", expand=True)
        ttk.Label(
            content,
            text="Экспорт завершён",
            style="Section.TLabel",
        ).pack(anchor="w", pady=(0, 10))
        ttk.Label(
            content,
            text="Файл сохранён:",
            style="EmptyText.TLabel",
        ).pack(anchor="w")
        ttk.Label(
            content,
            text=str(export_path),
            style="EmptyText.TLabel",
            wraplength=440,
            justify="left",
        ).pack(anchor="w", pady=(4, 16))

        tk.Button(
            content,
            text="Готово",
            command=dialog.destroy,
            background=COLORS["accent"],
            foreground="#0B1220",
            activebackground=COLORS["accent_hover"],
            activeforeground="#0B1220",
            borderwidth=0,
            relief="flat",
            font=("Segoe UI", 9, "bold"),
            padx=14,
            pady=6,
            cursor="hand2",
        ).pack(anchor="e")
        dialog.bind("<Return>", lambda _event: dialog.destroy())
        dialog.protocol("WM_DELETE_WINDOW", dialog.destroy)
        dialog.update_idletasks()
        x = self.winfo_rootx() + (self.winfo_width() - dialog.winfo_width()) // 2
        y = self.winfo_rooty() + (self.winfo_height() - dialog.winfo_height()) // 2
        dialog.geometry(f"+{x}+{y}")
        self._darken_system_title_bar(dialog)
        dialog.grab_set()
        dialog.wait_window()

    def _insert_contractor(self):
        with sqlite3.connect(DB_PATH) as connection:
            sort_order = connection.execute(
                "SELECT COALESCE(MAX(sort_order), -1) + 1 FROM contractors"
            ).fetchone()[0]
            cursor = connection.execute(
                """
                INSERT INTO contractors (
                    inn, organization_name, director_position,
                    director_full_name, director_basis, email, contract_number,
                    contract_date, contract_subject, legal_address,
                    sort_order, last_lookup_inn, updated_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                ("", "", "", "", "", "", "", "", "", "", sort_order, "", ""),
            )
            return cursor.lastrowid

    def _add_contractor(self):
        contractor_id = self._insert_contractor()
        self._render_contractor_rows()
        if contractor_id is not None:
            self.after_idle(
                lambda: self._focus_contractor_inn(contractor_id)
            )

    def _update_contractor(self, contractor_id, field_name, value):
        allowed_fields = {
            "is_our_organization": "is_our_organization",
            "inn": "inn",
            "organization_name": "organization_name",
            "director_position": "director_position",
            "director_full_name": "director_full_name",
            "director_basis": "director_basis",
            "email": "email",
            "contract_number": "contract_number",
            "contract_date": "contract_date",
            "contract_subject": "contract_subject",
            "legal_address": "legal_address",
            "last_lookup_inn": "last_lookup_inn",
            "updated_at": "updated_at",
        }
        column = allowed_fields.get(field_name)
        if not column:
            return
        with sqlite3.connect(DB_PATH) as connection:
            connection.execute(
                f"UPDATE contractors SET {column} = ? WHERE id = ?",
                (value, contractor_id),
            )

    def _set_contractor_our_organization(self, contractor_id, is_our_org):
        self._update_contractor(
            contractor_id,
            "is_our_organization",
            int(is_our_org),
        )
        self._render_contractor_rows()
        self._refresh_protocol_organizations()

    def _remove_contractor(self, contractor_id):
        with sqlite3.connect(DB_PATH) as connection:
            connection.execute(
                "DELETE FROM contractor_responsible_persons WHERE contractor_id = ?",
                (contractor_id,),
            )
            connection.execute(
                "DELETE FROM contractor_contracts WHERE contractor_id = ?",
                (contractor_id,),
            )
            connection.execute(
                "DELETE FROM contractors WHERE id = ?",
                (contractor_id,),
            )
        self._render_contractor_rows()

    def _add_contractor_responsible_person(self, contractor_id):
        with sqlite3.connect(DB_PATH) as connection:
            sort_order = connection.execute(
                """
                SELECT COALESCE(MAX(sort_order), -1) + 1
                FROM contractor_responsible_persons
                WHERE contractor_id = ?
                """,
                (contractor_id,),
            ).fetchone()[0]
            cursor = connection.execute(
                """
                INSERT INTO contractor_responsible_persons (
                    contractor_id, position, full_name,
                    authority_document, email, sort_order
                ) VALUES (?, '', '', '', '', ?)
                """,
                (contractor_id, sort_order),
            )
            person_id = cursor.lastrowid
        self._render_contractor_responsible_rows(contractor_id)
        if person_id is not None:
            self.after_idle(
                lambda: self._focus_contractor_responsible_person(
                    person_id
                )
            )

    def _update_contractor_responsible_person(
        self,
        person_id,
        field_name,
        value,
    ):
        allowed_fields = {
            "position": "position",
            "full_name": "full_name",
            "authority_document": "authority_document",
            "email": "email",
        }
        column = allowed_fields.get(field_name)
        if not column:
            return
        with sqlite3.connect(DB_PATH) as connection:
            connection.execute(
                f"""
                UPDATE contractor_responsible_persons
                SET {column} = ?
                WHERE id = ?
                """,
                (value, person_id),
            )

    def _remove_contractor_responsible_person(
        self,
        contractor_id,
        person_id,
    ):
        with sqlite3.connect(DB_PATH) as connection:
            connection.execute(
                """
                DELETE FROM contractor_responsible_persons
                WHERE id = ? AND contractor_id = ?
                """,
                (person_id, contractor_id),
            )
        self._render_contractor_responsible_rows(contractor_id)

    def _render_contractor_responsible_rows(
        self,
        contractor_id,
        person_rows=None,
    ):
        self._flush_pending_field_saves()
        responsible_frame = getattr(
            self,
            "_contractor_responsible_frames",
            {},
        ).get(contractor_id)
        if responsible_frame is None or not responsible_frame.winfo_exists():
            return

        contractor_row = responsible_frame.master
        contractor_row.grid_remove()
        if responsible_frame.winfo_manager() == "grid":
            responsible_frame.grid_remove()
        for widget in responsible_frame.winfo_children():
            widget.destroy()

        if person_rows is None:
            with sqlite3.connect(DB_PATH) as connection:
                person_rows = connection.execute(
                    """
                    SELECT id, contractor_id, position, full_name,
                           authority_document, email
                    FROM contractor_responsible_persons
                    WHERE contractor_id = ?
                    ORDER BY sort_order, id
                    """,
                    (contractor_id,),
                ).fetchall()

        column_widths = self._contractor_responsible_column_widths
        if person_rows:
            responsible_frame.grid()
        for person_index, person_row in enumerate(person_rows):
            (
                person_id,
                _contractor_id,
                position,
                full_name,
                authority_document,
                email,
            ) = person_row
            tk.Frame(
                responsible_frame,
                height=1,
                background=COLORS["border"],
            ).grid(
                row=person_index * 2,
                column=0,
                sticky="ew",
                pady=(5, 6),
            )
            person_line = ttk.Frame(
                responsible_frame,
                style="Surface.TFrame",
            )
            person_line.grid(
                row=person_index * 2 + 1,
                column=0,
                sticky="ew",
                pady=(0, 5),
            )
            for column, width in enumerate(column_widths):
                person_line.grid_columnconfigure(
                    column,
                    minsize=width,
                    weight=1,
                )

            position_entry = ttk.Entry(
                person_line,
                style="Dark.TEntry",
                width=max(12, column_widths[0] // 9),
            )
            position_entry.grid(
                row=0,
                column=0,
                sticky="ew",
                padx=(0, 4),
            )
            position_entry.insert(0, position)

            name_entry = ttk.Entry(
                person_line,
                style="Dark.TEntry",
                width=max(12, column_widths[1] // 9),
            )
            name_entry.grid(
                row=0,
                column=1,
                sticky="ew",
                padx=(0, 4),
            )
            name_entry.insert(0, full_name)
            setattr(
                self,
                f"_contractor_responsible_name_entry_{person_id}",
                name_entry,
            )

            basis_cell = ttk.Frame(
                person_line,
                style="Surface.TFrame",
            )
            basis_cell.grid(
                row=0,
                column=2,
                sticky="ew",
                padx=(0, 4),
            )
            document_entry = ttk.Entry(
                basis_cell,
                style="Dark.TEntry",
                width=max(8, column_widths[2] // 9 - 8),
            )
            document_entry.pack(side="left", fill="x", expand=True)
            document_entry.insert(0, authority_document)
            tk.Button(
                basis_cell,
                text="×",
                command=lambda cid=contractor_id, pid=person_id:
                self._remove_contractor_responsible_person(cid, pid),
                background=COLORS["surface_alt"],
                foreground="#FCA5A5",
                activebackground=COLORS["border"],
                activeforeground="#FECACA",
                borderwidth=0,
                relief="flat",
                font=("Segoe UI", 9),
                padx=3,
                pady=5,
                cursor="hand2",
            ).pack(side="right", padx=(4, 0))

            email_entry = ttk.Entry(
                person_line,
                style="Dark.TEntry",
                width=max(12, column_widths[3] // 9),
            )
            email_entry.grid(
                row=0,
                column=3,
                sticky="ew",
                padx=(0, 4),
            )
            email_entry.insert(0, email)

            for field_name, entry in (
                ("position", position_entry),
                ("full_name", name_entry),
                ("authority_document", document_entry),
                ("email", email_entry),
            ):
                def save_responsible_person(
                    _event=None,
                    current_field=field_name,
                    widget=entry,
                    pid=person_id,
                ):
                    value = self._get_widget_value(widget)
                    if current_field == "email":
                        widget.configure(
                            foreground=(
                                COLORS["text"]
                                if self._validate_email(value)
                                else "#FCA5A5"
                            )
                        )
                    self._update_contractor_responsible_person(
                        pid,
                        current_field,
                        value,
                    )

                entry.bind(
                    "<KeyRelease>",
                    lambda _event, widget=entry, save=save_responsible_person:
                    self._schedule_field_save(widget, save),
                )
                entry.bind(
                    "<FocusOut>",
                    lambda _event, widget=entry, save=save_responsible_person:
                    self._flush_field_save(widget, save),
                    add="+",
                )
                self._bind_paste(
                    entry,
                    lambda widget, save=save_responsible_person:
                    save(widget=widget),
                )
        contractor_row.grid()

    def _render_contractor_contract_rows(
        self,
        contractor_id,
        contract_rows=None,
    ):
        self._flush_pending_field_saves()
        contract_frame = getattr(
            self,
            "_contractor_contract_frames",
            {},
        ).get(contractor_id)
        if contract_frame is None or not contract_frame.winfo_exists():
            return

        contractor_row = contract_frame.master
        contractor_row.grid_remove()
        if contract_frame.winfo_manager() == "grid":
            contract_frame.grid_remove()
        for widget in contract_frame.winfo_children():
            widget.destroy()

        if contract_rows is None:
            with sqlite3.connect(DB_PATH) as connection:
                contract_rows = connection.execute(
                    """
                    SELECT id, contractor_id, contract_number,
                           contract_date, contract_subject
                    FROM contractor_contracts
                    WHERE contractor_id = ?
                    ORDER BY sort_order, id
                    """,
                    (contractor_id,),
                ).fetchall()

        column_widths = self._contractor_contract_column_widths
        if contract_rows:
            contract_frame.grid()
        for contract_index, contract_row_data in enumerate(contract_rows):
            (
                contract_id,
                _contractor_id,
                contract_number,
                contract_date,
                contract_subject,
            ) = contract_row_data
            tk.Frame(
                contract_frame,
                height=1,
                background=COLORS["border"],
            ).grid(
                row=contract_index * 2,
                column=0,
                sticky="ew",
                pady=(5, 6),
            )
            contract_line = ttk.Frame(
                contract_frame,
                style="Surface.TFrame",
            )
            contract_line.grid(
                row=contract_index * 2 + 1,
                column=0,
                sticky="ew",
                pady=(0, 5),
            )
            for column, width in enumerate(column_widths):
                contract_line.grid_columnconfigure(
                    column,
                    minsize=width,
                    weight=1,
                )

            number_cell = ttk.Frame(
                contract_line,
                style="Surface.TFrame",
            )
            number_cell.grid(
                row=0,
                column=0,
                sticky="ew",
                padx=(0, 4),
            )
            number_entry = ttk.Entry(
                number_cell,
                style="Dark.TEntry",
                width=max(8, column_widths[0] // 9 - 8),
            )
            number_entry.pack(side="left", fill="x", expand=True)
            number_entry.insert(0, contract_number)
            setattr(
                self,
                f"_contractor_contract_number_entry_{contract_id}",
                number_entry,
            )
            tk.Button(
                number_cell,
                text="×",
                command=lambda cid=contractor_id, contract_id=contract_id:
                self._remove_contractor_contract(cid, contract_id),
                background=COLORS["surface_alt"],
                foreground="#FCA5A5",
                activebackground=COLORS["border"],
                activeforeground="#FECACA",
                borderwidth=0,
                relief="flat",
                font=("Segoe UI", 9),
                padx=3,
                pady=5,
                cursor="hand2",
            ).pack(side="right", padx=(4, 0))

            date_field = ttk.Frame(contract_line, style="Surface.TFrame")
            date_field.grid(
                row=0,
                column=1,
                sticky="ew",
                padx=(0, 4),
            )
            date_entry = ttk.Entry(
                date_field,
                style="Dark.TEntry",
                width=max(8, column_widths[1] // 9),
            )
            date_entry.pack(side="left", fill="x", expand=True)
            self._bind_date_picker(date_entry)
            self._prepare_contract_date_entry(date_entry, contract_date)
            subject_entry = ttk.Entry(
                contract_line,
                style="Dark.TEntry",
                width=max(8, column_widths[2] // 9),
            )
            subject_entry.grid(
                row=0,
                column=2,
                sticky="ew",
                padx=(0, 4),
            )
            subject_entry.insert(0, contract_subject)

            for field_name, entry in (
                ("contract_number", number_entry),
                ("contract_date", date_entry),
                ("contract_subject", subject_entry),
            ):
                def save_contractor_contract(
                    _event=None,
                    current_field=field_name,
                    widget=entry,
                    current_id=contract_id,
                ):
                    raw_value = self._get_widget_value(widget)
                    is_date_placeholder = (
                        current_field == "contract_date"
                        and raw_value == CONTRACT_DATE_PLACEHOLDER
                    )
                    value = "" if is_date_placeholder else raw_value
                    if current_field == "contract_date":
                        widget.configure(
                            foreground=(
                                COLORS["muted"]
                                if is_date_placeholder
                                else (
                                    COLORS["text"]
                                    if self._validate_contract_date(value)
                                    else "#FCA5A5"
                                )
                            )
                        )
                    if current_field == "contract_number":
                        self._expand_contract_number_column(value)
                    self._update_contractor_contract(
                        current_id,
                        current_field,
                        value,
                    )

                entry.bind(
                    "<KeyRelease>",
                    lambda _event, widget=entry, save=save_contractor_contract:
                    self._schedule_field_save(widget, save),
                )
                entry.bind(
                    "<FocusOut>",
                    lambda _event, widget=entry, save=save_contractor_contract:
                    self._flush_field_save(widget, save),
                    add="+",
                )
                self._bind_paste(
                    entry,
                    lambda widget, save=save_contractor_contract:
                    save(widget=widget),
                )
        contractor_row.grid()

    def _focus_contractor_responsible_person(self, person_id):
        widget = getattr(
            self,
            f"_contractor_responsible_name_entry_{person_id}",
            None,
        )
        if widget and widget.winfo_exists():
            widget.focus_set()

    @staticmethod
    def _contractor_sort_key(row):
        name = row[2].strip().casefold()
        return (
            tuple(
                (ord("е"), 1) if character == "ё"
                else (ord(character), 0)
                for character in name
            ),
            row[0],
        )

    @staticmethod
    def _normalize_contractor_leadership(
        organization_name,
        director_position,
        director_full_name,
        director_basis,
    ):
        individual_entrepreneur = re.match(
            r"\s*ИП(?:\s+|$)",
            organization_name,
            flags=re.IGNORECASE,
        )
        if individual_entrepreneur:
            director_position = "Индивидуальный предприниматель"
            director_full_name = organization_name[
                individual_entrepreneur.end():
            ].strip()
            director_basis = "Лист записи ЕГРИП"
        elif "директор" in director_position.casefold():
            director_basis = "Устав"
        return director_position, director_full_name, director_basis

    def _apply_contractor_leadership_rules(self, contractor_id, entries):
        fields = (
            "organization_name",
            "director_position",
            "director_full_name",
            "director_basis",
        )
        values = {
            field_name: self._get_widget_value(entries[field_name])
            for field_name in fields
        }
        normalized = self._normalize_contractor_leadership(
            values["organization_name"],
            values["director_position"],
            values["director_full_name"],
            values["director_basis"],
        )
        for field_name, value in zip(fields[1:], normalized):
            entry = entries[field_name]
            if self._get_widget_value(entry) == value:
                continue
            entry.delete(0, tk.END)
            entry.insert(0, value)
            self._update_contractor(contractor_id, field_name, value)

    def _focus_contractor_contract(self, contract_id):
        widget = getattr(
            self,
            f"_contractor_contract_number_entry_{contract_id}",
            None,
        )
        if widget and widget.winfo_exists():
            widget.focus_set()

    def _focus_contractor_inn(self, contractor_id):
        widget = getattr(
            self,
            f"_contractor_inn_entry_{contractor_id}",
            None,
        )
        if widget and widget.winfo_exists():
            widget.focus_set()

    @staticmethod
    def _validate_contractor_inn_input(value):
        return len(value) <= 12 and all("0" <= digit <= "9" for digit in value)

    def _prepare_contract_date_entry(self, entry, value):
        if value:
            entry.insert(0, value)
        else:
            entry.insert(0, CONTRACT_DATE_PLACEHOLDER)
            entry.configure(foreground=COLORS["muted"])
        entry.bind(
            "<FocusIn>",
            self._clear_contract_date_placeholder,
            add="+",
        )
        entry.bind(
            "<FocusOut>",
            self._restore_contract_date_placeholder,
            add="+",
        )

    @staticmethod
    def _clear_contract_date_placeholder(event):
        entry = event.widget
        if entry.get() == CONTRACT_DATE_PLACEHOLDER:
            entry.delete(0, "end")
            entry.configure(foreground=COLORS["text"])

    @staticmethod
    def _restore_contract_date_placeholder(event):
        entry = event.widget
        if not entry.get():
            entry.insert(0, CONTRACT_DATE_PLACEHOLDER)
            entry.configure(foreground=COLORS["muted"])

    @staticmethod
    def _validate_contract_date(value):
        if not value:
            return True
        if not re.fullmatch(r"\d{2}[./]\d{2}[./]\d{4}", value):
            return False
        date_format = "%d/%m/%Y" if "/" in value else "%d.%m.%Y"
        try:
            datetime.strptime(value, date_format)
            return True
        except ValueError:
            return False

    @staticmethod
    def _validate_email(value):
        if not value:
            return True
        return re.fullmatch(r"[^@\s]+@[^@\s]+\.[^@\s]+", value) is not None

    def _show_contractor_refresh_tooltip(self, button, status):
        tooltip = getattr(self, "_contractor_refresh_tooltip", None)
        if tooltip:
            tooltip.destroy()
        tooltip = tk.Toplevel(button)
        tooltip.wm_overrideredirect(True)
        tooltip.configure(background=COLORS["border"])
        label = tk.Label(
            tooltip,
            text=status,
            background=COLORS["border"],
            foreground=COLORS["text"],
            font=("Segoe UI", 9),
            padx=10,
            pady=7,
        )
        label.pack()
        x = button.winfo_rootx()
        button_y = button.winfo_rooty()
        y = button_y + button.winfo_height()
        _position_tooltip(
            tooltip,
            x,
            y,
            anchor_y=button_y,
        )
        self._contractor_refresh_tooltip = tooltip

    def _hide_contractor_refresh_tooltip(self):
        tooltip = getattr(self, "_contractor_refresh_tooltip", None)
        if tooltip:
            tooltip.destroy()
            self._contractor_refresh_tooltip = None

    def _show_contractors_refresh_tooltip(self):
        with sqlite3.connect(DB_PATH) as connection:
            timestamps = connection.execute(
                """
                SELECT DISTINCT updated_at
                FROM contractors
                WHERE updated_at <> ''
                ORDER BY updated_at DESC
                """
            ).fetchall()
        status = (
            f"Последнее обновление: {timestamps[0][0]}"
            if timestamps
            else "Последнее обновление: не выполнялось"
        )
        self._show_contractor_refresh_tooltip(
            self.contractors_refresh_button,
            status,
        )

    def _refresh_all_contractors(self):
        try:
            api_key = self._load_api_key()
        except (OSError, UnicodeDecodeError) as exception:
            messagebox.showerror(
                "Не удалось прочитать ключ Dadata",
                str(exception),
                parent=self,
            )
            return
        if not api_key:
            messagebox.showwarning(
                "Отсутствует API Dadata",
                "API Dadata не настроен. Реквизиты подрядчиков можно заполнить вручную.",
                parent=self,
                warning_key="bulk-contractors",
            )
            return

        with sqlite3.connect(DB_PATH) as connection:
            contractors = connection.execute(
                "SELECT id, inn FROM contractors ORDER BY sort_order, id"
            ).fetchall()
        if not contractors:
            messagebox.showinfo(
                "Обновление подрядчиков",
                "Список подрядчиков пуст.",
                parent=self,
            )
            return

        started = 0
        for contractor_id, inn in contractors:
            if _is_valid_inn(inn.strip()):
                if self._lookup_contractor(contractor_id, force=True):
                    started += 1

        if started:
            messagebox.showinfo(
                "Обновление подрядчиков",
                f"Запущено обновление данных подрядчиков: {started}.",
                parent=self,
            )

    def _lookup_contractor(
        self,
        contractor_id,
        force=False,
        show_warning=True,
    ):
        if self._closing:
            return False
        with sqlite3.connect(DB_PATH) as connection:
            contractor = connection.execute(
                """
                SELECT inn, last_lookup_inn, director_basis
                FROM contractors
                WHERE id = ?
                """,
                (contractor_id,),
            ).fetchone()
        if not contractor:
            return False

        inn, last_lookup_inn, _current_director_basis = contractor
        inn = inn.strip()
        if not inn:
            return False
        lookup_key = (contractor_id, inn)
        if force:
            self._contractor_warning_lookup_keys.discard(lookup_key)
            self._dismissed_warning_keys.discard(
                (
                    "warning",
                    "Отсутствует API Dadata",
                    (
                        "API Dadata не настроен. Реквизиты подрядчика "
                        "можно заполнить вручную."
                    ),
                    lookup_key,
                )
            )
        if not _is_valid_inn(inn):
            if (
                not show_warning
                or lookup_key in self._contractor_warning_lookup_keys
            ):
                return False
            self._contractor_warning_lookup_keys.add(lookup_key)
            messagebox.showwarning(
                "Проверка ИНН",
                "Введите корректный ИНН подрядчика из 10 или 12 цифр.",
                parent=self,
            )
            return False
        if not force and last_lookup_inn == inn:
            return False
        if lookup_key in self._contractor_lookup_in_progress:
            return False

        try:
            api_key = self._load_api_key()
        except (OSError, UnicodeDecodeError) as exception:
            messagebox.showerror(
                "Не удалось прочитать ключ Dadata",
                str(exception),
                parent=self,
            )
            return False
        if not api_key:
            if (
                not show_warning
                or lookup_key in self._contractor_warning_lookup_keys
            ):
                return False
            self._contractor_warning_lookup_keys.add(lookup_key)
            messagebox.showwarning(
                "Отсутствует API Dadata",
                "API Dadata не настроен. Реквизиты подрядчика можно заполнить вручную.",
                parent=self,
                warning_key=lookup_key,
            )
            return False

        self._contractor_warning_lookup_keys.discard(lookup_key)
        payload = json.dumps({"query": inn}).encode("utf-8")
        api_request = request.Request(
            "https://suggestions.dadata.ru/suggestions/api/4_1/rs/findById/party",
            data=payload,
            headers={
                "Authorization": f"Token {api_key}",
                "Content-Type": "application/json",
                "Accept": "application/json",
            },
            method="POST",
        )
        entries = self._contractor_field_entries.get(contractor_id, {})
        initial_values = {
            field_name: self._get_widget_value(entry)
            for field_name, entry in entries.items()
        }
        self._contractor_lookup_in_progress.add(lookup_key)
        self._run_in_background(
            lambda: _fetch_dadata_response(api_request),
            lambda result: self._on_contractor_lookup_complete(
                contractor_id,
                inn,
                initial_values,
                result,
            ),
        )
        return True

    def _on_contractor_lookup_complete(
        self,
        contractor_id,
        inn,
        initial_values,
        response,
    ):
        self._contractor_lookup_in_progress.discard((contractor_id, inn))
        entries = self._contractor_field_entries.get(contractor_id, {})
        inn_entry = entries.get("inn")
        if (
            inn_entry
            and inn_entry.winfo_exists()
            and self._get_widget_value(inn_entry).strip() != inn
        ):
            return

        with sqlite3.connect(DB_PATH) as connection:
            contractor = connection.execute(
                """
                SELECT inn, director_basis
                FROM contractors
                WHERE id = ?
                """,
                (contractor_id,),
            ).fetchone()
        if not contractor or contractor[0].strip() != inn:
            return

        status, result = response
        if status == "http_error":
            messagebox.showerror(
                "Ошибка Dadata",
                result,
                parent=self,
            )
            return
        if status == "request_error":
            messagebox.showerror(
                "Не удалось обновить данные подрядчика",
                result,
                parent=self,
            )
            return

        suggestions = result.get("suggestions", [])
        if not suggestions:
            messagebox.showwarning(
                "Организация не найдена",
                "Dadata не вернула организацию с указанным ИНН.",
                parent=self,
            )
            return

        data = suggestions[0].get("data") or {}
        name_data = data.get("name") or {}
        address_data = data.get("address") or {}
        management_data = data.get("management") or {}

        values = {
            "organization_name": (
                name_data.get("short_with_opf")
                or name_data.get("full_with_opf")
                or ""
            ),
            "director_position": management_data.get("post") or "",
            "director_full_name": management_data.get("name") or "",
            "legal_address": (
                address_data.get("unrestricted_value")
                or address_data.get("value")
                or ""
            ),
            "last_lookup_inn": inn,
            "updated_at": datetime.now().astimezone().strftime(
                "%d.%m.%Y %H:%M"
            ),
        }
        (
            values["director_position"],
            values["director_full_name"],
            values["director_basis"],
        ) = self._normalize_contractor_leadership(
            values["organization_name"],
            values["director_position"],
            values["director_full_name"],
            management_data.get("basis") or contractor[1],
        )
        updated_fields = {}
        visible_fields = {}
        for field_name, value in values.items():
            entry = entries.get(field_name)
            if entry:
                if self._get_widget_value(entry) != initial_values[field_name]:
                    continue
                visible_fields[field_name] = (entry, value)
            updated_fields[field_name] = value

        with sqlite3.connect(DB_PATH) as connection:
            for column, value in updated_fields.items():
                connection.execute(
                    f"UPDATE contractors SET {column} = ? WHERE id = ?",
                    (value, contractor_id),
                )

        for field_name, (entry, value) in visible_fields.items():
            self._cancel_field_save(entry)
            entry.delete(0, tk.END)
            entry.insert(0, value)

    def _add_contractor_contract(self, contractor_id):
        with sqlite3.connect(DB_PATH) as connection:
            sort_order = connection.execute(
                """
                SELECT COALESCE(MAX(sort_order), -1) + 1
                FROM contractor_contracts
                WHERE contractor_id = ?
                """,
                (contractor_id,),
            ).fetchone()[0]
            cursor = connection.execute(
                """
                INSERT INTO contractor_contracts (
                    contractor_id, contract_number, contract_date,
                    contract_subject, sort_order
                ) VALUES (?, '', '', '', ?)
                """,
                (contractor_id, sort_order),
            )
            contract_id = cursor.lastrowid
        self._render_contractor_contract_rows(contractor_id)
        if contract_id is not None:
            self.after_idle(
                lambda: self._focus_contractor_contract(contract_id)
            )

    def _update_contractor_contract(
        self,
        contract_id,
        field_name,
        value,
    ):
        allowed_fields = {
            "contract_number": "contract_number",
            "contract_date": "contract_date",
            "contract_subject": "contract_subject",
        }
        column = allowed_fields.get(field_name)
        if not column:
            return
        with sqlite3.connect(DB_PATH) as connection:
            connection.execute(
                f"""
                UPDATE contractor_contracts
                SET {column} = ?
                WHERE id = ?
                """,
                (value, contract_id),
            )

    def _remove_contractor_contract(self, contractor_id, contract_id):
        with sqlite3.connect(DB_PATH) as connection:
            connection.execute(
                """
                DELETE FROM contractor_contracts
                WHERE id = ? AND contractor_id = ?
                """,
                (contract_id, contractor_id),
            )
        self._render_contractor_contract_rows(contractor_id)

    def _render_contractor_rows(self):
        self._flush_pending_field_saves()
        for widget in self.contractors_rows.winfo_children():
            widget.destroy()
        for widget in self.contractors_header_canvas.winfo_children():
            widget.destroy()
        for item in self.contractors_header_canvas.find_all():
            self.contractors_header_canvas.delete(item)
        self.contractors_header_canvas.configure(
            height=0,
            scrollregion=(0, 0, 0, 0),
        )
        self._contractor_responsible_frames = {}
        self._contractor_contract_frames = {}
        self._contractor_field_entries = {}

        with sqlite3.connect(DB_PATH) as connection:
            rows = connection.execute(
                """
                SELECT id, inn, organization_name, director_position,
                       director_full_name, director_basis, email, contract_number,
                       contract_date, contract_subject, legal_address,
                       last_lookup_inn, updated_at, is_our_organization
                FROM contractors
                ORDER BY id
                """
            ).fetchall()
            responsible_person_rows = connection.execute(
                """
                SELECT id, contractor_id, position, full_name,
                       authority_document, email
                FROM contractor_responsible_persons
                ORDER BY contractor_id, sort_order, id
                """
            ).fetchall()
            contract_rows = connection.execute(
                """
                SELECT id, contractor_id, contract_number, contract_date,
                       contract_subject
                FROM contractor_contracts
                ORDER BY contractor_id, sort_order, id
                """
            ).fetchall()

        rows.sort(key=self._contractor_sort_key)
        leadership_updates = []
        for index, row in enumerate(rows):
            position, full_name, basis = self._normalize_contractor_leadership(
                row[2],
                row[3],
                row[4],
                row[5],
            )
            if (position, full_name, basis) == row[3:6]:
                continue
            rows[index] = row[:3] + (position, full_name, basis) + row[6:]
            leadership_updates.append((position, full_name, basis, row[0]))
        if leadership_updates:
            with sqlite3.connect(DB_PATH) as connection:
                connection.executemany(
                    """
                    UPDATE contractors
                    SET director_position = ?, director_full_name = ?,
                        director_basis = ?
                    WHERE id = ?
                    """,
                    leadership_updates,
                )
        responsible_people = {}
        for person_row in responsible_person_rows:
            responsible_people.setdefault(person_row[1], []).append(
                person_row
            )
        contracts_by_contractor = {}
        for contract_row in contract_rows:
            contracts_by_contractor.setdefault(contract_row[1], []).append(
                contract_row
            )

        if not rows:
            empty = ttk.Frame(self.contractors_rows, style="Surface.TFrame")
            empty.grid(row=0, column=0, sticky="ew")
            ttk.Label(
                empty,
                text="Список подрядчиков пуст",
                style="EmptyTitle.TLabel",
            ).pack(pady=(36, 8))
            ttk.Label(
                empty,
                text="Нажмите «Добавить», чтобы создать организацию-подрядчика.",
                style="EmptyText.TLabel",
            ).pack()
            return

        headers = [
            ("?", 40),
            ("ИНН", 140),
            ("Наименование организации", 260),
            ("Должность", 180),
            ("ФИО", 220),
            ("Основание", 220),
            ("Email", 180),
            ("Номер договора", 150),
            ("Дата договора", 130),
            ("Предмет договора (кратко)", 220),
            ("Юридический адрес", 260),
        ]
        contract_number_values = [row[7] for row in rows]
        contract_number_values.extend(
            contract_row[2] for contract_row in contract_rows
        )
        contract_number_font = tkfont.Font(self, font=("Segoe UI", 10))
        headers[7] = (
            headers[7][0],
            max(
                headers[7][1],
                max(
                    (
                        contract_number_font.measure(value) + 56
                        for value in contract_number_values
                    ),
                    default=headers[7][1],
                ),
            ),
        )
        self._contractor_responsible_column_widths = tuple(
            width for _header, width in headers[3:7]
        )
        self._contractor_contract_column_widths = tuple(
            width for _header, width in headers[7:10]
        )
        header_row = ttk.Frame(
            self.contractors_header_canvas,
            style="Surface.TFrame",
        )
        self.contractors_header_row = header_row
        self.contractors_header_canvas.create_window(
            (0, 0),
            window=header_row,
            anchor="nw",
        )
        self.contractors_header_canvas.configure(height=40)
        for column, (text, width) in enumerate(headers):
            header_row.grid_columnconfigure(column, minsize=width)
            if column == 0:
                FieldHint(
                    header_row,
                    text=text,
                    hint="Наша организация",
                    width=1,
                    background=COLORS["surface_alt"],
                    foreground=COLORS["text"],
                    font=("Segoe UI", 9, "bold"),
                    padx=8,
                    pady=7,
                    anchor="center",
                    cursor="question_arrow",
                ).grid(row=0, column=column, sticky="ew", padx=(0, 4))
            else:
                tk.Label(
                    header_row,
                    text=text,
                    width=1,
                    background=COLORS["surface_alt"],
                    foreground=COLORS["text"],
                    font=("Segoe UI", 9, "bold"),
                    padx=8,
                    pady=7,
                    anchor="w",
                    wraplength=width - 16,
                    justify="left",
                ).grid(row=0, column=column, sticky="ew", padx=(0, 4))
        header_row.grid_columnconfigure(len(headers), minsize=80)

        for row_index, row in enumerate(rows, start=1):
            (
                contractor_id,
                inn,
                organization_name,
                director_position,
                director_full_name,
                director_basis,
                email,
                contract_number,
                contract_date,
                contract_subject,
                legal_address,
                last_lookup_inn,
                updated_at,
                is_our_organization,
            ) = row

            contractor_row = ttk.Frame(
                self.contractors_rows,
                style="Surface.TFrame",
            )
            contractor_row.grid(
                row=row_index,
                column=0,
                sticky="ew",
                pady=(0, 8),
            )
            for column, (_header, width) in enumerate(headers):
                contractor_row.grid_columnconfigure(
                    column,
                    minsize=width,
                )

            our_organization_var = tk.BooleanVar(
                value=bool(is_our_organization),
            )
            tk.Checkbutton(
                contractor_row,
                variable=our_organization_var,
                command=lambda cid=contractor_id, value=our_organization_var:
                self._set_contractor_our_organization(
                    cid,
                    value.get(),
                ),
                background=COLORS["surface"],
                foreground=COLORS["text"],
                activebackground=COLORS["surface"],
                activeforeground=COLORS["text"],
                selectcolor=COLORS["surface_alt"],
                cursor="hand2",
            ).grid(row=0, column=0, sticky="w", padx=4)

            values = (
                inn,
                organization_name,
                director_position,
                director_full_name,
                director_basis,
                email,
                contract_number,
                contract_date,
                contract_subject,
                legal_address,
            )
            fields = (
                "inn",
                "organization_name",
                "director_position",
                "director_full_name",
                "director_basis",
                "email",
                "contract_number",
                "contract_date",
                "contract_subject",
                "legal_address",
            )
            entry_columns = tuple(range(1, len(fields) + 1))
            entries = {}

            for (field_name, value), column in zip(
                zip(fields, values),
                entry_columns,
            ):
                if is_our_organization and field_name in {
                    "contract_number",
                    "contract_date",
                    "contract_subject",
                }:
                    continue
                width = headers[column][1]
                if field_name in ("director_position", "contract_number"):
                    input_cell = ttk.Frame(
                        contractor_row,
                        style="Surface.TFrame",
                    )
                    input_cell.grid(
                        row=0,
                        column=column,
                        sticky="ew",
                        padx=(0, 4),
                    )
                    entry = ttk.Entry(
                        input_cell,
                        style="Dark.TEntry",
                        width=max(8, width // 9 - 4),
                    )
                    entry.pack(side="left", fill="x", expand=True)
                    if field_name == "director_position":
                        add_command = (
                            lambda cid=contractor_id:
                            self._add_contractor_responsible_person(cid)
                        )
                    else:
                        add_command = (
                            lambda cid=contractor_id:
                            self._add_contractor_contract(cid)
                        )
                    tk.Button(
                        input_cell,
                        text="+",
                        command=add_command,
                        background=COLORS["surface_alt"],
                        foreground=COLORS["text"],
                        activebackground=COLORS["border"],
                        activeforeground=COLORS["text"],
                        borderwidth=0,
                        relief="flat",
                        font=("Segoe UI", 10, "bold"),
                        padx=4,
                        pady=4,
                        cursor="hand2",
                    ).pack(side="right", padx=(4, 0))
                elif field_name == "contract_date":
                    input_cell = ttk.Frame(
                        contractor_row,
                        style="Surface.TFrame",
                    )
                    input_cell.grid(
                        row=0,
                        column=column,
                        sticky="ew",
                        padx=(0, 4),
                    )
                    entry = ttk.Entry(
                        input_cell,
                        style="Dark.TEntry",
                        width=max(8, width // 9),
                    )
                    entry.pack(side="left", fill="x", expand=True)
                    self._bind_date_picker(entry)
                else:
                    entry = ttk.Entry(
                        contractor_row,
                        style="Dark.TEntry",
                        width=max(12, width // 9),
                    )
                    entry.grid(
                        row=0,
                        column=column,
                        sticky="ew",
                        padx=(0, 4),
                    )
                if field_name == "inn":
                    entry.configure(
                        validate="key",
                        validatecommand=(
                            self.register(
                                self._validate_contractor_inn_input
                            ),
                            "%P",
                        ),
                    )
                    setattr(
                        self,
                        f"_contractor_inn_entry_{contractor_id}",
                        entry,
                    )

                if field_name == "contract_date":
                    self._prepare_contract_date_entry(entry, value)
                else:
                    entry.insert(0, value)
                entries[field_name] = entry

            responsible_frame = ttk.Frame(
                contractor_row,
                style="Surface.TFrame",
            )
            responsible_frame.grid(
                row=1,
                column=3,
                columnspan=4,
                sticky="ew",
            )
            responsible_frame.grid_columnconfigure(0, weight=1)
            self._contractor_responsible_frames[contractor_id] = (
                responsible_frame
            )
            self._render_contractor_responsible_rows(
                contractor_id,
                responsible_people.get(contractor_id, []),
            )
            if not is_our_organization:
                contract_frame = ttk.Frame(
                    contractor_row,
                    style="Surface.TFrame",
                )
                contract_frame.grid(
                    row=1,
                    column=7,
                    columnspan=3,
                    sticky="ew",
                )
                contract_frame.grid_columnconfigure(0, weight=1)
                self._contractor_contract_frames[contractor_id] = (
                    contract_frame
                )
                self._render_contractor_contract_rows(
                    contractor_id,
                    contracts_by_contractor.get(contractor_id, []),
                )

            remove = tk.Button(
                contractor_row,
                text="Удалить",
                command=lambda cid=contractor_id: self._remove_contractor(cid),
                background=COLORS["surface_alt"],
                foreground="#FCA5A5",
                activebackground=COLORS["border"],
                activeforeground="#FECACA",
                borderwidth=0,
                relief="flat",
                font=("Segoe UI", 9),
                padx=8,
                pady=5,
                cursor="hand2",
            )
            remove.grid(row=0, column=11)
            contractor_row.grid_columnconfigure(11, minsize=80)

            field_entries = entries
            self._contractor_field_entries[contractor_id] = field_entries
            for field_name, entry in entries.items():
                def save_contractor(
                    _event=None,
                    current_field=field_name,
                    widget=entry,
                    cid=contractor_id,
                    contractor_entries=field_entries,
                ):
                    raw_value = self._get_widget_value(widget)
                    is_date_placeholder = (
                        current_field == "contract_date"
                        and raw_value == CONTRACT_DATE_PLACEHOLDER
                    )
                    value = "" if is_date_placeholder else raw_value
                    if current_field == "inn":
                        if value and not _is_valid_inn(value):
                            widget.configure(foreground="#FCA5A5")
                        else:
                            widget.configure(foreground=COLORS["text"])
                        self._update_contractor(cid, current_field, value)
                        if _is_valid_inn(value):
                            self._lookup_contractor(
                                cid,
                                show_warning=False,
                            )
                        return
                    if current_field == "email":
                        if value and not self._validate_email(value):
                            widget.configure(foreground="#FCA5A5")
                        else:
                            widget.configure(foreground=COLORS["text"])
                    if current_field == "contract_number":
                        self._expand_contract_number_column(value)
                    if current_field == "contract_date":
                        if is_date_placeholder:
                            widget.configure(foreground=COLORS["muted"])
                        elif value and not self._validate_contract_date(value):
                            widget.configure(foreground="#FCA5A5")
                        else:
                            widget.configure(foreground=COLORS["text"])
                    self._update_contractor(cid, current_field, value)
                    if current_field in {
                        "organization_name",
                        "director_position",
                        "director_full_name",
                        "director_basis",
                    }:
                        self._apply_contractor_leadership_rules(
                            cid,
                            contractor_entries,
                        )

                entry.bind(
                    "<KeyRelease>",
                    lambda _event, widget=entry, save=save_contractor:
                    self._schedule_field_save(widget, save),
                )
                entry.bind(
                    "<FocusOut>",
                    lambda _event, widget=entry, save=save_contractor:
                    self._flush_field_save(widget, save),
                    add="+",
                )
                self._bind_paste(
                    entry,
                    lambda widget, save=save_contractor:
                    save(widget=widget),
                )

    def _show_tab(self, tab_name):
        if tab_name == "object":
            self.contractors_page.grid_remove()
            self.object_page.grid(row=0, column=0, sticky="nsew")
            self.object_tab_label.configure(foreground=COLORS["accent"])
            self.object_tab_underline.configure(background=COLORS["accent"])
            self.contractors_tab_label.configure(foreground=COLORS["muted"])
            self.contractors_tab_underline.configure(background=COLORS["window"])
        else:
            self.object_page.grid_remove()
            self.contractors_page.grid(row=0, column=0, sticky="nsew")
            self.contractors_tab_label.configure(foreground=COLORS["accent"])
            self.contractors_tab_underline.configure(background=COLORS["accent"])
            self.object_tab_label.configure(foreground=COLORS["muted"])
            self.object_tab_underline.configure(background=COLORS["window"])


if __name__ == "__main__":
    app = FieldNoteApp()
    app.mainloop()
