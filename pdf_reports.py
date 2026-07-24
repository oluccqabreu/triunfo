from __future__ import annotations

from datetime import date, datetime, time
from decimal import Decimal
from html import escape
from pathlib import Path
from typing import Any, Iterable

from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_RIGHT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.platypus import (
    HRFlowable,
    Image,
    KeepTogether,
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)


BRANDS = {
    "machado": {
        "name": "FUNERÁRIA MACHADO",
        "subtitle": "Relatório de Atendimento",
        "primary": colors.HexColor("#082A57"),
        "accent": colors.HexColor("#B99A67"),
        "soft": colors.HexColor("#F8F6F2"),
        "line": colors.HexColor("#D9DEE5"),
        "logo": "machado_pdf_logo.png",
        "prefix": "FM",
    },
    "caminhos": {
        "name": "CAMINHOS DE LUZ",
        "subtitle": "Relatório de Atendimento",
        "primary": colors.HexColor("#725B49"),
        "accent": colors.HexColor("#C8A985"),
        "soft": colors.HexColor("#FAF6F1"),
        "line": colors.HexColor("#E1D5C9"),
        "logo": "caminhos_pdf_logo.png",
        "prefix": "CL",
    },
}


def _get(row: Any, key: str, default: Any = "") -> Any:
    try:
        value = row[key]
    except Exception:
        try:
            value = row.get(key, default)
        except Exception:
            value = default
    return default if value is None else value


def _text(value: Any, default: str = "-") -> str:
    if value is None:
        return default
    value = str(value).strip()
    return value or default


def _safe(value: Any, default: str = "-") -> str:
    return escape(_text(value, default))


def _fmt_date(value: Any) -> str:
    if not value:
        return "-"
    if isinstance(value, (date, datetime)):
        return value.strftime("%d/%m/%Y")
    raw = str(value).strip()
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%Y-%m-%d %H:%M:%S"):
        try:
            return datetime.strptime(raw[:19], fmt).strftime("%d/%m/%Y")
        except Exception:
            pass
    return raw


def _fmt_time(value: Any) -> str:
    if not value:
        return "-"
    if isinstance(value, (time, datetime)):
        return value.strftime("%H:%M")
    raw = str(value).strip()
    if len(raw) >= 5 and raw[2] == ":":
        return raw[:5]
    return raw


def _money(value: Any) -> str:
    try:
        number = Decimal(str(value or 0))
    except Exception:
        number = Decimal("0")
    text = f"{number:,.2f}".replace(",", "_").replace(".", ",").replace("_", ".")
    return f"R$ {text}"


def _sum_payments(payments: Iterable[Any]) -> Decimal:
    total = Decimal("0")
    for payment in payments:
        try:
            total += Decimal(str(_get(payment, "amount", 0) or 0))
        except Exception:
            pass
    return total


def _styles(primary, accent):
    sample = getSampleStyleSheet()
    return {
        "company": ParagraphStyle(
            "Company", parent=sample["Heading1"], fontName="Times-Bold", fontSize=20,
            leading=22, textColor=primary, spaceAfter=2,
        ),
        "subtitle": ParagraphStyle(
            "Subtitle", parent=sample["Normal"], fontName="Times-Italic", fontSize=11,
            leading=13, textColor=accent,
        ),
        "meta_label": ParagraphStyle(
            "MetaLabel", parent=sample["Normal"], fontName="Helvetica", fontSize=7.5,
            leading=9, textColor=colors.HexColor("#6A7077"),
        ),
        "meta_value": ParagraphStyle(
            "MetaValue", parent=sample["Normal"], fontName="Helvetica-Bold", fontSize=8.2,
            leading=10, textColor=primary,
        ),
        "section": ParagraphStyle(
            "Section", parent=sample["Heading2"], fontName="Times-Bold", fontSize=10.5,
            leading=12, textColor=primary,
        ),
        "label": ParagraphStyle(
            "Label", parent=sample["Normal"], fontName="Helvetica", fontSize=7.3,
            leading=9, textColor=colors.HexColor("#6D7075"),
        ),
        "value": ParagraphStyle(
            "Value", parent=sample["Normal"], fontName="Helvetica-Bold", fontSize=9,
            leading=11, textColor=colors.HexColor("#1D2228"),
        ),
        "body": ParagraphStyle(
            "Body", parent=sample["Normal"], fontName="Helvetica", fontSize=8.2,
            leading=11, textColor=colors.HexColor("#30363C"),
        ),
        "footer": ParagraphStyle(
            "Footer", parent=sample["Normal"], fontName="Helvetica", fontSize=7,
            leading=9, textColor=colors.HexColor("#7A7F85"), alignment=TA_CENTER,
        ),
        "signature": ParagraphStyle(
            "Signature", parent=sample["Normal"], fontName="Times-Roman", fontSize=8,
            leading=9, textColor=primary, alignment=TA_CENTER,
        ),
    }


def _logo(assets_dir: Path, brand: dict):
    logo_path = assets_dir / brand["logo"]
    if not logo_path.exists():
        fallback = assets_dir / ("machado_logo.png" if brand["prefix"] == "FM" else "caminhos_logo.png")
        logo_path = fallback
    if logo_path.exists():
        return Image(str(logo_path), width=29 * mm, height=29 * mm)
    return Spacer(29 * mm, 29 * mm)


def _header(assets_dir: Path, brand: dict, styles: dict, document_code: str, subtitle: str):
    title = [
        Paragraph(escape(brand["name"]), styles["company"]),
        Paragraph(escape(subtitle), styles["subtitle"]),
    ]
    meta = Table(
        [
            [Paragraph("Código", styles["meta_label"]), Paragraph(escape(document_code), styles["meta_value"])],
            [Paragraph("Data de emissão", styles["meta_label"]), Paragraph(datetime.now().strftime("%d/%m/%Y"), styles["meta_value"])],
        ],
        colWidths=[29 * mm, 34 * mm],
        hAlign="RIGHT",
    )
    meta.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), brand["soft"]),
        ("BOX", (0, 0), (-1, -1), 0.7, brand["accent"]),
        ("LINEBELOW", (0, 0), (-1, 0), 0.35, brand["line"]),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("ALIGN", (1, 0), (1, -1), "RIGHT"),
        ("LEFTPADDING", (0, 0), (-1, -1), 7),
        ("RIGHTPADDING", (0, 0), (-1, -1), 7),
        ("TOPPADDING", (0, 0), (-1, -1), 5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
    ]))
    header = Table(
        [[_logo(assets_dir, brand), title, meta]],
        colWidths=[33 * mm, 72 * mm, 65 * mm],
        hAlign="LEFT",
    )
    header.setStyle(TableStyle([
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LEFTPADDING", (0, 0), (-1, -1), 0),
        ("RIGHTPADDING", (0, 0), (-1, -1), 4),
        ("TOPPADDING", (0, 0), (-1, -1), 0),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 0),
    ]))
    return [header, Spacer(1, 4 * mm), HRFlowable(width="100%", thickness=1.0, color=brand["primary"]), Spacer(1, 4 * mm)]


def _field(label: str, value: Any, styles: dict):
    return [Paragraph(escape(label), styles["label"]), Paragraph(_safe(value), styles["value"])]


def _section(title: str, fields: list[tuple[str, Any]], brand: dict, styles: dict, columns: int = 3):
    usable_fields = [(label, value) for label, value in fields if _text(value, "")]
    if not usable_fields:
        return []
    rows = []
    current = []
    for label, value in usable_fields:
        current.append(_field(label, value, styles))
        if len(current) == columns:
            rows.append(current)
            current = []
    if current:
        while len(current) < columns:
            current.append("")
        rows.append(current)

    title_row = Table([[Paragraph(escape(title.upper()), styles["section"])]], colWidths=[170 * mm])
    title_row.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), colors.white),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
        ("LEFTPADDING", (0, 0), (-1, -1), 2),
    ]))

    col_width = 170 * mm / columns
    table = Table(rows, colWidths=[col_width] * columns, hAlign="LEFT")
    style = [
        ("BOX", (0, 0), (-1, -1), 0.7, brand["primary"]),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("LEFTPADDING", (0, 0), (-1, -1), 9),
        ("RIGHTPADDING", (0, 0), (-1, -1), 9),
        ("TOPPADDING", (0, 0), (-1, -1), 7),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 7),
    ]
    for c in range(1, columns):
        style.append(("LINEBEFORE", (c, 0), (c, -1), 0.35, brand["line"]))
    for r in range(1, len(rows)):
        style.append(("LINEABOVE", (0, r), (-1, r), 0.35, brand["line"]))
    table.setStyle(TableStyle(style))
    return [KeepTogether([title_row, table]), Spacer(1, 4 * mm)]


def _details_section(title: str, items: list[tuple[str, Any]], brand: dict, styles: dict):
    usable = [(label, value) for label, value in items if _text(value, "")]
    if not usable:
        return []
    rows = [[Paragraph(escape(label), styles["label"]), Paragraph(_safe(value), styles["value"])] for label, value in usable]
    table = Table(rows, colWidths=[43 * mm, 127 * mm], hAlign="LEFT")
    table.setStyle(TableStyle([
        ("BOX", (0, 0), (-1, -1), 0.7, brand["primary"]),
        ("LINEBELOW", (0, 0), (-1, -2), 0.35, brand["line"]),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("LEFTPADDING", (0, 0), (-1, -1), 9),
        ("RIGHTPADDING", (0, 0), (-1, -1), 9),
        ("TOPPADDING", (0, 0), (-1, -1), 6),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
    ]))
    title_row = Table([[Paragraph(escape(title.upper()), styles["section"])]], colWidths=[170 * mm])
    title_row.setStyle(TableStyle([("BOTTOMPADDING", (0, 0), (-1, -1), 4), ("LEFTPADDING", (0, 0), (-1, -1), 2)]))
    return [KeepTogether([title_row, table]), Spacer(1, 4 * mm)]


def _financial(total: Decimal, paid: Decimal, installments: Any, brand: dict, styles: dict):
    balance = max(Decimal("0"), total - paid)
    fields = [
        ("Valor total", _money(total)),
        ("Pago", _money(paid)),
        ("Saldo", _money(balance)),
        ("Parcelas previstas", str(installments or 1)),
    ]
    return _section("Resumo financeiro", fields, brand, styles, columns=4)


def _notes(notes: Any, brand: dict, styles: dict):
    content = _text(notes, "Nenhuma observação registrada.")
    title = Table([[Paragraph("OBSERVAÇÕES", styles["section"])]], colWidths=[170 * mm])
    title.setStyle(TableStyle([("BOTTOMPADDING", (0, 0), (-1, -1), 4), ("LEFTPADDING", (0, 0), (-1, -1), 2)]))
    box = Table([[Paragraph(escape(content).replace("\n", "<br/>"), styles["body"])]], colWidths=[170 * mm])
    box.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), brand["soft"]),
        ("BOX", (0, 0), (-1, -1), 0.65, brand["accent"]),
        ("LEFTPADDING", (0, 0), (-1, -1), 10),
        ("RIGHTPADDING", (0, 0), (-1, -1), 10),
        ("TOPPADDING", (0, 0), (-1, -1), 8),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 8),
    ]))
    return [KeepTogether([title, box]), Spacer(1, 5 * mm)]


def _payments_table(payments: Iterable[Any], brand: dict, styles: dict):
    payments = list(payments)
    if not payments:
        return []
    data = [[
        Paragraph("Parcela", styles["label"]),
        Paragraph("Valor", styles["label"]),
        Paragraph("Data", styles["label"]),
        Paragraph("Recibo", styles["label"]),
        Paragraph("Registrado por", styles["label"]),
    ]]
    for p in payments:
        data.append([
            Paragraph(_safe(_get(p, "installment_number")), styles["body"]),
            Paragraph(_safe(_money(_get(p, "amount", 0))), styles["body"]),
            Paragraph(_safe(_fmt_date(_get(p, "paid_at"))), styles["body"]),
            Paragraph(_safe(_get(p, "receipt_number")), styles["body"]),
            Paragraph(_safe(_get(p, "registered_by")), styles["body"]),
        ])
    title = Table([[Paragraph("HISTÓRICO DE PAGAMENTOS", styles["section"])]], colWidths=[170 * mm])
    title.setStyle(TableStyle([("BOTTOMPADDING", (0, 0), (-1, -1), 4), ("LEFTPADDING", (0, 0), (-1, -1), 2)]))
    table = Table(data, colWidths=[18 * mm, 30 * mm, 28 * mm, 38 * mm, 56 * mm], repeatRows=1, hAlign="LEFT")
    table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), brand["soft"]),
        ("BOX", (0, 0), (-1, -1), 0.55, brand["primary"]),
        ("GRID", (0, 0), (-1, -1), 0.3, brand["line"]),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("LEFTPADDING", (0, 0), (-1, -1), 5),
        ("RIGHTPADDING", (0, 0), (-1, -1), 5),
        ("TOPPADDING", (0, 0), (-1, -1), 5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
    ]))
    return [title, table, Spacer(1, 5 * mm)]


def _signatures(styles: dict, brand: dict):
    line = "_" * 38
    table = Table([
        [Paragraph(line, styles["signature"]), Paragraph(line, styles["signature"])],
        [Paragraph("Responsável", styles["signature"]), Paragraph("Atendente", styles["signature"])],
    ], colWidths=[80 * mm, 80 * mm], hAlign="CENTER")
    table.setStyle(TableStyle([
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("TOPPADDING", (0, 0), (-1, -1), 2),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
    ]))
    return [Spacer(1, 5 * mm), table]


def _footer(company: str, styles: dict):
    return [Spacer(1, 5 * mm), HRFlowable(width="100%", thickness=0.5, color=colors.HexColor("#D5D9DE")), Spacer(1, 2 * mm),
            Paragraph(f"{escape(company)} - Documento gerado pelo sistema de gestão funerária", styles["footer"])]


def _document(path: Path, story: list):
    path.parent.mkdir(parents=True, exist_ok=True)
    doc = SimpleDocTemplate(
        str(path), pagesize=A4,
        rightMargin=20 * mm, leftMargin=20 * mm, topMargin=17 * mm, bottomMargin=16 * mm,
        title="Relatório de Atendimento",
        author="Sistema de Gestão Funerária",
    )
    doc.build(story)


def build_human_pdf(
    output_path: str | Path,
    company: str,
    attendance: Any,
    payments: Iterable[Any],
    options: dict | None,
    assets_dir: str | Path,
) -> Path:
    options = options or {}
    brand = BRANDS.get(company, BRANDS["machado"])
    styles = _styles(brand["primary"], brand["accent"])
    output_path = Path(output_path)
    assets_dir = Path(assets_dir)
    aid = _get(attendance, "id", 0)
    year = datetime.now().year
    code = f"{brand['prefix']}-{year}-{int(aid or 0):06d}"
    subtitle = options.get("title") or brand["subtitle"]
    story = _header(assets_dir, brand, styles, code, subtitle)

    deceased_fields = [
        ("Nome", _get(attendance, "deceased_name")),
        ("Nascimento", _fmt_date(_get(attendance, "birth_date"))),
        ("Falecimento", _fmt_date(_get(attendance, "death_date"))),
    ]
    if options.get("include_documents"):
        deceased_fields.extend([
            ("CPF", _get(attendance, "deceased_cpf")),
            ("RG", _get(attendance, "deceased_rg")),
            ("Endereço", _get(attendance, "deceased_address")),
        ])
    story += _section("1. Dados do falecido", deceased_fields, brand, styles, columns=3)

    responsible_fields = [
        ("Nome", _get(attendance, "family_name")),
        ("Telefone", _get(attendance, "family_phone")),
    ]
    if options.get("include_documents"):
        responsible_fields.extend([
            ("CPF", _get(attendance, "family_cpf")),
            ("RG", _get(attendance, "family_rg")),
            ("Endereço", _get(attendance, "family_address")),
        ])
    story += _section("2. Responsável", responsible_fields, brand, styles, columns=2)

    if options.get("include_details", True):
        wake_time = _text(_get(attendance, "wake_time"), "")
        death_time = _fmt_time(_get(attendance, "death_time"))
        details = [
            ("Local do falecimento", _get(attendance, "death_place")),
            ("Horário do falecimento", death_time if death_time != "-" else ""),
            ("Local do velório", _get(attendance, "wake_place")),
            ("Horário do velório", wake_time),
            ("Sepultamento", _get(attendance, "burial_place")),
            ("Urna", _get(attendance, "casket")),
            ("Ornamentação", _get(attendance, "ornamentation")),
            ("Coroa", _get(attendance, "wreath")),
            ("Equipe", _get(attendance, "staff")),
        ]
        story += _details_section("3. Detalhes do atendimento", details, brand, styles)

    payments = list(payments)
    total = Decimal(str(_get(attendance, "total_value", 0) or 0))
    paid = _sum_payments(payments)
    if options.get("include_financial", True):
        story += _financial(total, paid, _get(attendance, "installments", 1), brand, styles)
    if options.get("include_payments"):
        story += _payments_table(payments, brand, styles)
    if options.get("include_notes", True):
        story += _notes(_get(attendance, "notes"), brand, styles)
    if options.get("include_signatures", True):
        story += _signatures(styles, brand)
    story += _footer(brand["name"], styles)
    _document(output_path, story)
    return output_path


def build_pet_pdf(
    output_path: str | Path,
    pet: Any,
    payments: Iterable[Any],
    options: dict | None,
    assets_dir: str | Path,
) -> Path:
    options = options or {}
    brand = BRANDS["caminhos"]
    styles = _styles(brand["primary"], brand["accent"])
    output_path = Path(output_path)
    assets_dir = Path(assets_dir)
    pid = _get(pet, "id", 0)
    year = datetime.now().year
    code = f"PET-{year}-{int(pid or 0):06d}"
    subtitle = options.get("title") or "Relatório de Atendimento - Crematório Pet"
    story = _header(assets_dir, brand, styles, code, subtitle)

    story += _section("1. Dados do pet", [
        ("Nome", _get(pet, "pet_name")),
        ("Espécie", _get(pet, "species")),
        ("Raça", _get(pet, "breed")),
        ("Data do atendimento", _fmt_date(_get(pet, "service_date"))),
    ], brand, styles, columns=2)

    story += _section("2. Responsável", [
        ("Nome", _get(pet, "responsible_name")),
        ("Telefone", _get(pet, "responsible_phone")),
    ], brand, styles, columns=2)

    payments = list(payments)
    total = Decimal(str(_get(pet, "total_value", 0) or 0))
    paid = _sum_payments(payments)
    if options.get("include_financial", True):
        story += _financial(total, paid, _get(pet, "installments", 1), brand, styles)
    if options.get("include_payments"):
        story += _payments_table(payments, brand, styles)
    if options.get("include_notes", True):
        story += _notes(_get(pet, "notes"), brand, styles)
    if options.get("include_signatures", True):
        story += _signatures(styles, brand)
    story += _footer("CAMINHOS DE LUZ - CREMATÓRIO PET", styles)
    _document(output_path, story)
    return output_path
