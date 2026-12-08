#!/usr/bin/env python3
"""
Genera o restablece el archivo catalogo.xlsx con formato profesional,
compatible con Microsoft Excel, LibreOffice Calc y Google Sheets.
No requiere librerías externas (usa solo la biblioteca estándar de Python).
"""

from pathlib import Path
from xml.sax.saxutils import escape
import zipfile

BASE_DIR = Path(__file__).resolve().parent.parent
OUTPUT_XLSX = BASE_DIR / "catalogo.xlsx"

PRODUCTOS_HEADERS = [
    "Nombre",
    "Foto",
    "Precio",
    "Descripcion",
    "Genero",
    "Categoria",
    "Material",
    "Disponible",
    "Destacado",
]

PRODUCTOS_ROWS = [
    [
        "Anillo Solitario Brisa",
        "anillo-solitario-brisa.jpg",
        48990,
        "Anillo solitario de línea ultradelgada con engaste de cuatro garras y circón cúbico de corte brillante. Diseñado para usarse solo o combinado con argollas finas. Incluye caja de presentación y paño de limpieza.",
        "Mujer",
        "Anillos",
        "Plata 925 con baño de Oro 18k · Circón brillante",
        "Sí",
        "Sí",
    ],
    [
        "Anillo Sello Ónix Minimal",
        "anillo-sello-onix.jpg",
        59990,
        "Anillo tipo sello contemporáneo de perfil estilizado con incrustación rectangular de ónix negro natural pulido. Pieza atemporal de carácter sobrio y terminación artesanal.",
        "Hombre",
        "Anillos",
        "Plata 925 con baño de Oro 18k · Ónix negro natural",
        "Sí",
        "Sí",
    ],
    [
        "Collar Medalla Sol Radiante",
        "collar-medalla-sol.jpg",
        54990,
        "Collar con medalla orgánica grabada con motivo solar en relieve suave y cadena veneciana fina regulable de 42 a 47 cm. Ideal para usar a diario o en capas con chokers minimalistas.",
        "Mujer",
        "Collares",
        "Plata 925 con baño de Oro 18k · Largo 42-47 cm",
        "Sí",
        "Sí",
    ],
    [
        "Aros Argolla Perla Barroca",
        "aros-perla-barroca.jpg",
        36990,
        "Argollas livianas con cierre click y colgante desmontable de perla barroca natural de agua dulce. Cada perla posee una forma orgánica única que aporta luz cálida al rostro.",
        "Mujer",
        "Aros",
        "Oro vermeil 18k · Perlas naturales de río",
        "Sí",
        "Sí",
    ],
    [
        "Pulsera Cadena Eslabón Fino",
        "pulsera-eslabon-fino.jpg",
        32990,
        "Pulsera de eslabones planos pulidos a espejo que reflejan la luz con cada movimiento. Cuenta con cierre mosquetón seguro y cadena extensora para un ajuste cómodo.",
        "Unisex",
        "Pulseras",
        "Plata 925 bañada en Oro 18k · Largo 16 + 3 cm",
        "Sí",
        "No",
    ],
    [
        "Collar Gota Esmeralda Luz",
        "collar-gota-esmeralda.jpg",
        64990,
        "Delicado colgante en forma de gota con engaste biselado liso y piedra tono esmeralda intenso sobre cadena fina de 45 cm. Un acento de color sofisticado para ocasiones especiales o uso diario.",
        "Mujer",
        "Collares",
        "Oro vermeil 18k · Piedra hidrotermal tono esmeralda",
        "Sí",
        "Sí",
    ],
]

CONFIG_HEADERS = ["Campo", "Valor", "Ayuda"]

CONFIG_ROWS = [
    ["Nombre_Tienda", "Aura Joyas", "Nombre que aparece en el encabezado, pestaña y pie de página"],
    ["Subtitulo", "Joyería fina minimalista · Colección atemporal", "Frase corta debajo del título principal"],
    ["Whatsapp", "56945155998", "Tu número de WhatsApp con código de país (ej: +56 9 4515 5998 o 56945155998)"],
    ["Moneda", "CLP", "Código de moneda (CLP por defecto)"],
    ["Mensaje_Whatsapp", "Hola! Me interesa la joya \"{nombre}\" ({precio}). ¿Está disponible?", "Plantilla del mensaje. Puedes usar {nombre} y {precio}"],
    ["Instagram", "@aurajoyas.cl", "Opcional: tu usuario de Instagram (déjalo vacío para ocultarlo)"],
    ["Ubicacion", "Santiago, Chile", "Opcional: ciudad o modalidad de envíos"],
]


def col_letter(idx: int) -> str:
    """Convierte índice base 0 a letra de columna Excel (0 -> A, 25 -> Z, 26 -> AA)."""
    result = ""
    idx += 1
    while idx > 0:
        idx, rem = divmod(idx - 1, 26)
        result = chr(65 + rem) + result
    return result


class SharedStrings:
    def __init__(self) -> None:
        self._items: list[str] = []
        self._index: dict[str, int] = {}

    def add(self, text: str) -> int:
        if text not in self._index:
            self._index[text] = len(self._items)
            self._items.append(text)
        return self._index[text]

    def to_xml(self) -> str:
        count = len(self._items)
        entries = "".join(
            f'<si><t xml:space="preserve">{escape(item)}</t></si>'
            for item in self._items
        )
        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            f'count="{count}" uniqueCount="{count}">{entries}</sst>'
        )


def build_sheet_xml(
    headers: list[str],
    rows: list[list],
    col_widths: list[float],
    sst: SharedStrings,
    currency_cols: set[int] | None = None,
) -> str:
    currency_cols = currency_cols or set()
    cols_xml = "".join(
        f'<col min="{i + 1}" max="{i + 1}" width="{w}" customWidth="1"/>'
        for i, w in enumerate(col_widths)
    )

    xml_rows = []
    # Fila 1: encabezados
    header_cells = []
    for c_idx, title in enumerate(headers):
        ref = f"{col_letter(c_idx)}1"
        s_idx = sst.add(str(title))
        header_cells.append(f'<c r="{ref}" t="s" s="1"><v>{s_idx}</v></c>')
    xml_rows.append(f'<row r="1" ht="26" customHeight="1">{"".join(header_cells)}</row>')

    # Filas de datos
    for r_offset, row in enumerate(rows, start=2):
        cells = []
        for c_idx, val in enumerate(row):
            ref = f"{col_letter(c_idx)}{r_offset}"
            if isinstance(val, (int, float)):
                style = "2" if c_idx in currency_cols else "0"
                cells.append(f'<c r="{ref}" s="{style}"><v>{val}</v></c>')
            else:
                s_idx = sst.add(str(val))
                cells.append(f'<c r="{ref}" t="s" s="0"><v>{s_idx}</v></c>')
        xml_rows.append(f'<row r="{r_offset}">{"".join(cells)}</row>')

    last_col = col_letter(len(headers) - 1)
    last_row = len(rows) + 1
    dimension = f"A1:{last_col}{last_row}"

    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        f'<dimension ref="{dimension}"/>'
        '<sheetViews>'
        '<sheetView workbookViewId="0">'
        '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>'
        '</sheetView>'
        '</sheetViews>'
        '<sheetFormatPr defaultRowHeight="22"/>'
        f'<cols>{cols_xml}</cols>'
        f'<sheetData>{"".join(xml_rows)}</sheetData>'
        f'<autoFilter ref="{dimension}"/>'
        '</worksheet>'
    )


def create_workbook(path: Path) -> None:
    sst = SharedStrings()

    sheet1_xml = build_sheet_xml(
        headers=PRODUCTOS_HEADERS,
        rows=PRODUCTOS_ROWS,
        col_widths=[28, 28, 14, 58, 13, 15, 38, 13, 13],
        sst=sst,
        currency_cols={2},
    )

    sheet2_xml = build_sheet_xml(
        headers=CONFIG_HEADERS,
        rows=CONFIG_ROWS,
        col_widths=[22, 52, 62],
        sst=sst,
    )

    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        '<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
        '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>'
        '</Types>'
    )

    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        '</Relationships>'
    )

    workbook_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        '<sheets>'
        '<sheet name="Productos" sheetId="1" r:id="rId1"/>'
        '<sheet name="Configuracion" sheetId="2" r:id="rId2"/>'
        '</sheets>'
        '</workbook>'
    )

    workbook_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>'
        '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        '<Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>'
        '</Relationships>'
    )

    styles_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<numFmts count="1">'
        '<numFmt numFmtId="164" formatCode="&quot;$&quot;#,##0"/>'
        '</numFmts>'
        '<fonts count="2">'
        '<font><sz val="11"/><color rgb="FF1F1C18"/><name val="Calibri"/></font>'
        '<font><b/><sz val="11"/><color rgb="FF1F1C18"/><name val="Calibri"/></font>'
        '</fonts>'
        '<fills count="3">'
        '<fill><patternFill patternType="none"/></fill>'
        '<fill><patternFill patternType="gray125"/></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFF3EEE7"/><bgColor indexed="64"/></patternFill></fill>'
        '</fills>'
        '<borders count="2">'
        '<border><left/><right/><top/><bottom/><diagonal/></border>'
        '<border><left/><right/><top/><bottom style="thin"><color rgb="FFB48D4E"/></bottom><diagonal/></border>'
        '</borders>'
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        '<cellXfs count="3">'
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>'
        '<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>'
        '<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyAlignment="1"><alignment vertical="top" horizontal="right"/></xf>'
        '</cellXfs>'
        '</styleSheet>'
    )

    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types)
        zf.writestr("_rels/.rels", root_rels)
        zf.writestr("xl/workbook.xml", workbook_xml)
        zf.writestr("xl/_rels/workbook.xml.rels", workbook_rels)
        zf.writestr("xl/styles.xml", styles_xml)
        zf.writestr("xl/sharedStrings.xml", sst.to_xml())
        zf.writestr("xl/worksheets/sheet1.xml", sheet1_xml)
        zf.writestr("xl/worksheets/sheet2.xml", sheet2_xml)

    print(f"Catálogo generado correctamente en: {path}")


if __name__ == "__main__":
    create_workbook(OUTPUT_XLSX)
