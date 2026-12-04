"""Lettura del riepilogo Allmakes e generazione del file righe per Business Cube."""

from dataclasses import dataclass
from decimal import Decimal
from pathlib import Path
import re
from tempfile import NamedTemporaryFile
from xml.etree.ElementTree import ParseError
from zipfile import BadZipFile

from openpyxl import load_workbook
from openpyxl.utils.exceptions import InvalidFileException


class ConversionError(ValueError):
    pass


HEADERS = ("part no", "qty", "goods invoiced")
CENT = Decimal("0.01")


@dataclass(frozen=True)
class ArticleLine:
    code: str
    quantity: int
    unit_price: Decimal


@dataclass(frozen=True)
class Conversion:
    reference: str
    lines: tuple[ArticleLine, ...]
    goods_total: Decimal

    @property
    def quantity(self):
        return sum(line.quantity for line in self.lines)

    def cube_bytes(self):
        rows = []
        for line in self.lines:
            price = format(line.unit_price, ".2f").replace(".", ",")
            rows.append(f"{line.code};{line.quantity};{price}")
        return ("\r\n".join(rows) + "\r\n").encode("ascii")


def label(value):
    return " ".join(str(value or "").lower().split()).rstrip(":")


def euro_value(value, row_number):
    match = re.fullmatch(r"EUR\s+([0-9]+(?:\.[0-9]{1,2})?)", str(value).strip())
    if not match:
        raise ConversionError(f"Riga Excel {row_number}. Importo «Goods Invoiced» in EUR mancante o illeggibile.")
    return Decimal(match[1])


def article_line(code_cell, quantity_value, amount_value, row_number):
    raw_code = code_cell.value if code_cell else None
    if isinstance(raw_code, int) and not isinstance(raw_code, bool):
        code = str(raw_code)
        if re.fullmatch(r"0+", code_cell.number_format):
            code = code.zfill(len(code_cell.number_format))
    elif isinstance(raw_code, str) and code_cell.data_type != "e":
        code = raw_code.strip()
    else:
        code = ""
    if not code or not code.isascii() or not code.isprintable() or ";" in code:
        raise ConversionError(f"Riga Excel {row_number}. Codice articolo mancante o non valido.")

    quantity_text = str(quantity_value).strip()
    if not re.fullmatch(r"[0-9]+(?:[.,]0+)?", quantity_text):
        raise ConversionError(f"Riga Excel {row_number}. La quantità deve essere un numero intero positivo.")
    quantity = int(Decimal(quantity_text.replace(",", ".")))
    if quantity <= 0:
        raise ConversionError(f"Riga Excel {row_number}. La quantità deve essere maggiore di zero.")

    amount = euro_value(amount_value, row_number)
    unit_price = (amount / quantity).quantize(CENT)
    if unit_price * quantity != amount:
        raise ConversionError(f"Riga Excel {row_number} ({code}). Un prezzo unitario a due decimali non riproduce il totale in euro.")

    return ArticleLine(code, quantity, unit_price)


def parse_workbook(workbook):
    candidates = []
    for sheet in workbook:
        for index, row in enumerate(sheet.iter_rows(min_row=1, max_row=100, values_only=True), 1):
            labels = [label(cell) for cell in row]
            if all(header in labels for header in HEADERS):
                if any(labels.count(header) != 1 for header in HEADERS):
                    raise ConversionError("Il riepilogo contiene intestazioni duplicate.")
                columns = tuple(labels.index(header) for header in HEADERS)
                advice_column = labels.index("advice no") if "advice no" in labels else None
                candidates.append((sheet, index, columns, advice_column))
                break

    if not candidates:
        raise ConversionError("Seleziona il riepilogo Allmakes con Part No, QTY e Goods Invoiced. L’allegato doganale Customs/Packages non contiene i codici articolo.")
    if len(candidates) != 1:
        raise ConversionError("Il file contiene più fogli con lo schema Allmakes. Seleziona un riepilogo con un solo elenco di ricambi.")

    sheet, header_row, (code_col, quantity_col, amount_col), advice_col = candidates[0]
    lines = []
    references = set()
    stated_total = None
    for index, row in enumerate(sheet.iter_rows(min_row=header_row + 1), header_row + 1):
        values = [cell.value for cell in row]
        marker = label(values[0])
        if marker in {"total", "totals"}:
            if stated_total is not None:
                raise ConversionError(f"Riga Excel {index}. Il totale merce compare più volte.")
            stated_total = euro_value(values[amount_col], index)
            continue
        if not any(value is not None and str(value).strip() for value in values):
            continue
        if stated_total is not None:
            if any(values[col] is not None for col in (code_col, quantity_col, amount_col)):
                raise ConversionError(f"Riga Excel {index}. Trovati dati articolo dopo il totale.")
            continue
        lines.append(article_line(row[code_col], values[quantity_col], values[amount_col], index))
        if advice_col is not None and values[advice_col] is not None:
            references.add(str(values[advice_col]).strip())

    if not lines or stated_total is None:
        raise ConversionError("Il riepilogo deve contenere almeno un articolo e la riga del totale merce.")
    goods_total = sum(line.quantity * line.unit_price for line in lines)
    if goods_total != stated_total:
        raise ConversionError(f"Il totale delle righe ({goods_total:.2f} €) differisce dal totale riportato nell’Excel ({stated_total:.2f} €).")
    if len(references) > 1:
        raise ConversionError("Il riepilogo contiene più numeri di spedizione.")
    return Conversion(next(iter(references), ""), tuple(lines), goods_total)


def read_allmakes(path):
    if path.suffix.lower() != ".xlsx":
        raise ConversionError("Seleziona il riepilogo Allmakes in formato .xlsx.")
    try:
        # L'handle esplicito viene chiuso anche se openpyxl non riesce ad aprire il file.
        with path.open("rb") as source:
            workbook = load_workbook(source, read_only=True, data_only=True, keep_links=False)
            try:
                return parse_workbook(workbook)
            finally:
                workbook.close()
    except (InvalidFileException, BadZipFile, ParseError, KeyError) as error:
        raise ConversionError("Il file Excel è danneggiato o illeggibile. Scarica di nuovo l’allegato originale.") from error


def write_atomic(path: Path, data: bytes):
    temp_path = None
    try:
        with NamedTemporaryFile(dir=path.parent, delete=False) as temp:
            temp_path = Path(temp.name)
            temp.write(data)
        temp_path.replace(path)
    finally:
        if temp_path is not None:
            temp_path.unlink(missing_ok=True)
