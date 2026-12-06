#!/usr/bin/env python3
import argparse
import csv
import re
import shutil
import sys
import unicodedata
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parents[1]
DATA_DIR = ROOT / "data"
DEFAULT_XLSX = DATA_DIR / "inscricoes.xlsx"
BACKUP_DIR = DATA_DIR / "backups"
INSCRIPTIONS_SHEET = "inscricoes"
LETTERS_SHEET = "cartas_envio"
NAME_COLUMN = "Nome"
DIOCESE_COLUMN = "Qual a sua Arqui/Diocese?"
LETTER_DIOCESE_COLUMN = "Arqui/Diocese"
LETTER_COLUMN = "Carta de Envio"
DRIVE_COLUMN = "Link Pasta Drive"
REFERENCE_COLUMN = "Referência"
IDENTITY_COLUMNS = ("Código da inscrição", "Email", NAME_COLUMN)
MANUAL_COLUMNS = {LETTER_COLUMN, DRIVE_COLUMN}


def normalized_header(value):
    plain = unicodedata.normalize("NFD", str(value or ""))
    plain = "".join(char for char in plain if unicodedata.category(char) != "Mn")
    return re.sub(r"[^a-z0-9]", "", plain.casefold())


def normalized_name(value):
    plain = unicodedata.normalize("NFD", str(value or ""))
    plain = "".join(char for char in plain if unicodedata.category(char) != "Mn")
    return " ".join(plain.casefold().split())


def normalize_diocese(value):
    return re.sub(r"^\s*\d+\.\s*", "", str(value or "").strip()).strip() or "Não informada"


def normalize_identity(value, column):
    value = str(value or "").strip()
    if not value:
        return ""
    if column == IDENTITY_COLUMNS[0]:
        return value.upper()
    if column == IDENTITY_COLUMNS[1]:
        return value.casefold()
    return normalized_name(value)


def read_csv(path):
    with path.open("r", encoding="latin1", newline="") as stream:
        reader = csv.DictReader(stream, delimiter=";")
        if not reader.fieldnames:
            raise ValueError("O CSV não possui cabeçalhos.")
        headers = [str(header or "").strip() for header in reader.fieldnames]
        rows = []
        for source_row in reader:
            row = {
                str(header or "").strip(): value.strip() if isinstance(value, str) else value
                for header, value in source_row.items()
                if header is not None
            }
            if not any(value not in ("", None) for value in row.values()):
                continue
            diocese_key = next(
                (key for key in row if normalized_header(key) == normalized_header(DIOCESE_COLUMN)),
                None,
            )
            if diocese_key:
                row[diocese_key] = normalize_diocese(row[diocese_key])
            rows.append(row)
    if not any(normalized_header(header) == normalized_header(NAME_COLUMN) for header in headers):
        raise ValueError("O CSV precisa conter a coluna 'Nome'.")
    if not any(normalized_header(header) == normalized_header(DIOCESE_COLUMN) for header in headers):
        raise ValueError(f"O CSV precisa conter a coluna '{DIOCESE_COLUMN}'.")
    return headers, rows


def choose_csv():
    from tkinter import Tk, TclError, filedialog

    root = None
    try:
        root = Tk()
        root.withdraw()
        root.attributes("-topmost", True)
        selected = filedialog.askopenfilename(
            title="Selecione o CSV de inscrições recém-baixado",
            initialdir=str(DATA_DIR if DATA_DIR.exists() else ROOT),
            filetypes=[("Arquivos CSV", "*.csv"), ("Todos os arquivos", "*.*")],
        )
        return Path(selected) if selected else None
    except (TclError, OSError) as error:
        raise RuntimeError("Não foi possível abrir o seletor de arquivos. Informe o CSV com --csv.") from error
    finally:
        if root is not None:
            try:
                root.destroy()
            except TclError:
                pass


def find_sheet(workbook, expected_name):
    expected = normalized_header(expected_name)
    for worksheet in workbook.worksheets:
        if normalized_header(worksheet.title) == expected:
            return worksheet
    return None


def header_indexes(worksheet):
    indexes = {}
    for column, cell in enumerate(worksheet[1], start=1):
        key = normalized_header(cell.value)
        if key and key not in indexes:
            indexes[key] = column
    return indexes


def ensure_header(worksheet, label):
    indexes = header_indexes(worksheet)
    key = normalized_header(label)
    if key in indexes:
        return indexes[key]
    column = max(indexes.values(), default=0) + 1
    worksheet.cell(row=1, column=column, value=label)
    return column


def get_value(worksheet, row_number, indexes, label):
    column = indexes.get(normalized_header(label))
    return worksheet.cell(row=row_number, column=column).value if column else None


def identity_keys(values):
    keys = []
    for column in IDENTITY_COLUMNS:
        value = next(
            (value for header, value in values.items() if normalized_header(header) == normalized_header(column)),
            None,
        )
        identity = normalize_identity(value, column)
        if identity:
            keys.append((column, identity))
    return keys


def build_identity_indexes(worksheet, indexes):
    result = {column: {} for column in IDENTITY_COLUMNS}
    for row_number in range(2, worksheet.max_row + 1):
        for column in IDENTITY_COLUMNS:
            identity = normalize_identity(get_value(worksheet, row_number, indexes, column), column)
            if identity:
                result[column].setdefault(identity, row_number)
    return result


def find_existing_row(values, indexes):
    for column, identity in identity_keys(values):
        row_number = indexes[column].get(identity)
        if row_number is not None:
            return row_number
    return None


def index_row(values, row_number, indexes):
    for column, identity in identity_keys(values):
        indexes[column].setdefault(identity, row_number)


def row_values(worksheet, row_number, indexes):
    return {
        str(worksheet.cell(row=1, column=column).value).strip(): worksheet.cell(row=row_number, column=column).value
        for column in indexes.values()
        if worksheet.cell(row=1, column=column).value is not None
    }


def existing_drive_links(worksheet, indexes):
    links = {}
    diocese_index = indexes.get(normalized_header(DIOCESE_COLUMN))
    drive_index = indexes.get(normalized_header(DRIVE_COLUMN))
    if not diocese_index or not drive_index:
        return links
    for row_number in range(2, worksheet.max_row + 1):
        diocese = normalize_diocese(worksheet.cell(row=row_number, column=diocese_index).value)
        link = worksheet.cell(row=row_number, column=drive_index).value
        if diocese not in links and link not in (None, ""):
            links[diocese] = link
    return links


def main_sheet(workbook, csv_headers):
    worksheet = find_sheet(workbook, INSCRIPTIONS_SHEET)
    if worksheet is None:
        worksheet = next(
            (
                sheet
                for sheet in workbook.worksheets
                if "carta" not in normalized_header(sheet.title)
                and "envio" not in normalized_header(sheet.title)
            ),
            None,
        )
        if worksheet is None:
            worksheet = workbook.create_sheet(INSCRIPTIONS_SHEET)
        else:
            worksheet.title = INSCRIPTIONS_SHEET
    indexes = header_indexes(worksheet)
    for header in csv_headers:
        key = normalized_header(header)
        if key not in indexes:
            indexes[key] = ensure_header(worksheet, header)
    return worksheet, indexes


def find_control_sheet(workbook):
    for worksheet in workbook.worksheets:
        title = normalized_header(worksheet.title)
        if "carta" in title or "envio" in title:
            return worksheet
    return None


def cell_formula_source_row(cell):
    if not isinstance(cell.value, str) or not cell.value.startswith("="):
        return None
    match = re.search(
        r"(?:'((?:[^']|'')+)'|([^'!]+))!\$?[A-Z]{1,3}\$?(\d+)",
        cell.value,
        flags=re.IGNORECASE,
    )
    if not match:
        return None
    sheet_name = match.group(1).replace("''", "'") if match.group(1) else match.group(2)
    return int(match.group(3)) if normalized_header(sheet_name) == normalized_header(INSCRIPTIONS_SHEET) else None


def control_source_row(worksheet, row_number, indexes, main_indexes, main_identity_indexes):
    for column in indexes.values():
        source_row = cell_formula_source_row(worksheet.cell(row=row_number, column=column))
        if source_row is not None:
            return source_row

    reference = get_value(worksheet, row_number, indexes, REFERENCE_COLUMN)
    try:
        source_row = int(reference)
    except (TypeError, ValueError):
        source_row = None
    if source_row is not None and source_row >= 2:
        return source_row

    for identity_column in IDENTITY_COLUMNS:
        value = get_value(worksheet, row_number, indexes, identity_column)
        identity = normalize_identity(value, identity_column)
        if identity and identity in main_identity_indexes[identity_column]:
            return main_identity_indexes[identity_column][identity]

    name = get_value(worksheet, row_number, indexes, NAME_COLUMN)
    diocese = get_value(worksheet, row_number, indexes, LETTER_DIOCESE_COLUMN)
    if name and normalized_header(name).startswith("="):
        return None
    name_key = normalized_name(name)
    if not name_key:
        return None
    candidates = []
    name_index = main_indexes.get(normalized_header(NAME_COLUMN))
    diocese_index = main_indexes.get(normalized_header(DIOCESE_COLUMN))
    for main_row in range(2, worksheet.parent[INSCRIPTIONS_SHEET].max_row + 1):
        main_name = worksheet.parent[INSCRIPTIONS_SHEET].cell(row=main_row, column=name_index).value if name_index else ""
        if normalized_name(main_name) != name_key:
            continue
        main_diocese = worksheet.parent[INSCRIPTIONS_SHEET].cell(row=main_row, column=diocese_index).value if diocese_index else ""
        if not diocese or normalize_diocese(main_diocese) == normalize_diocese(diocese):
            candidates.append(main_row)
    return candidates[0] if len(candidates) == 1 else None


def set_formula(worksheet, row_number, column, source_column, source_row):
    worksheet.cell(
        row=row_number,
        column=column,
        value=f"={INSCRIPTIONS_SHEET}!{get_column_letter(source_column)}{source_row}",
    )


def sync_letter_sheet(workbook, inscriptions, inscription_indexes, main_identity_indexes):
    letters = find_control_sheet(workbook)
    if letters is None:
        letters = workbook.create_sheet(LETTERS_SHEET)

    code_index = inscription_indexes.get(normalized_header(IDENTITY_COLUMNS[0]))
    name_index = inscription_indexes.get(normalized_header(NAME_COLUMN))
    diocese_index = inscription_indexes.get(normalized_header(DIOCESE_COLUMN))
    if not name_index or not diocese_index:
        raise ValueError("A aba de inscrições precisa conter Nome e Arqui/Diocese.")

    reference_index = ensure_header(letters, REFERENCE_COLUMN)
    control_code_index = ensure_header(letters, IDENTITY_COLUMNS[0]) if code_index else None
    control_name_index = ensure_header(letters, NAME_COLUMN)
    control_diocese_index = ensure_header(letters, LETTER_DIOCESE_COLUMN)
    letter_index = ensure_header(letters, LETTER_COLUMN)
    drive_index = ensure_header(letters, DRIVE_COLUMN)
    letter_indexes = header_indexes(letters)

    linked_rows = {}
    used_control_rows = set()
    for control_row in range(2, letters.max_row + 1):
        source_row = control_source_row(letters, control_row, letter_indexes, inscription_indexes, main_identity_indexes)
        if source_row and 2 <= source_row <= inscriptions.max_row and source_row not in linked_rows:
            linked_rows[source_row] = control_row
            used_control_rows.add(control_row)

    drive_links = existing_drive_links(inscriptions, inscription_indexes)
    control_diocese_column = letter_indexes.get(normalized_header(LETTER_DIOCESE_COLUMN))
    control_drive_column = letter_indexes.get(normalized_header(DRIVE_COLUMN))
    if control_diocese_column and control_drive_column:
        for control_row in range(2, letters.max_row + 1):
            diocese = normalize_diocese(letters.cell(row=control_row, column=control_diocese_column).value)
            link = letters.cell(row=control_row, column=control_drive_column).value
            if diocese not in drive_links and link not in (None, "") and not (
                isinstance(link, str) and link.startswith("=")
            ):
                drive_links[diocese] = link

    for source_row in range(2, inscriptions.max_row + 1):
        source_values = row_values(inscriptions, source_row, inscription_indexes)
        if not any(value not in (None, "") for value in source_values.values()):
            continue
        control_row = linked_rows.get(source_row)
        is_new_control_row = control_row is None
        if is_new_control_row:
            control_row = letters.max_row + 1
            while control_row in used_control_rows:
                control_row += 1
            used_control_rows.add(control_row)

        if code_index:
            set_formula(letters, control_row, control_code_index, code_index, source_row)
        letters.cell(row=control_row, column=reference_index, value=source_row)
        set_formula(letters, control_row, control_name_index, name_index, source_row)
        set_formula(letters, control_row, control_diocese_index, diocese_index, source_row)

        current_letter = letters.cell(row=control_row, column=letter_index).value
        current_drive = letters.cell(row=control_row, column=drive_index).value
        legacy_letter = get_value(inscriptions, source_row, inscription_indexes, LETTER_COLUMN)
        legacy_drive = get_value(inscriptions, source_row, inscription_indexes, DRIVE_COLUMN)
        diocese = normalize_diocese(inscriptions.cell(row=source_row, column=diocese_index).value)

        if current_letter in (None, ""):
            letters.cell(
                row=control_row,
                column=letter_index,
                value=legacy_letter if legacy_letter not in (None, "") else "Não",
            )
        if current_drive in (None, ""):
            inherited = legacy_drive if legacy_drive not in (None, "") else drive_links.get(diocese, "")
            letters.cell(row=control_row, column=drive_index, value=inherited)
        if diocese not in drive_links:
            link = letters.cell(row=control_row, column=drive_index).value
            if link not in (None, "") and not (isinstance(link, str) and link.startswith("=")):
                drive_links[diocese] = link


def backup_existing(path):
    BACKUP_DIR.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    backup = BACKUP_DIR / f"inscricoes_{stamp}.xlsx"
    suffix = 1
    while backup.exists():
        backup = BACKUP_DIR / f"inscricoes_{stamp}_{suffix:03d}.xlsx"
        suffix += 1
    shutil.copy2(path, backup)
    return backup


def sync_workbook(csv_path, output_path):
    csv_headers, csv_rows = read_csv(csv_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    workbook = load_workbook(output_path, data_only=False) if output_path.exists() else Workbook()
    try:
        inscriptions, indexes = main_sheet(workbook, csv_headers)
        identity_indexes = build_identity_indexes(inscriptions, indexes)
        drive_links = existing_drive_links(inscriptions, indexes)
        manual_header_keys = {normalized_header(column) for column in MANUAL_COLUMNS}
        new_count = 0
        updated_count = 0

        for source in csv_rows:
            row_number = find_existing_row(source, identity_indexes)
            if row_number is None:
                row_number = inscriptions.max_row + 1
                diocese = normalize_diocese(
                    next(
                        (value for header, value in source.items() if normalized_header(header) == normalized_header(DIOCESE_COLUMN)),
                        "",
                    )
                )
                for header, value in source.items():
                    column = indexes.get(normalized_header(header))
                    if not column or normalized_header(header) in manual_header_keys:
                        continue
                    if normalized_header(header) == normalized_header(DIOCESE_COLUMN):
                        value = diocese
                    inscriptions.cell(row=row_number, column=column, value=value)
                for manual_column in MANUAL_COLUMNS:
                    manual_index = indexes.get(normalized_header(manual_column))
                    if manual_index:
                        default = "Não" if manual_column == LETTER_COLUMN else drive_links.get(diocese, "")
                        inscriptions.cell(row=row_number, column=manual_index, value=default)
                index_row(source, row_number, identity_indexes)
                new_count += 1
                continue

            changed = False
            for header, value in source.items():
                key = normalized_header(header)
                if key in manual_header_keys or value is None:
                    continue
                column = indexes.get(key)
                if not column:
                    continue
                if key == normalized_header(DIOCESE_COLUMN):
                    value = normalize_diocese(value)
                cell = inscriptions.cell(row=row_number, column=column)
                if cell.value != value:
                    cell.value = value
                    changed = True
            index_row(source, row_number, identity_indexes)
            if changed:
                updated_count += 1

        sync_letter_sheet(workbook, inscriptions, indexes, identity_indexes)
        if hasattr(workbook, "calculation"):
            workbook.calculation.fullCalcOnLoad = True
            workbook.calculation.forceFullCalc = True
            workbook.calculation.calcMode = "auto"

        backup = backup_existing(output_path) if output_path.exists() else None
        temporary = output_path.with_name(f"{output_path.stem}.tmp{output_path.suffix}")
        try:
            workbook.save(temporary)
            temporary.replace(output_path)
        finally:
            if temporary.exists():
                temporary.unlink()
        return new_count, updated_count, backup
    finally:
        workbook.close()


def main():
    parser = argparse.ArgumentParser(description="Sincroniza o CSV para data/inscricoes.xlsx em abas vinculadas.")
    parser.add_argument("--csv", type=Path, help="CSV recém-baixado. Se omitido, abre o seletor de arquivos.")
    args = parser.parse_args()

    csv_path = args.csv if args.csv else choose_csv()
    if not csv_path:
        print("Seleção do CSV cancelada.", file=sys.stderr)
        return 1
    if csv_path.suffix.casefold() != ".csv" or not csv_path.is_file():
        print(f"Arquivo CSV não encontrado ou extensão inválida: {csv_path}", file=sys.stderr)
        return 1

    try:
        new_count, updated_count, backup = sync_workbook(csv_path, DEFAULT_XLSX)
    except (OSError, UnicodeError, csv.Error, ValueError, RuntimeError, KeyError) as error:
        print(f"Erro ao sincronizar inscrições: {error}", file=sys.stderr)
        return 1

    print(f"Novos inscritos: {new_count}")
    print(f"Inscritos atualizados: {updated_count}")
    print(f"Planilha atualizada: {DEFAULT_XLSX}")
    print(f"Backup criado: {backup if backup else 'não necessário (planilha criada pela primeira vez)'}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
