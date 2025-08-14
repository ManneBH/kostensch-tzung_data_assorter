import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.worksheet.worksheet import Worksheet

sheet_name = 'Kostenschätzung 4. Ebene'

def copy_cell_format(source_cell, target_cell):
    """Kopierer formatering fra én celle til en anden."""
    target_cell.font = Font(
        name=source_cell.font.name,
        size=source_cell.font.size,
        bold=source_cell.font.bold,
        italic=source_cell.font.italic,
        color=source_cell.font.color
    )
    target_cell.fill = PatternFill(
        fill_type=source_cell.fill.fill_type,
        fgColor=source_cell.fill.fgColor,
        bgColor=source_cell.fill.bgColor
    )


def insert_row_with_format(ws: Worksheet, insert_after_row: int, row_values: list, format_ws: Worksheet):
    """Indsætter en række med værdier og formatering fra Vorlage."""
    ws.insert_rows(insert_after_row + 1, amount=1)

    # Bestem format række
    schluessel_value = row_values[0]
    format_row = 2 if '-' in str(schluessel_value) else 1

    for col_num, value in enumerate(row_values, start=2):  # starter i kolonne B
        target_cell = ws.cell(row=insert_after_row + 1, column=col_num, value=value)
        source_cell = format_ws.cell(row=format_row, column=col_num)
        copy_cell_format(source_cell, target_cell)


def clear_schluessel_values(ws: Worksheet):
    """Fjerner 'Schlüssel'-værdier, der indeholder '-'."""
    max_row = ws.max_row
    for row in range(1, max_row + 1):
        schluessel_value = str(ws.cell(row=row, column=2).value)  # Kolonne B
        if '-' in schluessel_value:
            ws.cell(row=row, column=2, value=None)


def prepare_dataframe(df_raw: pd.DataFrame, df_template: pd.DataFrame):
    """Forbereder df_new_raw og df_template."""
    des_raw_col = [
        "Schlüssel",
        "Bezeichnung",
        "ME",
        "Menge",
        "Gesamtbetrag",
        "Hinweis"
    ]
    df_new_raw = df_raw[des_raw_col]

    # Tilføj ekstra kolonner
    df_new_raw.insert(df_new_raw.columns.get_loc("ME") + 1, "Empty1", "")
    df_new_raw.insert(df_new_raw.columns.get_loc("Menge") + 1, "Preis Kostenelemente", "")

    # Konverter tal
    df_new_raw = df_new_raw.fillna("")
    df_new_raw['Gesamtbetrag'] = pd.to_numeric(df_new_raw['Gesamtbetrag'], errors='coerce')
    df_new_raw['Menge'] = pd.to_numeric(df_new_raw['Menge'], errors='coerce')

    # Beregn pris pr. Kostenelement
    for index, row in df_new_raw.iterrows():
        if row['Menge'] != 0:
            df_new_raw.at[index, 'Preis Kostenelemente'] = row['Gesamtbetrag'] / row['Menge']

    return df_new_raw.fillna(""), df_template.fillna("")


def run_processing_openpyxl(template_path: str, raw_path: str, sheet_name: str):
    """Hovedfunktion der erstatter xlwings-versionen med openpyxl."""
    wb = load_workbook(template_path)
    ws = wb[sheet_name]
    format_ws = wb["Vorlage (DO NOT DELETE)"]

    df_raw = pd.read_excel(raw_path)
    df_template = pd.read_excel(template_path, sheet_name=sheet_name)

    df_new_raw, df_template = prepare_dataframe(df_raw, df_template)

    grp = 1
    for index, row in df_new_raw.iloc[::-1].iterrows():
        n = len(df_template) - 1
        while n >= 0:
            value_grp = str(df_new_raw.iloc[grp, 0])
            value_n = str(df_template.iloc[n, 1])

            if len(value_grp) > len(value_n):
                if len(value_n) == 3:
                    value_n += ".00"
                elif len(value_n) == 5:
                    value_n += "0"

            if value_grp[:2] == value_n[:2]:
                if (len(value_grp) == 3 and value_grp[2] != value_n[2]) or \
                   (len(value_grp) == 5 and value_grp[4] != value_n[4]) or \
                   (len(value_grp) == 6 and value_grp[5] != value_n[5]) or \
                   (len(value_grp) == 7 and value_grp[6] != value_n[6]):
                    insert_row_with_format(ws, n + 1, df_new_raw.iloc[grp, :].values, format_ws)
                break
            n -= 1

        grp += 1
        if grp >= len(df_new_raw):
            break

    # Ryd Schlüssel-værdier
    clear_schluessel_values(ws)

    wb.save(template_path)
    wb.close()
