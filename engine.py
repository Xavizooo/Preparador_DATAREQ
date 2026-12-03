from pathlib import Path
import os
import shutil
import tempfile
import unicodedata

import pandas as pd


def zero_rows(values):
    numbers = pd.to_numeric(pd.Series(values, dtype=object), errors='coerce')
    return [index + 2 for index in numbers.index[numbers.eq(0)]
            if not isinstance(values[index], bool)]


def empty_code(value):
    return value is None or (isinstance(value, str) and all(
        char.isspace() or unicodedata.category(char) in ('Cf', 'Cc') for char in value))


def fixed_code(value, row):
    if isinstance(value, str) and value.strip().isascii() and value.strip().isdigit():
        digits = value.strip().lstrip('0') or '0'
        if len(digits) > 15:
            raise ValueError(f'B{row}: Excel perdería precisión al convertir {value}.')
        return int(digits)
    return value


def verify_codes(original, saved):
    if len(original) != len(saved):
        raise ValueError('Cambió la cantidad de filas verificadas.')
    previous = None
    for row, (source, result) in enumerate(zip(original, saved), 2):
        if not empty_code(source):
            previous = source
        if previous is None and empty_code(result):
            continue
        if result != previous:
            raise ValueError(f'Error al verificar B{row}: esperado {previous!r}, leído {result!r}.')


def fill_ranges(values):
    """Tramos vacíos posteriores al primer código, numerados como en Excel."""
    seen_code = False
    start = None
    for row, value in enumerate(values, 2):
        if empty_code(value):
            if seen_code and start is None:
                start = row
        else:
            if start is not None:
                yield start, row - 1
                start = None
            seen_code = True
    if start is not None:
        yield start, len(values) + 1


def column_values(sheet, column, last):
    if last < 2:
        return []
    raw = sheet.Range(sheet.Cells(2, column), sheet.Cells(last, column)).Value2
    return [r[0] for r in raw] if isinstance(raw, tuple) else [raw]


def delete_rows(sheet, rows):
    end = None
    for row in reversed(rows):
        if end is None:
            end = row
        elif row != start - 1:
            sheet.Range(sheet.Cells(start, 1), sheet.Cells(end, 1)).EntireRow.Delete()
            end = row
        start = row
    if end is not None:
        sheet.Range(sheet.Cells(start, 1), sheet.Cells(end, 1)).EntireRow.Delete()


def prepare(source, destination):
    import pythoncom
    from win32com.client import DispatchEx

    source, destination = Path(source), Path(destination)
    if source.suffix.lower() not in {'.xls', '.xlsx'} or destination.suffix.lower() != source.suffix.lower():
        raise ValueError('Conserva la extensión del informe (.xls o .xlsx).')
    def signature(path):
        if path.exists():
            info = path.stat()
            return info.st_size, info.st_mtime_ns
        return None

    previous = signature(destination)
    with tempfile.TemporaryDirectory(prefix="datareq_") as folder:
        staged = Path(folder) / ("entrada" + source.suffix.lower())
        output = Path(folder) / ("resultado" + destination.suffix.lower())
        shutil.copyfile(source, staged)
        pythoncom.CoInitialize()
        try:
            excel = DispatchEx('Excel.Application')
            try:
                excel.DisplayAlerts = False
                excel.AutomationSecurity = 3
                book = excel.Workbooks.Open(str(staged.resolve()), UpdateLinks=0, ReadOnly=False)
                try:
                    sheets = [s for s in book.Worksheets if unicodedata.normalize(
                        'NFKD', str(s.Cells(1, 1).Value2)).encode('ascii','ignore').decode().strip().lower() == 'numero']
                    if len(sheets) != 1:
                        raise ValueError('Se requiere una hoja con el encabezado numero en A1.')
                    sheet = sheets[0]
                    used = sheet.UsedRange
                    last = used.Row + used.Rows.Count - 1
                    right = used.Column + used.Columns.Count - 1
                    if sheet.AutoFilterMode:
                        sheet.AutoFilterMode = False
                    if str(sheet.Cells(1, 2).Value2).strip().casefold() != 'cod' or str(sheet.Cells(1, 3).Value2).strip().casefold() != 'nom':
                        raise ValueError('Se requieren los encabezados cod en B1 y nom en C1.')
                    blank_rows = [row for row, value in enumerate(column_values(sheet, 3, last), 2)
                                  if empty_code(value)]
                    delete_rows(sheet, blank_rows)
                    last -= len(blank_rows)
                    rows = zero_rows(column_values(sheet, 1, last))
                    delete_rows(sheet, rows)
                    last -= len(rows)
                    sheet.Range(sheet.Cells(1, 1), sheet.Cells(last, right)).AutoFilter()
                    notes = 0
                    if last > 1:
                        codes = sheet.Range(sheet.Cells(2, 2), sheet.Cells(last, 2)).Value2
                        codes = [r[0] for r in codes] if isinstance(codes, tuple) else [codes]
                        for row, value in enumerate(codes, 2):
                            if isinstance(value, str) and value.strip().casefold() == 'nota':
                                cell = sheet.Cells(row, 2)
                                cell.Interior.Color = 65535
                                cell.ClearContents()
                                notes += 1
                    if sheet.FilterMode:
                        sheet.ShowAllData()
                    values = []
                    sheet_name = sheet.Name
                    filled = 0
                    if last > 1:
                        codes_range = sheet.Range(sheet.Cells(2, 2), sheet.Cells(last, 2))
                        data = codes_range.Value2
                        values = [r[0] for r in data] if isinstance(data, tuple) else [data]
                        leading = next((i for i, value in enumerate(values) if not empty_code(value)), len(values))
                        if leading:
                            sheet.Range(sheet.Cells(2, 1), sheet.Cells(leading + 1, 1)).EntireRow.Delete()
                            values = values[leading:]
                            last -= leading
                        if values:
                            codes_range = sheet.Range(sheet.Cells(2, 2), sheet.Cells(last, 2))
                            codes_range.NumberFormat = 'General'
                        spans = list(fill_ranges(values))
                        for start, end in spans:
                            block = sheet.Range(sheet.Cells(start, 2), sheet.Cells(end, 2))
                            block.FormulaR1C1 = '=R[-1]C'
                            filled += end - start + 1
                        if values:
                            sheet.Calculate()
                            raw = codes_range.Value2
                            result = [r[0] for r in raw] if isinstance(raw, tuple) else [raw]
                            verify_codes(values, result)
                            values = [fixed_code(value, row) for row, value in enumerate(result, 2)]
                            codes_range.Value2 = tuple((value,) for value in values) if len(values) > 1 else values[0]
                    file_format = 56 if output.suffix == '.xls' else 51
                    book.CheckCompatibility = False
                    try:
                        book.SaveAs(Filename=str(output.resolve()), FileFormat=file_format)
                    except Exception as exc:
                        raise RuntimeError(f'Excel falló al guardar la copia local {output} '
                                           f'(formato {file_format}). Detalle: {exc}') from exc
                finally:
                    book.Close(False)
                if values:
                    saved_book = excel.Workbooks.Open(str(output.resolve()), UpdateLinks=0, ReadOnly=True)
                    try:
                        saved_sheet = saved_book.Worksheets(sheet_name)
                        saved_range = saved_sheet.Range(saved_sheet.Cells(2, 2), saved_sheet.Cells(last, 2))
                        if saved_range.HasFormula != False:
                            raise ValueError("La columna B todavía contiene fórmulas.")
                        raw = saved_range.Value2
                        saved = [r[0] for r in raw] if isinstance(raw, tuple) else [raw]
                        verify_codes(values, saved)
                    finally:
                        saved_book.Close(False)
            finally:
                excel.Quit()
        finally:
            pythoncom.CoUninitialize()
        with tempfile.TemporaryDirectory(dir=destination.parent) as publish_dir:
            ready = Path(publish_dir) / output.name
            try:
                shutil.copyfile(output, ready)
                if signature(destination) != previous:
                    raise ValueError('El destino cambió durante la preparación. Vuelve a intentarlo.')
                os.replace(ready, destination)
            except OSError as exc:
                raise OSError(f'No se pudo escribir en {destination}. Comprueba los permisos '
                              f'y cierra el archivo de destino si está abierto. Detalle: {exc}') from exc
    return len(blank_rows), len(rows), notes, filled
