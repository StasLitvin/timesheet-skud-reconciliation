"""Диагностика: что внутри .xls файлов табеля."""

import os
import sys
import pandas as pd
import xlrd

def inspect_xls(filepath: str):
    print(f"\n{'='*70}")
    print(f"{filepath}")
    print(f"{'='*70}")

    wb = xlrd.open_workbook(filepath)

    for sheet_name in wb.sheet_names():
        ws = wb.sheet_by_name(sheet_name)
        print(f"\n  Лист: '{sheet_name}'")
        print(f"     Строк: {ws.nrows}, Колонок: {ws.ncols}")

        if ws.nrows == 0 or ws.ncols == 0:
            print("      Лист пустой!")
            continue

        print(f"\n     Первые {min(20, ws.nrows)} строк:")
        for row_idx in range(min(20, ws.nrows)):
            cells = []
            for col_idx in range(min(40, ws.ncols)):
                val = ws.cell_value(row_idx, col_idx)
                cell_type = ws.cell_type(row_idx, col_idx)

                type_names = {0: "E", 1: "T", 2: "N", 3: "D", 4: "B", 5: "Err", 6: "Bl"}
                if val != "" and cell_type != 0:
                    cells.append(f"[{col_idx}:{type_names.get(cell_type,'?')}]{str(val)[:25]}")
            if cells:
                print(f"     [{row_idx:3d}] {' | '.join(cells)}")

        print(f"\n     Проверка изображений...")

    print(f"\n  Pandas DataFrame:")
    try:
        engine = "xlrd" if filepath.endswith(".xls") else "openpyxl"
        xls = pd.ExcelFile(filepath, engine=engine)
        for sheet_name in xls.sheet_names:
            df = pd.read_excel(xls, sheet_name=sheet_name, header=None)
            print(f"     Лист '{sheet_name}': {df.shape}")

            non_empty = df.count().sum()
            print(f"     Непустых ячеек: {non_empty}")
            if non_empty > 0:
                print(f"     Первые 15 строк:")
                for i in range(min(15, len(df))):
                    vals = []
                    for j in range(min(40, len(df.columns))):
                        v = df.iloc[i, j]
                        if pd.notna(v) and str(v).strip():
                            vals.append(f"[{j}]{str(v)[:30]}")
                    if vals:
                        print(f"       [{i:3d}] {' | '.join(vals)}")
    except Exception as e:
        print(f"     Ошибка: {e}")

    print(f"\n  Бинарный анализ...")
    with open(filepath, "rb") as f:
        data = f.read()

    size_mb = len(data) / 1024 / 1024
    print(f"     Размер файла: {size_mb:.1f} MB")

    jpeg_count = data.count(b'\xff\xd8\xff')
    png_count = data.count(b'\x89PNG')
    emf_count = data.count(b'\x01\x00\x00\x00')
    wmf_count = data.count(b'\xd7\xcd\xc6\x9a')

    print(f"     JPEG маркеров: {jpeg_count}")
    print(f"     PNG маркеров:  {png_count}")
    print(f"     WMF маркеров:  {wmf_count}")

    try:
        import olefile
        if olefile.isOleFile(filepath):
            ole = olefile.OleFileIO(filepath)
            print(f"\n     OLE streams:")
            for stream in ole.listdir():
                path = "/".join(stream)
                size = ole.get_size(path)
                print(f"        {path} ({size} bytes)")
            ole.close()
        else:
            print(f"     Не OLE файл")
    except ImportError:
        print("     olefile не установлен")
    except Exception as e:
        print(f"     OLE ошибка: {e}")

if __name__ == "__main__":
    tabel_dir = sys.argv[1] if len(sys.argv) > 1 else "tabel"

    for root, dirs, files in os.walk(tabel_dir):
        for fname in sorted(files):
            if fname.endswith((".xls", ".xlsx")) and not fname.startswith("~$"):
                inspect_xls(os.path.join(root, fname))
