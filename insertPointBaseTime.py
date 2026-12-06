import sys
import pyodbc
import openpyxl

# ----------------------------
# 設定
# ----------------------------

EVENT_NO = 39
POOL_TYPE = 2       # 1=長水路 2=短水路

CONNECTION_STR = (
    "DRIVER={ODBC Driver 18 for SQL Server};"
    "SERVER=localhost;"
    "DATABASE=sw;"
    "Trusted_Connection=yes;"
    "TrustServerCertificate=yes;"
)

# ----------------------------
# 種目変換テーブル
# (種目コード, 距離コード)
# ----------------------------

EVENT_MAP = {
    "50m Freestyle":  (1, 2),
    "100m Freestyle": (1, 3),
    "200m Freestyle": (1, 4),
    "400m Freestyle": (1, 5),
    "800m Freestyle": (1, 6),
    "1500m Freestyle": (1, 7),

    "50m Backstroke":  (2, 2),
    "100m Backstroke": (2, 3),
    "200m Backstroke": (2, 4),

    "50m Breaststroke":  (3, 2),
    "100m Breaststroke": (3, 3),
    "200m Breaststroke": (3, 4),

    "50m Butterfly":  (4, 2),
    "100m Butterfly": (4, 3),
    "200m Butterfly": (4, 4),

    "100m Medley": (5, 3),
    "200m Medley": (5, 4),
    "400m Medley": (5, 5),

    "4x50m Freestyle Relay":  (6, 2),
    "4x100m Freestyle Relay": (6, 3),
    "4x200m Freestyle Relay": (6, 4),

    "4x50m Medley Relay":  (7, 2),
    "4x100m Medley Relay": (7, 3),
}


# ----------------------------
# Excel 読み込み
# ----------------------------

def read_excel(filename):

    wb = openpyxl.load_workbook(filename, data_only=True)
    ws = wb.active

    records = []

    for row in range(2, 48):

        gender = ws.cell(row, 1).value
        event = ws.cell(row, 2).value
        basetime = ws.cell(row, 3).value

        # 空行は無視
        if gender is None and event is None and basetime is None:
            continue

        if gender is None or event is None or basetime is None:
            raise ValueError(f"{row}行目に空欄があります")

        gender = int(gender)
        event = str(event).strip()
        basetime = str(basetime).strip()

        if gender not in (1, 2):
            raise ValueError(f"{row}行目: 不正な性別コード {gender}")

        if event not in EVENT_MAP:
            raise ValueError(f"{row}行目: 不明な種目 {event}")

        style, distance = EVENT_MAP[event]

        records.append((
            EVENT_NO,
            POOL_TYPE,
            gender,
            style,
            distance,
            basetime
        ))

    return records


# ----------------------------
# SQL Server INSERT
# ----------------------------

def insert_records(records):

    sql = """
        INSERT INTO ポイントベースタイム
        (
            大会番号,
            水路タイプ,
            性別コード,
            種目コード,
            距離コード,
            記録
        )
        VALUES (?, ?, ?, ?, ?, ?)
    """

    conn = pyodbc.connect(CONNECTION_STR)

    try:
        cursor = conn.cursor()

        cursor.executemany(sql, records)

        conn.commit()

        print(f"{len(records)} 件 INSERT しました。")

    except Exception:
        conn.rollback()
        raise

    finally:
        conn.close()


# ----------------------------
# Main
# ----------------------------

def main():

    if len(sys.argv) != 2:
        print("Usage: python import_basetime.py filename.xlsx")
        return 1

    filename = sys.argv[1]

    records = read_excel(filename)

    print(f"{len(records)} 件読み込みました。")

    insert_records(records)

    return 0


if __name__ == "__main__":
    sys.exit(main())
