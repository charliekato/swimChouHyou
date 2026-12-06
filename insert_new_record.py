import sys
import pyodbc
import openpyxl
import unicodedata


# SQL Server connection
CONNECTION_STR = (
    "DRIVER={ODBC Driver 18 for SQL Server};"
    "SERVER=localhost;"
    "DATABASE=sw;"
    "Trusted_Connection=yes;"
    "TrustServerCertificate=yes;"
)

# 固定値
EVENT_NO = 39
RECORD_NAME_NO = 1

# 種目コード
STYLE_CODE = {
    "自由形": 1,
    "背泳ぎ": 2,
    "平泳ぎ": 3,
    "バタフライ": 4,
    "個人メドレー": 5,
    "フリーリレー": 6,
    "メドレーリレー": 7,
}

# 記録区分番号
RECORD_TYPE = {
    1: 15,    # 自由形
    2: 15,    # 背泳ぎ
    3: 31,    # 平泳ぎ
    4: 15,    # バタフライ
    5: 47,    # 個人メドレー
}

# 距離コード
DISTANCE_CODE = {
    "25m": 1,
    "50m": 2,
    "100m": 3,
    "200m": 4,
    "400m": 5,
}


def get_string(value):
    """Excelのセル値を文字列に変換する"""
    if value is None:
        return ""
    return str(value).strip()


def main():

    if len(sys.argv) < 2:
        print("Usage: python import_new_record.py excel_file")
        return

    excel_file = sys.argv[1]

    # Excel読み込み
    wb = openpyxl.load_workbook(excel_file, data_only=True)
    ws = wb.active

    # 前の行から引き継ぐ値
    gender = None
    style = None

    # SQL INSERT
    sql = """
        INSERT INTO 新記録 (
            大会番号,
            記録区分番号,
            記録名称番号,
            性別コード,
            種目コード,
            距離コード,
            記録,
            日付,
            保持者番号,
            記録保持者,
            所属,
            競技会名,
            会場
        )
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    """

    conn = pyodbc.connect(CONNECTION_STR)

    count = 0
    skipped = 0

    try:
        cursor = conn.cursor()

        for row_no, row in enumerate(
            ws.iter_rows(min_row=2, max_col=8, values_only=True),
            start=2
        ):

            # Excelの各列
            gender_value = get_string(row[0])
            style_value = get_string(row[1])
            distance_value = get_string(row[2])
            record = get_string(row[3])
            name = get_string(row[4])
            team = get_string(row[5])
            # row[6] = 都道府県名（無視）
            competition = get_string(row[7])

            # 記録が空欄ならスキップ
            if not record:
                skipped += 1
                continue

            # 性別コード（空欄なら前の値）
            if gender_value:
                gender = int(gender_value)

            if gender is None:
                raise ValueError(
                    f"{row_no}行目: 性別コードが取得できません"
                )

            # 種目（空欄なら前の値）
            if style_value:
                # 半角カタカナなどを正規化
                style = unicodedata.normalize(
                    "NFKC", style_value
                )

            if style is None:
                raise ValueError(
                    f"{row_no}行目: 種目が取得できません"
                )

            if style not in STYLE_CODE:
                raise ValueError(
                    f"{row_no}行目: 不明な種目です: {style}"
                )

            style_code = STYLE_CODE[style]
            # リレーは個人記録ではないのでスキップ
            if style_code in (6, 7):
                skipped += 1
                continue

            # 距離コード
            distance_value = unicodedata.normalize(
                "NFKC", distance_value
            )

            if distance_value not in DISTANCE_CODE:
                raise ValueError(
                    f"{row_no}行目: 不明な距離です: {distance_value}"
                )

            distance_code = DISTANCE_CODE[distance_value]

            # 記録区分番号
            if style_code not in RECORD_TYPE:
                raise ValueError(
                    f"{row_no}行目: "
                    f"{style}の記録区分番号が未定義です"
                )

            record_type = RECORD_TYPE[style_code]

            # INSERT
            cursor.execute(
                sql,
                EVENT_NO,
                record_type,
                RECORD_NAME_NO,
                gender,
                style_code,
                distance_code,
                record,
                "",             # 日付
                0,              # 保持者番号
                name,
                team,
                competition,
                ""              # 会場
            )

            count += 1

            print(
                f"{row_no}行目: "
                f"{gender=}, {style=}, "
                f"{distance_value=}, {record=}, {name=}"
            )

        # 正常終了ならコミット
        conn.commit()

        print()
        print(f"INSERT件数: {count}")
        print(f"スキップ件数: {skipped}")
        print("正常終了しました。")

    except Exception:
        conn.rollback()
        print("エラーが発生しました。ROLLBACKしました。")
        raise

    finally:
        conn.close()


if __name__ == "__main__":
    main()
