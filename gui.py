import tkinter as tk
from tkinter import ttk, messagebox
import subprocess
import sys
import json
from pathlib import Path
import threading

BASE_DIR = Path(__file__).parent

CONFIG_FILE = BASE_DIR / "create_ranking.config"
SCRIPT_FILE = BASE_DIR / "create_ranking4inclusive.py"

# 設定項目
config = {}
entries = {}


# ===== config 読み込み =====

def load_config():

    global config

    with open(CONFIG_FILE, encoding="utf-8") as f:
        config = json.load(f)

    for key, value in config.items():

        row = len(entries)

        # Excel終了設定はチェックボックスで表示する
        if key == "excelAutoClose":
            var = tk.BooleanVar(value=(int(value) == 1))
            entries[key] = var

            ttk.Label(
                frame,
                text="Excelを自動終了する"
            ).grid(row=row, column=0, sticky="w", padx=5, pady=5)

            ttk.Checkbutton(
                frame,
                variable=var
            ).grid(row=row, column=1, sticky="w", padx=5, pady=5)
            continue

        var = tk.StringVar(value=str(value))
        entries[key] = var

        ttk.Label(
            frame,
            text=key
        ).grid(row=row, column=0, sticky="w", padx=5, pady=5)

        entry = ttk.Entry(
            frame,
            textvariable=var,
            width=35
        )

        # Password は伏字にする
        if "password" in key.lower():
            entry.config(show="*")

        entry.grid(
            row=row,
            column=1,
            sticky="ew",
            padx=5,
            pady=5
        )


# ===== config 保存 =====

def save_config():

    global config

    new_config = {}

    for key, var in entries.items():

        value = var.get()

        # 元のデータ型を維持
        original = config[key]

        if isinstance(original, int) and not isinstance(original, bool):
            value = int(value)

        elif isinstance(original, float):
            value = float(value)

        elif isinstance(original, bool):
            value = value.lower() in ("true", "1", "yes")

        new_config[key] = value

    with open(CONFIG_FILE, "w", encoding="utf-8") as f:
        json.dump(
            new_config,
            f,
            ensure_ascii=False,
            indent=4
        )

    config = new_config


# ===== 実行 =====

def run_program():

    try:
        save_config()

    except ValueError as e:
        messagebox.showerror("設定エラー", str(e))
        return

    run_button.config(state="disabled")
    status.set("実行中...")

    output.delete("1.0", tk.END)

    def worker():

        try:
            result = subprocess.run(
                [
                    sys.executable,
                    str(SCRIPT_FILE)
                ],
                cwd=BASE_DIR,
                capture_output=True,
                text=True,
                encoding="utf-8"
            )

            root.after(
                0,
                lambda: show_result(result)
            )

        except Exception as e:

            root.after(
                0,
                lambda: show_error(str(e))
            )

    threading.Thread(
        target=worker,
        daemon=True
    ).start()


# ===== 結果表示 =====

def show_result(result):

    output.insert(tk.END, result.stdout)

    if result.stderr:
        output.insert(tk.END, result.stderr)

    if result.returncode == 0:
        status.set("正常終了")
    else:
        status.set(f"エラー終了 (code={result.returncode})")

    run_button.config(state="normal")


def show_error(error):

    messagebox.showerror("実行エラー", error)

    status.set("エラー")
    run_button.config(state="normal")


# ===== GUI =====

root = tk.Tk()
root.title("ランキング作成")
root.geometry("550x450")

frame = ttk.Frame(root, padding=15)
frame.pack(fill="x")

# 起動時に config を読み込む
try:
    load_config()

except Exception as e:
    messagebox.showerror("Config Error", str(e))
    root.destroy()
    raise SystemExit(1)

frame.columnconfigure(1, weight=1)

# 実行ボタン
run_button = ttk.Button(
    root,
    text="保存して実行",
    command=run_program
)
run_button.pack(pady=10)

# ステータス
status = tk.StringVar(value="待機中")

ttk.Label(
    root,
    textvariable=status
).pack()

# 実行結果
output = tk.Text(root, height=12)
output.pack(
    fill="both",
    expand=True,
    padx=15,
    pady=10
)

root.mainloop()
