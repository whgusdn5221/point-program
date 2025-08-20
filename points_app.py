# points_app.py
import sqlite3
from contextlib import contextmanager
from datetime import datetime
from pathlib import Path
import json
import os

# ─────────────────────────────────────────────────────────────
# 앱 데이터 디렉토리 (DB, 설정 저장)
APP_DIR = Path(os.getenv("LOCALAPPDATA", Path.home() / "AppData/Local")) / "PointsApp"
APP_DIR.mkdir(parents=True, exist_ok=True)
CONFIG_PATH = APP_DIR / "config.json"
DB_PATH = APP_DIR / "points.db"

# 기본 저장 폴더 (사용자가 선택 취소 시 폴백)
FALLBACK_SAVE_DIR = Path.home() / "Desktop" / "point"

# 런타임 저장 폴더(시작 시 로드/선택)
SAVE_DIR: Path | None = None
# ─────────────────────────────────────────────────────────────

# GUI 폴더 선택
def choose_save_dir_gui() -> Path | None:
    try:
        import tkinter as tk
        from tkinter import filedialog
        root = tk.Tk()
        root.withdraw()
        path_str = filedialog.askdirectory(title="엑셀 저장 폴더를 선택하세요")
        root.destroy()
        if not path_str:
            return None
        p = Path(path_str)
        p.mkdir(parents=True, exist_ok=True)
        return p
    except Exception:
        return None

def load_save_dir_from_config() -> Path | None:
    if CONFIG_PATH.exists():
        try:
            data = json.loads(CONFIG_PATH.read_text(encoding="utf-8"))
            if isinstance(data, dict) and "save_dir" in data:
                p = Path(data["save_dir"])
                p.mkdir(parents=True, exist_ok=True)
                return p
        except Exception:
            pass
    return None

def persist_save_dir(p: Path):
    CONFIG_PATH.write_text(json.dumps({"save_dir": str(p)}, ensure_ascii=False, indent=2), encoding="utf-8")

def ensure_save_dir_ready() -> Path:
    """앱 시작 시 호출: 저장 폴더를 설정/로드하고 존재 보장"""
    global SAVE_DIR
    # 1) 설정에서 로드
    p = load_save_dir_from_config()
    if p:
        SAVE_DIR = p
        return SAVE_DIR
    # 2) 사용자에게 GUI로 선택 요청
    p = choose_save_dir_gui()
    if p is None:
        # 3) 폴백
        p = FALLBACK_SAVE_DIR
        p.mkdir(parents=True, exist_ok=True)
    persist_save_dir(p)
    SAVE_DIR = p
    return SAVE_DIR

# ─────────────────────────────────────────────────────────────
@contextmanager
def db():
    conn = sqlite3.connect(DB_PATH)
    conn.execute("PRAGMA foreign_keys = ON;")
    try:
        yield conn
        conn.commit()
    except:
        conn.rollback()
        raise
    finally:
        conn.close()

SCHEMA = """
CREATE TABLE IF NOT EXISTS users (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    name TEXT UNIQUE NOT NULL
);

CREATE TABLE IF NOT EXISTS items (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    name TEXT UNIQUE NOT NULL,
    price INTEGER NOT NULL CHECK (price >= 0)
);

CREATE TABLE IF NOT EXISTS transactions (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    user_id INTEGER NOT NULL,
    delta INTEGER NOT NULL,                    -- +적립 / -차감
    reason TEXT NOT NULL,
    created_at TEXT NOT NULL,                  -- ISO timestamp
    FOREIGN KEY (user_id) REFERENCES users(id) ON DELETE CASCADE
);
"""

def init_db():
    with db() as conn:
        conn.executescript(SCHEMA)

def now_iso():
    return datetime.now().isoformat(timespec="seconds")

def to_date(ts: str) -> str:
    return ts[:10] if ts else ""

def today_date() -> str:
    return datetime.now().date().isoformat()

# ---------- Core Operations ----------
def create_user(name: str):
    with db() as conn:
        conn.execute("INSERT INTO users(name) VALUES (?)", (name,))

def get_user_id(name: str):
    with db() as conn:
        row = conn.execute("SELECT id FROM users WHERE name = ?", (name,)).fetchone()
        return row[0] if row else None

def list_users():
    with db() as conn:
        return conn.execute("SELECT id, name FROM users ORDER BY id").fetchall()

def balance(user_id: int) -> int:
    with db() as conn:
        row = conn.execute("SELECT COALESCE(SUM(delta), 0) FROM transactions WHERE user_id = ?", (user_id,)).fetchone()
        return int(row[0] or 0)

def add_item(name: str, price: int):
    with db() as conn:
        conn.execute("INSERT INTO items(name, price) VALUES (?, ?)", (name, price))

def list_items():
    with db() as conn:
        return conn.execute("SELECT id, name, price FROM items ORDER BY id").fetchall()

def delete_item(item_id: int):
    with db() as conn:
        conn.execute("DELETE FROM items WHERE id = ?", (item_id,))

def earn_points(user_id: int, amount: int, reason: str):
    if amount <= 0:
        raise ValueError("적립 포인트는 양수여야 합니다.")
    with db() as conn:
        conn.execute(
            "INSERT INTO transactions(user_id, delta, reason, created_at) VALUES (?, ?, ?, ?)",
            (user_id, amount, reason, now_iso())
        )

def spend_points(user_id: int, amount: int, reason: str):
    if amount <= 0:
        raise ValueError("차감 포인트는 양수여야 합니다.")
    with db() as conn:
        cur_bal = balance(user_id)
        if cur_bal < amount:
            raise ValueError(f"잔액 부족: 현재 {cur_bal}p, 필요 {amount}p")
        conn.execute(
            "INSERT INTO transactions(user_id, delta, reason, created_at) VALUES (?, ?, ?, ?)",
            (user_id, -amount, reason, now_iso())
        )

def buy_item(user_id: int, item_id: int):
    with db() as conn:
        row = conn.execute("SELECT name, price FROM items WHERE id = ?", (item_id,)).fetchone()
        if not row:
            raise ValueError("해당 아이템이 존재하지 않습니다.")
        item_name, price = row
        cur_bal = balance(user_id)
        if cur_bal < price:
            raise ValueError(f"잔액 부족: 현재 {cur_bal}p, 필요 {price}p")
        conn.execute(
            "INSERT INTO transactions(user_id, delta, reason, created_at) VALUES (?, ?, ?, ?)",
            (user_id, -price, f"아이템 구매: {item_name}", now_iso())
        )

# ---------- Export: XLSX (개인/전체 내역, 잔액 현황) ----------
def export_user_history_xlsx(user_id: int, filepath: Path | None = None) -> Path:
    if SAVE_DIR is None:
        raise RuntimeError("SAVE_DIR가 초기화되지 않았습니다.")
    SAVE_DIR.mkdir(parents=True, exist_ok=True)

    try:
        import pandas as pd
    except ImportError:
        raise RuntimeError("pandas가 설치되어 있지 않습니다. PowerShell에서 'py -m pip install pandas openpyxl' 실행 후 재시도하세요.")

    with db() as conn:
        user = conn.execute("SELECT name FROM users WHERE id = ?", (user_id,)).fetchone()
        if not user:
            raise ValueError("존재하지 않는 사용자 ID입니다.")
        username = user[0]
        rows = conn.execute("""
            SELECT delta, reason, created_at
            FROM transactions
            WHERE user_id = ?
            ORDER BY id
        """, (user_id,)).fetchall()

    safe_name = username.replace(" ", "_")
    path = filepath or (SAVE_DIR / f"{safe_name}_history.xlsx")

    df = pd.DataFrame(rows, columns=["점수(+/-)", "사유", "일시"])
    if not df.empty:
        df["일시"] = df["일시"].map(to_date)
    df.insert(0, "학생 이름", username)

    # 현재 포인트 총계 행 추가
    total = balance(user_id)
    df.loc[len(df)] = ["", total, "현재 포인트 총계", ""]

    df.to_excel(path, index=False)
    return path

def export_all_transactions_xlsx(filepath: Path | None = None) -> Path:
    if SAVE_DIR is None:
        raise RuntimeError("SAVE_DIR가 초기화되지 않았습니다.")
    SAVE_DIR.mkdir(parents=True, exist_ok=True)

    try:
        import pandas as pd
    except ImportError:
        raise RuntimeError("pandas가 설치되어 있지 않습니다. PowerShell에서 'py -m pip install pandas openpyxl' 실행 후 재시도하세요.")

    with db() as conn:
        rows = conn.execute("""
            SELECT u.name AS user_name,
                   t.delta, t.reason, t.created_at
            FROM transactions t
            JOIN users u ON u.id = t.user_id
            ORDER BY t.id
        """).fetchall()

    path = filepath or (SAVE_DIR / "all_history.xlsx")
    df = pd.DataFrame(rows, columns=["학생 이름", "점수(+/-)", "사유", "일시"])
    if not df.empty:
        df["일시"] = df["일시"].map(to_date)
    df.to_excel(path, index=False)
    return path

def export_balances_xlsx(filepath: Path | None = None) -> Path:
    if SAVE_DIR is None:
        raise RuntimeError("SAVE_DIR가 초기화되지 않았습니다.")
    SAVE_DIR.mkdir(parents=True, exist_ok=True)

    try:
        import pandas as pd
    except ImportError:
        raise RuntimeError("pandas가 설치되어 있지 않습니다. PowerShell에서 'py -m pip install pandas openpyxl' 실행 후 재시도하세요.")

    with db() as conn:
        rows = conn.execute("""
            SELECT u.name AS user_name, COALESCE(SUM(t.delta), 0) AS balance
            FROM users u
            LEFT JOIN transactions t ON t.user_id = u.id
            GROUP BY u.id, u.name
            ORDER BY u.name COLLATE NOCASE
        """).fetchall()

    path = filepath or (SAVE_DIR / "전체 포인트 현황.xlsx")
    df = pd.DataFrame(rows, columns=["학생 이름", "현재 잔액"])
    df["현재 잔액"] = df["현재 잔액"].astype(int)
    df.to_excel(path, index=False)
    return path

# ---------- CLI ----------
def pick_user() -> int | None:
    users = list_users()
    if not users:
        print("등록된 사용자가 없습니다. 먼저 사용자 생성하세요.")
        return None
    print("\n[사용자 목록]")
    for uid, name in users:
        print(f"- {uid}: {name}")
    try:
        return int(input("→ 사용자 ID 입력: ").strip())
    except:
        print("잘못된 입력입니다.")
        return None

def main_menu():
    print(f"""
==============================
   포인트 관리 프로그램 v1
==============================
저장 폴더: {SAVE_DIR}
1) 사용자 생성
2) 사용자 목록
3) 포인트 적립(+)
4) 포인트 차감(-)
5) 아이템 등록
6) 아이템 목록
7) 아이템 삭제
8) 아이템 구매
9) 잔액 조회
10) (XLSX) 사용자 거래 내역 내보내기
11) (XLSX) 전체 거래 내역 내보내기
12) (XLSX) 전체 포인트 잔액 현황 내보내기
13) 저장 폴더 변경(창 열기)
0) 종료
""")

def main():
    # 1) 저장 폴더 준비(설정 로드 → 없으면 GUI로 선택)
    ensure_save_dir_ready()
    # 2) DB 준비
    init_db()

    while True:
        main_menu()
        choice = input("메뉴 선택: ").strip()
        try:
            if choice == "1":
                name = input("새 사용자 이름: ").strip()
                create_user(name)
                print(f"✅ 사용자 생성: {name}")

            elif choice == "2":
                users = list_users()
                if not users:
                    print("사용자 없음.")
                else:
                    for uid, name in users:
                        print(f"- {uid}: {name}")

            elif choice == "3":
                uid = pick_user()
                if not uid: continue
                amt = int(input("적립 포인트(+): ").strip())
                reason = input("사유: ").strip()
                earn_points(uid, amt, reason)
                print(f"✅ +{amt}p 적립 완료 (사유: {reason})")

            elif choice == "4":
                uid = pick_user()
                if not uid: continue
                amt = int(input("차감 포인트(-): ").strip())
                reason = input("사유: ").strip()
                spend_points(uid, amt, reason)
                print(f"✅ -{amt}p 차감 완료 (사유: {reason})")

            elif choice == "5":
                name = input("아이템 이름: ").strip()
                price = int(input("가격(p): ").strip())
                add_item(name, price)
                print(f"✅ 아이템 등록: {name} ({price}p)")

            elif choice == "6":
                items = list_items()
                if not items:
                    print("아이템 없음.")
                else:
                    for iid, name, price in items:
                        print(f"- {iid}: {name} ({price}p)")

            elif choice == "7":
                items = list_items()
                if not items:
                    print("아이템 없음.")
                    continue
                for iid, name, price in items:
                    print(f"- {iid}: {name} ({price}p)")
                iid = int(input("삭제할 아이템 ID: ").strip())
                delete_item(iid)
                print("✅ 아이템 삭제 완료")

            elif choice == "8":
                uid = pick_user()
                if not uid: continue
                items = list_items()
                if not items:
                    print("아이템 없음. 먼저 등록하세요.")
                    continue
                for iid, name, price in items:
                    print(f"- {iid}: {name} ({price}p)")
                iid = int(input("구매할 아이템 ID: ").strip())
                buy_item(uid, iid)
                print("✅ 구매 완료")

            elif choice == "9":
                uid = pick_user()
                if not uid: continue
                bal = balance(uid)
                print(f"💰 현재 잔액: {bal}p")

            elif choice == "10":
                uid = pick_user()
                if not uid: continue
                saved = export_user_history_xlsx(uid)
                print(f"✅ XLSX 저장 완료(개인 내역): {saved}")

            elif choice == "11":
                saved = export_all_transactions_xlsx()
                print(f"✅ XLSX 저장 완료(전체 내역): {saved}")

            elif choice == "12":
                saved = export_balances_xlsx()
                print(f"✅ XLSX 저장 완료(전체 잔액 현황): {saved}")

            elif choice == "13":
                # 저장 폴더 변경(창 열기)
                new_dir = choose_save_dir_gui()
                if new_dir is None:
                    print("ℹ 저장 폴더 변경이 취소되었습니다.")
                else:
                    persist_save_dir(new_dir)
                    globals()["SAVE_DIR"] = new_dir
                    print(f"✅ 저장 폴더가 변경되었습니다: {SAVE_DIR}")

            elif choice == "0":
                print("안녕히 가세요!")
                break

            else:
                print("메뉴를 다시 선택해주세요.")

        except Exception as e:
            print(f"⚠ 오류: {e}")

if __name__ == "__main__":
    main()
