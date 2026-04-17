# PicNa_qt.py
# GUI rebuilt with PySide6 and qdarktheme.
# Export updated: "التفاصيل" sheet includes all item columns + per-place withdrawal sums (zero if none).
# Also exports "محصلة حسب مكان السحب" summary sheet.
# Requirements: PySide6, qdarktheme, pillow, pandas, qrcode, openpyxl (recommended)
# Run: python PicNa_qt.py

import sys
import os
import sqlite3
import hashlib
import shutil
import traceback
from datetime import datetime

from PySide6 import QtCore, QtGui, QtWidgets
import qdarktheme
from PIL import Image, ImageQt
import pandas as pd
import qrcode

DB_FILE = "mnkalajey.db"
IMAGE_DIR = "images"
BARCODE_DIR = "barcodes"
PLACEHOLDER_PATH = "placeholder.png"

ALLOWED_PLACES = [
    "ندوة الخميس",
    "ندوة اليرموك",
    "صيدلية اليرموك",
    "مسبح اليرموك",
    "دكتور الأسنان"
]

if not os.path.exists(IMAGE_DIR):
    os.makedirs(IMAGE_DIR)
if not os.path.exists(BARCODE_DIR):
    os.makedirs(BARCODE_DIR)

def db_connect():
    return sqlite3.connect(DB_FILE)

def hash_password(password):
    return hashlib.sha256(password.encode('utf-8')).hexdigest()

def safe_int(val, default=0):
    try:
        if val is None:
            return default
        return int(float(str(val).replace(",", ".").strip()))
    except Exception:
        return default

# --- Database initialization and helpers ---
def ensure_items_columns():
    with db_connect() as conn:
        c = conn.cursor()
        c.execute("PRAGMA table_info(items)")
        existing = [r[1] for r in c.fetchall()]
        needed = {
            'father_name': 'TEXT',
            'mother_name': 'TEXT',
            'arrival_date': 'TEXT',
            'transfer_date': 'TEXT',
            'camp_name': 'TEXT',
            'break_value': 'INTEGER',
            'remaining_debt': 'INTEGER'
        }
        for col, coltype in needed.items():
            if col not in existing:
                c.execute(f"ALTER TABLE items ADD COLUMN {col} {coltype}")
        conn.commit()

def ensure_withdrawals_columns():
    with db_connect() as conn:
        c = conn.cursor()
        c.execute("PRAGMA table_info(withdrawals)")
        existing = [r[1] for r in c.fetchall()]
        if 'place' not in existing:
            c.execute("ALTER TABLE withdrawals ADD COLUMN place TEXT")
        conn.commit()

def table_columns(table_name):
    with db_connect() as conn:
        c = conn.cursor()
        try:
            c.execute(f"PRAGMA table_info({table_name})")
            return [r[1] for r in c.fetchall()]
        except Exception:
            return []

def db_init():
    with db_connect() as conn:
        c = conn.cursor()
        c.execute("""
            CREATE TABLE IF NOT EXISTS items (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                code TEXT UNIQUE,
                name TEXT NOT NULL,
                father_name TEXT,
                mother_name TEXT,
                arrival_date TEXT,
                transfer_date TEXT,
                camp_name TEXT,
                break_value INTEGER,
                max_debt INTEGER,
                remaining_debt INTEGER,
                image_path TEXT
            )
        """)
        c.execute("""
            CREATE TABLE IF NOT EXISTS withdrawals (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                item_id INTEGER,
                amount INTEGER,
                date TEXT,
                note TEXT,
                place TEXT,
                FOREIGN KEY(item_id) REFERENCES items(id) ON DELETE CASCADE
            )
        """)
        c.execute("""
            CREATE TABLE IF NOT EXISTS settings (
                key TEXT PRIMARY KEY,
                value TEXT
            )
        """)
        conn.commit()
    ensure_items_columns()
    ensure_withdrawals_columns()
    # default settings if missing
    with db_connect() as conn:
        c = conn.cursor()
        def ensure_key(k, default):
            c.execute("SELECT value FROM settings WHERE key=?", (k,))
            if not c.fetchone():
                c.execute("INSERT INTO settings (key, value) VALUES (?, ?)", (k, hash_password(default)))
        ensure_key('password_hash', 'admin')
        ensure_key('delete_item_password_hash', 'admindel')
        ensure_key('reset_all_password_hash', 'adminreset')
        ensure_key('master_password_hash', 'adminmaster')
        conn.commit()
    recalc_all_remaining()

def get_all_items():
    with db_connect() as conn:
        c = conn.cursor()
        c.execute("SELECT id, code, name FROM items ORDER BY id DESC")
        return c.fetchall()

def get_item_full(item_id):
    with db_connect() as conn:
        conn.row_factory = sqlite3.Row
        c = conn.cursor()
        c.execute("SELECT * FROM items WHERE id=?", (item_id,))
        row = c.fetchone()
        return dict(row) if row else None

def get_withdrawals(item_id):
    with db_connect() as conn:
        c = conn.cursor()
        c.execute("SELECT id, amount, date, note, place FROM withdrawals WHERE item_id=? ORDER BY id DESC", (item_id,))
        return c.fetchall()

def get_item_withdrawn_total(item_id):
    with db_connect() as conn:
        c = conn.cursor()
        c.execute("SELECT SUM(amount) FROM withdrawals WHERE item_id=?", (item_id,))
        r = c.fetchone()
        return safe_int(r[0]) if r and r[0] is not None else 0

def recalc_remaining(item_id):
    try:
        with db_connect() as conn:
            c = conn.cursor()
            c.execute("SELECT COALESCE(max_debt,0), COALESCE(break_value,0) FROM items WHERE id=?", (item_id,))
            r = c.fetchone()
            if not r:
                return
            max_debt = safe_int(r[0])
            break_value = safe_int(r[1])
            c.execute("SELECT COALESCE(SUM(amount),0) FROM withdrawals WHERE item_id=?", (item_id,))
            s = c.fetchone()
            total_withdrawn = safe_int(s[0]) if s and s[0] is not None else 0
            remaining = max_debt - break_value - total_withdrawn
            if remaining < 0:
                remaining = 0
            c.execute("UPDATE items SET remaining_debt=? WHERE id=?", (remaining, item_id))
            conn.commit()
    except Exception:
        traceback.print_exc()

def recalc_all_remaining():
    try:
        with db_connect() as conn:
            c = conn.cursor()
            c.execute("SELECT id FROM items")
            ids = [r[0] for r in c.fetchall()]
        for _id in ids:
            recalc_remaining(_id)
    except Exception:
        traceback.print_exc()

def insert_withdrawal(item_id, amount, note, place):
    try:
        amount = safe_int(amount)
        with db_connect() as conn:
            c = conn.cursor()
            c.execute("INSERT INTO withdrawals (item_id, amount, date, note, place) VALUES (?, ?, ?, ?, ?)",
                      (item_id, amount, datetime.now().strftime("%Y-%m-%d"), note, place))
            c.execute("SELECT COALESCE(SUM(amount),0) FROM withdrawals WHERE item_id=?", (item_id,))
            total = safe_int(c.fetchone()[0])
            c.execute("SELECT COALESCE(max_debt,0), COALESCE(break_value,0) FROM items WHERE id=?", (item_id,))
            r = c.fetchone()
            max_debt = safe_int(r[0]) if r else 0
            break_value = safe_int(r[1]) if r else 0
            remaining = max_debt - break_value - total
            if remaining < 0:
                remaining = 0
            c.execute("UPDATE items SET remaining_debt=? WHERE id=?", (remaining, item_id))
            conn.commit()
        print(f"[DB] insert_withdrawal: item_id={item_id} amount={amount} place={place} remaining={remaining}")
        return True
    except Exception:
        traceback.print_exc()
        return False

def update_withdrawal(withdrawal_id, new_amount, new_note, new_place):
    try:
        new_amount = safe_int(new_amount)
        with db_connect() as conn:
            c = conn.cursor()
            c.execute("UPDATE withdrawals SET amount=?, note=?, place=? WHERE id=?", (new_amount, new_note, new_place, withdrawal_id))
            c.execute("SELECT item_id FROM withdrawals WHERE id=?", (withdrawal_id,))
            r = c.fetchone()
            if r:
                item_id = r[0]
                c.execute("SELECT COALESCE(SUM(amount),0) FROM withdrawals WHERE item_id=?", (item_id,))
                total = safe_int(c.fetchone()[0])
                c.execute("SELECT COALESCE(max_debt,0), COALESCE(break_value,0) FROM items WHERE id=?", (item_id,))
                rr = c.fetchone()
                max_debt = safe_int(rr[0]) if rr else 0
                break_value = safe_int(rr[1]) if rr else 0
                remaining = max_debt - break_value - total
                if remaining < 0:
                    remaining = 0
                c.execute("UPDATE items SET remaining_debt=? WHERE id=?", (remaining, item_id))
            conn.commit()
        print(f"[DB] update_withdrawal: id={withdrawal_id} new_amount={new_amount} new_place={new_place}")
        return True
    except Exception:
        traceback.print_exc()
        return False

def add_item(code, name, max_debt, img_src_path, father_name='', mother_name='', arrival_date='', transfer_date='', camp_name='', break_value=0):
    img_dest_path = ""
    arrival_date = arrival_date[:10]
    transfer_date = transfer_date[:10]
    max_debt = safe_int(max_debt)
    break_value = safe_int(break_value)
    if img_src_path:
        ext = os.path.splitext(img_src_path)[-1]
        img_dest_path = os.path.join(IMAGE_DIR, f"{code}{ext}")
        try:
            if img_src_path != img_dest_path:
                shutil.copy(img_src_path, img_dest_path)
        except Exception:
            img_dest_path = ""
    remaining = max_debt - break_value
    if remaining < 0:
        remaining = 0
    with db_connect() as conn:
        c = conn.cursor()
        c.execute("""INSERT INTO items 
            (code, name, father_name, mother_name, arrival_date, transfer_date, camp_name, break_value, max_debt, remaining_debt, image_path)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
                  (code, name, father_name, mother_name, arrival_date, transfer_date, camp_name, break_value, max_debt, remaining, img_dest_path))
        conn.commit()

def update_item(item_id, code, name, max_debt, img_src_path, father_name='', mother_name='', arrival_date='', transfer_date='', camp_name='', break_value=0):
    img_dest_path = None
    arrival_date = arrival_date[:10]
    transfer_date = transfer_date[:10]
    max_debt = safe_int(max_debt)
    break_value = safe_int(break_value)
    with db_connect() as conn:
        c = conn.cursor()
        c.execute("SELECT image_path FROM items WHERE id=?", (item_id,))
        old = c.fetchone()
        old_img = old[0] if old else ""
        img_dest_path = old_img
        if img_src_path:
            ext = os.path.splitext(img_src_path)[-1]
            img_dest_path = os.path.join(IMAGE_DIR, f"{code}{ext}")
            try:
                if img_src_path != img_dest_path:
                    shutil.copy(img_src_path, img_dest_path)
            except Exception:
                img_dest_path = old_img
        else:
            if old_img and os.path.exists(old_img):
                old_ext = os.path.splitext(old_img)[-1]
                new_path = os.path.join(IMAGE_DIR, f"{code}{old_ext}")
                try:
                    if os.path.abspath(old_img) != os.path.abspath(new_path):
                        shutil.move(old_img, new_path)
                    img_dest_path = new_path
                except Exception:
                    img_dest_path = old_img
        c.execute("""UPDATE items SET code=?, name=?, father_name=?, mother_name=?, arrival_date=?, transfer_date=?, camp_name=?, break_value=?, max_debt=?, image_path=? WHERE id=?""",
                  (code, name, father_name, mother_name, arrival_date, transfer_date, camp_name, break_value, max_debt, img_dest_path, item_id))
        conn.commit()
    recalc_remaining(item_id)

def delete_item(item_id):
    with db_connect() as conn:
        c = conn.cursor()
        c.execute("SELECT image_path FROM items WHERE id=?", (item_id,))
        row = c.fetchone()
        if row and row[0] and os.path.exists(row[0]):
            try:
                os.remove(row[0])
            except Exception:
                pass
        c.execute("DELETE FROM items WHERE id=?", (item_id,))
        c.execute("DELETE FROM withdrawals WHERE item_id=?", (item_id,))
        conn.commit()

def import_items_from_excel(path):
    df = pd.read_excel(path)
    with db_connect() as conn:
        c = conn.cursor()
        for _, row in df.iterrows():
            code = str(row.get('كود العنصر', row.get('code') or '')).strip()
            name = str(row.get('الاسم الكامل', row.get('name') or '')).strip()
            if not code and not name:
                continue
            item_id = None
            if code:
                c.execute("SELECT id FROM items WHERE code=?", (code,))
                r = c.fetchone()
                if r:
                    item_id = r[0]
            if not item_id and name:
                c.execute("SELECT id FROM items WHERE name=?", (name,))
                r = c.fetchone()
                if r:
                    item_id = r[0]
            father = row.get('اسم الأب', row.get('father_name', ''))
            mother = row.get('اسم الأم', row.get('mother_name', ''))
            arrival = str(row.get('تاريخ الوصول', row.get('arrival_date', '')))[:10]
            transfer = str(row.get('تاريخ النقل للمعسكر', row.get('transfer_date', '')))[:10]
            camp_name = row.get('اسم المعسكر', row.get('camp_name', '')) or ''
            max_debt = safe_int(row.get('مبلغ الدين الكلي', row.get('max_debt', 0)))
            break_value = safe_int(row.get('قيمة الكسر', row.get('break_value', 0)))
            img_path = str(row.get('مسار الصورة', row.get('image_path', '')) or '')
            img_dest_path = ""
            if img_path and os.path.exists(img_path):
                ext = os.path.splitext(img_path)[-1]
                img_dest_path = os.path.join(IMAGE_DIR, f"{code}{ext}" if code else os.path.basename(img_path))
                if img_path != img_dest_path:
                    try:
                        shutil.copy(img_path, img_dest_path)
                    except Exception:
                        img_dest_path = ""
            if item_id:
                existing_item = get_item_full(item_id)
                set_stmt = []
                params = []
                if (not existing_item.get('name') or existing_item.get('name') == '') and name:
                    set_stmt.append("name=?"); params.append(name)
                if (not existing_item.get('father_name') or existing_item.get('father_name') == '') and father:
                    set_stmt.append("father_name=?"); params.append(father)
                if (not existing_item.get('mother_name') or existing_item.get('mother_name') == '') and mother:
                    set_stmt.append("mother_name=?"); params.append(mother)
                if (not existing_item.get('arrival_date') or existing_item.get('arrival_date') == '') and arrival:
                    set_stmt.append("arrival_date=?"); params.append(arrival)
                if (not existing_item.get('transfer_date') or existing_item.get('transfer_date') == '') and transfer:
                    set_stmt.append("transfer_date=?"); params.append(transfer)
                if (not existing_item.get('camp_name') or existing_item.get('camp_name') == '') and camp_name:
                    set_stmt.append("camp_name=?"); params.append(camp_name)
                if (('break_value' not in existing_item or existing_item.get('break_value') is None or existing_item.get('break_value') == 0) and break_value):
                    set_stmt.append("break_value=?"); params.append(break_value)
                if (('max_debt' not in existing_item or existing_item.get('max_debt') is None or existing_item.get('max_debt') == 0) and max_debt):
                    set_stmt.append("max_debt=?"); params.append(max_debt)
                if img_dest_path and (not existing_item.get('image_path') or existing_item.get('image_path') == ''):
                    set_stmt.append("image_path=?"); params.append(img_dest_path)
                if set_stmt:
                    params.append(item_id)
                    c.execute(f"UPDATE items SET {', '.join(set_stmt)} WHERE id=?", params)
                    conn.commit()
                    recalc_remaining(item_id)
            else:
                if not code:
                    code = f"NC{int(datetime.now().timestamp())}"
                c.execute("SELECT id FROM items WHERE code=?", (code,))
                if c.fetchone():
                    continue
                remaining = max_debt - break_value
                if remaining < 0:
                    remaining = 0
                c.execute("""INSERT INTO items 
                (code, name, father_name, mother_name, arrival_date, transfer_date, camp_name, break_value, max_debt, remaining_debt, image_path)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
                          (code, name, father or '', mother or '', arrival, transfer, camp_name or '', break_value, max_debt, remaining, img_dest_path or ''))
                conn.commit()

def export_withdrawals_to_excel(path):
    """
    Exports:
    - Sheet "التفاصيل": full item columns + per-place withdrawal sums (one column per ALLOWED_PLACES),
      'المبلغ المسحوب' (sum across places) and 'المبلغ المتبقي' (max_debt - break_value - المبلغ المسحوب).
      For missing columns or missing data, fills with sensible defaults ('' or 0).
    - Sheet "محصلة حسب مكان السحب": summary (total amount) per 'place' across all items, includes ALLOWED_PLACES with zero if none.
    """
    try:
        with db_connect() as conn:
            # Read items table into DataFrame (all columns)
            try:
                df_items = pd.read_sql("SELECT * FROM items", conn)
            except Exception:
                # fallback empty
                df_items = pd.DataFrame(columns=['id','code','name','father_name','mother_name','arrival_date','transfer_date','camp_name','break_value','max_debt','remaining_debt','image_path'])

            # Ensure expected item columns exist; if missing create them
            expected_item_cols = ['id','code','name','father_name','mother_name','arrival_date','transfer_date','camp_name','break_value','max_debt','remaining_debt','image_path']
            for col in expected_item_cols:
                if col not in df_items.columns:
                    if col == 'id':
                        df_items[col] = pd.Series(dtype='int64')
                    elif col in ('break_value','max_debt','remaining_debt'):
                        df_items[col] = 0
                    else:
                        df_items[col] = ''

            # Convert numeric columns
            for num in ('break_value','max_debt','remaining_debt'):
                df_items[num] = df_items[num].apply(lambda x: safe_int(x, 0))

            # Read withdrawals if exists
            c = conn.cursor()
            c.execute("SELECT name FROM sqlite_master WHERE type='table' AND name='withdrawals'")
            if c.fetchone():
                try:
                    df_with = pd.read_sql("SELECT * FROM withdrawals", conn)
                except Exception:
                    df_with = pd.DataFrame(columns=['id','item_id','amount','date','note','place'])
            else:
                df_with = pd.DataFrame(columns=['id','item_id','amount','date','note','place'])

            # Ensure withdrawals columns exist
            for col in ['id','item_id','amount','date','note','place']:
                if col not in df_with.columns:
                    if col in ('id','item_id','amount'):
                        df_with[col] = 0
                    else:
                        df_with[col] = ''

            # convert numeric
            df_with['amount'] = df_with['amount'].apply(lambda x: safe_int(x, 0))
            df_with['item_id'] = df_with['item_id'].apply(lambda x: safe_int(x, 0))

            # Pivot sums per item_id x place
            if not df_with.empty:
                # Normalize place values to str
                df_with['place'] = df_with['place'].fillna('').astype(str)
                pivot = df_with.pivot_table(index='item_id', columns='place', values='amount', aggfunc='sum', fill_value=0)
                # pivot may have '' column for empty place; keep it but we'll include regardless
                pivot = pivot.reset_index()
            else:
                pivot = pd.DataFrame(columns=['item_id'] + ALLOWED_PLACES)

            # Prepare per-place columns named e.g. "سحب - ندوة الخميس"
            per_place_cols = []
            # Build a DataFrame with item ids and per-place columns (ensuring all items present)
            df_places = pd.DataFrame({'item_id': df_items['id'].astype(int)})
            for place in ALLOWED_PLACES:
                col_name = f"سحب - {place}"
                per_place_cols.append(col_name)
                if place in pivot.columns:
                    df_places[col_name] = df_places['item_id'].map(pivot.set_index('item_id')[place]).fillna(0).astype(int)
                else:
                    # ensure column exists with zeros
                    df_places[col_name] = 0

            # Also handle any extra places that exist in DB but not in ALLOWED_PLACES:
            extra_places = [p for p in (pivot.columns.tolist() if 'item_id' in pivot.columns else pivot.columns.tolist()) if p != 'item_id' and p not in ALLOWED_PLACES]
            extra_place_cols = []
            for place in extra_places:
                col_name = f"سحب - {place}"
                extra_place_cols.append(col_name)
                df_places[col_name] = df_places['item_id'].map(pivot.set_index('item_id')[place]).fillna(0).astype(int)

            # Merge df_items with df_places on id/item_id
            df_export = df_items.copy()
            # Ensure id is int
            df_export['id'] = df_export['id'].apply(lambda x: safe_int(x, 0))
            # Align df_places order to df_export
            df_places = df_places.set_index('item_id').reindex(df_export['id']).fillna(0).reset_index()
            # Append place columns to df_export
            for col in df_places.columns:
                if col == 'item_id':
                    continue
                df_export[col] = df_places[col].apply(lambda x: safe_int(x, 0))

            # Compute 'المبلغ المسحوب' as sum of all place columns (both allowed and extra)
            place_column_names = [f"سحب - {p}" for p in ALLOWED_PLACES] + [f"سحب - {p}" for p in extra_places]
            # Ensure columns exist
            for ccol in place_column_names:
                if ccol not in df_export.columns:
                    df_export[ccol] = 0
            df_export['المبلغ المسحوب'] = df_export[place_column_names].sum(axis=1).apply(lambda x: safe_int(x, 0))

            # Ensure numeric fields exist and normalized
            df_export['قيمة السلفة'] = df_export.get('max_debt', 0).apply(lambda x: safe_int(x, 0))
            df_export['قيمة الكسر'] = df_export.get('break_value', 0).apply(lambda x: safe_int(x, 0))

            # Compute 'المبلغ المتبقي' = قيمة السلفة - قيمة الكسر - المبلغ المسحوب
            df_export['المبلغ المتبقي'] = (df_export['قيمة السلفة'] - df_export['قيمة الكسر'] - df_export['المبلغ المسحوب']).apply(lambda x: x if x >= 0 else 0)

            # Map/rename columns to Arabic friendly names for export, keeping all original DB columns as requested
            # We'll create an ordered export DataFrame with:
            # basic item columns (Arabic labels) + image path + numeric columns + per-place columns + المبلغ المسحوب + المبلغ المتبقي
            export_columns = []

            # Base mapping (if column missing, we already ensured defaults)
            export_columns += [
                ('code', 'كود العنصر'),
                ('name', 'الاسم الكامل'),
                ('father_name', 'اسم الأب'),
                ('mother_name', 'اسم الأم'),
                ('arrival_date', 'تاريخ الوصول'),
                ('transfer_date', 'تاريخ النقل للمعسكر'),
                ('camp_name', 'اسم المعسكر'),
                ('image_path', 'مسار الصورة'),
                ('قيمة السلفة', 'قيمة السلفة'),
                ('قيمة الكسر', 'قيمة الكسر'),
            ]

            # Start building final df in right order
            final_df = pd.DataFrame()
            for col, label in export_columns:
                if col in df_export.columns:
                    final_df[label] = df_export[col].astype(str).fillna('')
                else:
                    final_df[label] = ''

            # Add per-place columns
            for place in ALLOWED_PLACES:
                col_name = f"سحب - {place}"
                final_df[col_name] = df_export.get(col_name, 0).apply(lambda x: safe_int(x, 0))

            # Add extra place columns (if any)
            for place in extra_places:
                col_name = f"سحب - {place}"
                final_df[col_name] = df_export.get(col_name, 0).apply(lambda x: safe_int(x, 0))

            # Add total withdrawn and remaining
            final_df['المبلغ المسحوب'] = df_export['المبلغ المسحوب'].apply(lambda x: safe_int(x, 0))
            final_df['المبلغ المتبقي'] = df_export['المبلغ المتبقي'].apply(lambda x: safe_int(x, 0))

            # Optionally include the internal id and code at the end for reference
            final_df['id'] = df_export['id']

            # Prepare summary per place across all items
            # Use df_with to aggregate totals by place (ensure all ALLOWED_PLACES present)
            if df_with.empty:
                summary_rows = [{'مكان السحب': p, 'إجمالي المبلغ': 0} for p in ALLOWED_PLACES]
            else:
                summary = df_with.groupby(df_with['place'].fillna(''))['amount'].sum().to_dict()
                summary_rows = []
                for p in ALLOWED_PLACES:
                    summary_rows.append({'مكان السحب': p, 'إجمالي المبلغ': safe_int(summary.get(p, 0), 0)})
                # also include other places that exist in DB but not in allowed list
                for p, total in summary.items():
                    if p and p not in ALLOWED_PLACES:
                        summary_rows.append({'مكان السحب': p, 'إجمالي المبلغ': safe_int(total, 0)})
            df_place = pd.DataFrame(summary_rows)

            # Write to Excel with multiple sheets
            try:
                with pd.ExcelWriter(path, engine='openpyxl') as writer:
                    final_df.to_excel(writer, sheet_name='التفاصيل', index=False)
                    df_place.to_excel(writer, sheet_name='محصلة حسب مكان السحب', index=False)
            except Exception:
                with pd.ExcelWriter(path) as writer:
                    final_df.to_excel(writer, sheet_name='التفاصيل', index=False)
                    df_place.to_excel(writer, sheet_name='محصلة حسب مكان السحب', index=False)
    except Exception:
        traceback.print_exc()
        raise

# Password check/update functions
def check_password(password):
    with db_connect() as conn:
        c = conn.cursor()
        c.execute("SELECT value FROM settings WHERE key='password_hash'")
        row = c.fetchone()
        return row and (row[0] == hash_password(password))

def set_password(new_password):
    with db_connect() as conn:
        c = conn.cursor()
        c.execute("UPDATE settings SET value=? WHERE key='password_hash'", (hash_password(new_password),))
        conn.commit()

def check_delete_item_password(password):
    with db_connect() as conn:
        c = conn.cursor()
        c.execute("SELECT value FROM settings WHERE key='delete_item_password_hash'")
        row = c.fetchone()
        return row and (row[0] == hash_password(password))

def set_delete_item_password(new_password):
    with db_connect() as conn:
        c = conn.cursor()
        c.execute("UPDATE settings SET value=? WHERE key='delete_item_password_hash'", (hash_password(new_password),))
        conn.commit()

def check_reset_all_password(password):
    with db_connect() as conn:
        c = conn.cursor()
        c.execute("SELECT value FROM settings WHERE key='reset_all_password_hash'")
        row = c.fetchone()
        return row and (row[0] == hash_password(password))

def set_reset_all_password(new_password):
    with db_connect() as conn:
        c = conn.cursor()
        c.execute("UPDATE settings SET value=? WHERE key='reset_all_password_hash'", (hash_password(new_password),))
        conn.commit()

def check_master_password(password):
    with db_connect() as conn:
        c = conn.cursor()
        c.execute("SELECT value FROM settings WHERE key='master_password_hash'")
        row = c.fetchone()
        return row and (row[0] == hash_password(password))

def set_master_password(new_password):
    with db_connect() as conn:
        c = conn.cursor()
        c.execute("UPDATE settings SET value=? WHERE key='master_password_hash'", (hash_password(new_password),))
        conn.commit()

# --- Qt GUI helper for styling buttons ---
def adjust_hex_brightness(hex_color, percent):
    hex_color = hex_color.lstrip('#')
    r = int(hex_color[0:2], 16)
    g = int(hex_color[2:4], 16)
    b = int(hex_color[4:6], 16)
    def clamp(v): return max(0, min(255, int(v)))
    if percent >= 0:
        r = clamp(r + (255 - r) * percent)
        g = clamp(g + (255 - g) * percent)
        b = clamp(b + (255 - b) * percent)
    else:
        r = clamp(r * (1 + percent))
        g = clamp(g * (1 + percent))
        b = clamp(b * (1 + percent))
    return '#{:02x}{:02x}{:02x}'.format(r, g, b)

def style_button(btn: QtWidgets.QPushButton, color_hex: str):
    hover = adjust_hex_brightness(color_hex, 0.12)
    pressed = adjust_hex_brightness(color_hex, -0.12)
    btn.setStyleSheet(f"""
        QPushButton {{
            background-color: {color_hex};
            color: white;
            border: none;
            padding: 8px 14px;
            border-radius: 8px;
            font-weight: 700;
        }}
        QPushButton:hover {{
            background-color: {hover};
        }}
        QPushButton:pressed {{
            background-color: {pressed};
        }}
    """)
    btn.setCursor(QtGui.QCursor(QtCore.Qt.PointingHandCursor))

# --- Qt GUI classes (kept as before) ---
class AddEditItemDialog(QtWidgets.QDialog):
    def __init__(self, parent=None, item=None):
        super().__init__(parent)
        self.setWindowTitle("إضافة عنصر" if item is None else "تعديل العنصر")
        self.resize(700, 520)
        layout = QtWidgets.QVBoxLayout(self)

        form = QtWidgets.QFormLayout()
        self.code_edit = QtWidgets.QLineEdit()
        self.name_edit = QtWidgets.QLineEdit()
        self.father_edit = QtWidgets.QLineEdit()
        self.mother_edit = QtWidgets.QLineEdit()
        self.arrival_edit = QtWidgets.QLineEdit()
        self.transfer_edit = QtWidgets.QLineEdit()
        self.camp_edit = QtWidgets.QLineEdit()
        self.break_edit = QtWidgets.QLineEdit()
        self.max_debt_edit = QtWidgets.QLineEdit()
        self.img_path_edit = QtWidgets.QLineEdit()

        form.addRow("كود العنصر*", self.code_edit)
        form.addRow("الاسم الكامل*", self.name_edit)
        form.addRow("اسم الأب", self.father_edit)
        form.addRow("اسم الأم", self.mother_edit)
        form.addRow("تاريخ الوصول", self.arrival_edit)
        form.addRow("تاريخ النقل للمعسكر", self.transfer_edit)
        form.addRow("اسم المعسكر", self.camp_edit)
        form.addRow("قيمة الكسر", self.break_edit)
        form.addRow("قيمة السلفة*", self.max_debt_edit)
        img_row = QtWidgets.QHBoxLayout()
        img_row.addWidget(self.img_path_edit)
        browse_btn = QtWidgets.QPushButton("استعراض")
        browse_btn.clicked.connect(self.browse_image)
        style_button(browse_btn, "#17a2b8")  # info
        img_row.addWidget(browse_btn)
        form.addRow("تحميل صورة", img_row)

        layout.addLayout(form)

        btns = QtWidgets.QHBoxLayout()
        btns.addStretch()
        save_btn = QtWidgets.QPushButton("حفظ")
        style_button(save_btn, "#28a745")  # success
        save_btn.clicked.connect(self.accept)
        btns.addWidget(save_btn)
        cancel_btn = QtWidgets.QPushButton("إلغاء")
        style_button(cancel_btn, "#6c757d")  # gray
        cancel_btn.clicked.connect(self.reject)
        btns.addWidget(cancel_btn)
        layout.addLayout(btns)

        if item:
            self.code_edit.setText(str(item.get('code','')))
            self.name_edit.setText(str(item.get('name','')))
            self.father_edit.setText(str(item.get('father_name','')))
            self.mother_edit.setText(str(item.get('mother_name','')))
            self.arrival_edit.setText(str(item.get('arrival_date',''))[:10])
            self.transfer_edit.setText(str(item.get('transfer_date',''))[:10])
            self.camp_edit.setText(str(item.get('camp_name','')))
            self.break_edit.setText(str(item.get('break_value','') or '0'))
            self.max_debt_edit.setText(str(item.get('max_debt','') or '0'))
            self.img_path_edit.setText(str(item.get('image_path','') or ''))

    def browse_image(self):
        f, _ = QtWidgets.QFileDialog.getOpenFileName(self, "اختر صورة", "", "Images (*.png *.jpg *.jpeg)")
        if f:
            self.img_path_edit.setText(f)

    def get_data(self):
        return {
            'code': self.code_edit.text().strip(),
            'name': self.name_edit.text().strip(),
            'father': self.father_edit.text().strip(),
            'mother': self.mother_edit.text().strip(),
            'arrival': self.arrival_edit.text().strip()[:10],
            'transfer': self.transfer_edit.text().strip()[:10],
            'camp': self.camp_edit.text().strip(),
            'break_value': safe_int(self.break_edit.text().strip(), 0),
            'max_debt': safe_int(self.max_debt_edit.text().strip(), None),
            'image': self.img_path_edit.text().strip()
        }

class AddWithdrawalDialog(QtWidgets.QDialog):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("إضافة سحب")
        self.resize(840, 440)
        layout = QtWidgets.QVBoxLayout(self)

        form = QtWidgets.QFormLayout()
        self.amount_edit = QtWidgets.QLineEdit()
        self.place_combo = QtWidgets.QComboBox()
        self.place_combo.addItems(ALLOWED_PLACES)
        self.note_edit = QtWidgets.QLineEdit()

        form.addRow("المبلغ", self.amount_edit)
        form.addRow("مكان السحب (اجباري)", self.place_combo)
        form.addRow("ملاحظة", self.note_edit)

        layout.addLayout(form)

        btns = QtWidgets.QHBoxLayout()
        btns.addStretch()
        ok_btn = QtWidgets.QPushButton("تأكيد")
        style_button(ok_btn, "#28a745")
        ok_btn.clicked.connect(self.accept)
        btns.addWidget(ok_btn)
        cancel_btn = QtWidgets.QPushButton("إلغاء")
        style_button(cancel_btn, "#6c757d")
        cancel_btn.clicked.connect(self.reject)
        btns.addWidget(cancel_btn)
        layout.addLayout(btns)

    def get_data(self):
        return {
            'amount': self.amount_edit.text().strip(),
            'place': self.place_combo.currentText(),
            'note': self.note_edit.text().strip()
        }

class EditWithdrawalDialog(AddWithdrawalDialog):
    def __init__(self, parent=None, withdrawal=None):
        super().__init__(parent)
        self.setWindowTitle("تعديل السحب")
        if withdrawal:
            self.amount_edit.setText(str(withdrawal[1]))
            self.note_edit.setText(str(withdrawal[3] or ''))
            idx = ALLOWED_PLACES.index(withdrawal[4]) if (withdrawal[4] in ALLOWED_PLACES) else -1
            if idx >= 0:
                self.place_combo.setCurrentIndex(idx)

class MainWindow(QtWidgets.QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("برنامج الندوات ـ برمجة محمد نجيب قلعه جي ـ أبو نجيب ـ حاس 2026")
        self.resize(1200, 720)

        central = QtWidgets.QWidget()
        self.setCentralWidget(central)
        main_layout = QtWidgets.QHBoxLayout(central)

        # Left sidebar
        left = QtWidgets.QWidget()
        left_layout = QtWidgets.QVBoxLayout(left)
        search_lbl = QtWidgets.QLabel("بحث بالاسم أو الكود")
        left_layout.addWidget(search_lbl)
        self.search_edit = QtWidgets.QLineEdit()
        self.search_edit.textChanged.connect(self.search_items)
        left_layout.addWidget(self.search_edit)
        self.show_all_btn = QtWidgets.QPushButton("إظهار الكل")
        style_button(self.show_all_btn, "#28a745")
        self.show_all_btn.clicked.connect(self.reload_items)
        left_layout.addWidget(self.show_all_btn)
        left_layout.addWidget(QtWidgets.QLabel("قائمة العناصر"))
        self.items_list = QtWidgets.QListWidget()
        self.items_list.itemSelectionChanged.connect(self.on_select_item)
        left_layout.addWidget(self.items_list, stretch=1)

        imp_btn = QtWidgets.QPushButton("استيراد ملف إكسل")
        style_button(imp_btn, "#17a2b8")
        imp_btn.clicked.connect(self.import_from_excel)
        exp_btn = QtWidgets.QPushButton("تصدير ملف إكسل")
        style_button(exp_btn, "#17a2b8")
        exp_btn.clicked.connect(self.export_to_excel)
        left_layout.addWidget(imp_btn)
        left_layout.addWidget(exp_btn)

        main_layout.addWidget(left, 0)

        # Right area
        right = QtWidgets.QWidget()
        right_layout = QtWidgets.QVBoxLayout(right)

        # Top: item details and image
        top_widget = QtWidgets.QWidget()
        top_layout = QtWidgets.QHBoxLayout(top_widget)

        form_widget = QtWidgets.QWidget()
        form_layout = QtWidgets.QFormLayout(form_widget)
        self.code_disp = QtWidgets.QLineEdit(); self.code_disp.setReadOnly(True)
        self.name_disp = QtWidgets.QLineEdit(); self.name_disp.setReadOnly(True)
        self.father_disp = QtWidgets.QLineEdit(); self.father_disp.setReadOnly(True)
        self.mother_disp = QtWidgets.QLineEdit(); self.mother_disp.setReadOnly(True)
        self.arrival_disp = QtWidgets.QLineEdit(); self.arrival_disp.setReadOnly(True)
        self.transfer_disp = QtWidgets.QLineEdit(); self.transfer_disp.setReadOnly(True)
        self.max_debt_disp = QtWidgets.QLineEdit(); self.max_debt_disp.setReadOnly(True)
        self.break_disp = QtWidgets.QLineEdit(); self.break_disp.setReadOnly(True)
        self.remaining_disp = QtWidgets.QLineEdit(); self.remaining_disp.setReadOnly(True)

        form_layout.addRow("كود العنصر", self.code_disp)
        form_layout.addRow("الاسم الكامل", self.name_disp)
        form_layout.addRow("اسم الأب", self.father_disp)
        form_layout.addRow("اسم الأم", self.mother_disp)
        form_layout.addRow("تاريخ الوصول", self.arrival_disp)
        form_layout.addRow("تاريخ النقل للمعسكر", self.transfer_disp)
        form_layout.addRow("قيمة السلفة", self.max_debt_disp)
        form_layout.addRow("قيمة الكسر", self.break_disp)
        form_layout.addRow("المبلغ المتبقي", self.remaining_disp)

        top_layout.addWidget(form_widget, stretch=1)

        self.image_label = QtWidgets.QLabel()
        self.image_label.setFixedSize(220, 220)
        self.image_label.setAlignment(QtCore.Qt.AlignCenter)
        top_layout.addWidget(self.image_label)

        right_layout.addWidget(top_widget)

        # Buttons for item
        btns_widget = QtWidgets.QWidget()
        btns_layout = QtWidgets.QHBoxLayout(btns_widget)
        add_item_btn = QtWidgets.QPushButton("إضافة عنصر")
        style_button(add_item_btn, "#28a745")
        add_item_btn.clicked.connect(self.add_item)
        edit_item_btn = QtWidgets.QPushButton("تعديل عنصر")
        style_button(edit_item_btn, "#17a2b8")
        edit_item_btn.clicked.connect(self.edit_item)
        del_item_btn = QtWidgets.QPushButton("حذف عنصر")
        style_button(del_item_btn, "#c0392b")
        del_item_btn.clicked.connect(self.delete_item)
        barcode_btn = QtWidgets.QPushButton("تصدير بار كود")
        style_button(barcode_btn, "#0d6efd")
        barcode_btn.clicked.connect(self.export_barcode)

        btns_layout.addWidget(add_item_btn)
        btns_layout.addWidget(edit_item_btn)
        btns_layout.addWidget(del_item_btn)
        btns_layout.addWidget(barcode_btn)
        right_layout.addWidget(btns_widget)

        # Withdrawals table
        table_label = QtWidgets.QLabel("جدول سحوبات العنصر")
        right_layout.addWidget(table_label)
        self.withdraw_table = QtWidgets.QTableWidget(0, 4)
        self.withdraw_table.setHorizontalHeaderLabels(["المبلغ", "التاريخ", "الملاحظة", "مكان السحب"])
        self.withdraw_table.horizontalHeader().setSectionResizeMode(QtWidgets.QHeaderView.Stretch)
        right_layout.addWidget(self.withdraw_table, stretch=1)

        # Add 'Add Withdrawal' and 'Edit Withdrawal' buttons under the withdrawals table
        withdraw_btns_widget = QtWidgets.QWidget()
        withdraw_btns_layout = QtWidgets.QHBoxLayout(withdraw_btns_widget)
        add_withdraw_btn = QtWidgets.QPushButton("إضافة سحب")
        style_button(add_withdraw_btn, "#28a745")
        add_withdraw_btn.clicked.connect(self.open_add_withdrawal_dialog)
        edit_withdraw_btn = QtWidgets.QPushButton("تعديل السحب المحدد")
        style_button(edit_withdraw_btn, "#17a2b8")
        edit_withdraw_btn.clicked.connect(self.edit_withdrawal)
        withdraw_btns_layout.addStretch()
        withdraw_btns_layout.addWidget(add_withdraw_btn)
        withdraw_btns_layout.addWidget(edit_withdraw_btn)
        right_layout.addWidget(withdraw_btns_widget)

        # Admin buttons
        admin_row = QtWidgets.QWidget()
        admin_layout = QtWidgets.QHBoxLayout(admin_row)
        reset_btn = QtWidgets.QPushButton("مسح جميع الديون والسحوبات")
        style_button(reset_btn, "#c0392b")
        reset_btn.clicked.connect(self.reset_accounts)
        change_pw_btn = QtWidgets.QPushButton("تغيير كلمة سر تعديل السحب")
        style_button(change_pw_btn, "#f39c12")
        change_pw_btn.clicked.connect(self.change_password)
        change_del_pw_btn = QtWidgets.QPushButton("تغيير كلمة سر الحذف")
        style_button(change_del_pw_btn, "#f39c12")
        change_del_pw_btn.clicked.connect(self.change_delete_password)
        change_reset_pw_btn = QtWidgets.QPushButton("تغيير كلمة سر التصفير")
        style_button(change_reset_pw_btn, "#f39c12")
        change_reset_pw_btn.clicked.connect(self.change_reset_password)
        change_all_btn = QtWidgets.QPushButton("تغيير كل كلمات المرور بواسطة رئيسية")
        style_button(change_all_btn, "#17a2b8")
        change_all_btn.clicked.connect(self.change_all_passwords)

        admin_layout.addWidget(reset_btn)
        admin_layout.addWidget(change_pw_btn)
        admin_layout.addWidget(change_del_pw_btn)
        admin_layout.addWidget(change_reset_pw_btn)
        admin_layout.addWidget(change_all_btn)
        right_layout.addWidget(admin_row)

        main_layout.addWidget(right, stretch=1)

        self.current_item_id = None

        # load data
        self.reload_items()

    # --- Item list / selection ---
    def search_items(self):
        q = self.search_edit.text().strip().lower()
        self.items_list.clear()
        self.displayed_ids = []
        for id_, code, name in get_all_items():
            if q in str(name).lower() or q in str(code).lower():
                self.items_list.addItem(f"{code} - {name}")
                self.displayed_ids.append(id_)

    def reload_items(self):
        self.items_list.clear()
        self.displayed_ids = []
        for id_, code, name in get_all_items():
            self.items_list.addItem(f"{code} - {name}")
            self.displayed_ids.append(id_)
        # do not automatically clear selection to allow restoration by caller

    def on_select_item(self):
        sel = self.items_list.currentRow()
        if sel < 0:
            self.current_item_id = None
            self.clear_display()
            return
        item_id = self.displayed_ids[sel]
        self.current_item_id = item_id
        self.display_item(item_id)

    def clear_display(self):
        for w in [self.code_disp, self.name_disp, self.father_disp, self.mother_disp, self.arrival_disp, self.transfer_disp, self.max_debt_disp, self.break_disp, self.remaining_disp]:
            w.setText("")
        self.image_label.setPixmap(QtGui.QPixmap())

    def display_item(self, item_id):
        self.clear_display()
        if not item_id:
            return
        item = get_item_full(item_id)
        if not item:
            return
        # compute remaining dynamically and store if differs
        withdrawn_total = get_item_withdrawn_total(item_id)
        max_debt = safe_int(item.get('max_debt'))
        break_value = safe_int(item.get('break_value'))
        remaining_calc = max_debt - break_value - withdrawn_total
        if remaining_calc < 0:
            remaining_calc = 0
        # update stored remaining if mismatched
        stored = item.get('remaining_debt')
        try:
            stored_v = safe_int(stored, None)
        except Exception:
            stored_v = None
        if stored_v != remaining_calc:
            try:
                with db_connect() as conn:
                    c = conn.cursor()
                    c.execute("UPDATE items SET remaining_debt=? WHERE id=?", (remaining_calc, item_id))
                    conn.commit()
            except Exception:
                traceback.print_exc()
        self.code_disp.setText(str(item.get('code','')))
        self.name_disp.setText(str(item.get('name','')))
        self.father_disp.setText(str(item.get('father_name','') or ''))
        self.mother_disp.setText(str(item.get('mother_name','') or ''))
        self.arrival_disp.setText(str(item.get('arrival_date','') or '')[:10])
        self.transfer_disp.setText(str(item.get('transfer_date','') or '')[:10])
        self.max_debt_disp.setText(str(max_debt))
        self.break_disp.setText(str(break_value))
        self.remaining_disp.setText(str(remaining_calc))
        # image
        img_path = item.get('image_path') or ''
        pixmap = None
        if img_path and os.path.exists(img_path):
            try:
                img = Image.open(img_path).convert("RGBA").resize((220,220))
                qim = ImageQt.ImageQt(img)
                pixmap = QtGui.QPixmap.fromImage(qim)
            except Exception:
                pixmap = None
        if pixmap:
            self.image_label.setPixmap(pixmap)
        else:
            self.image_label.setPixmap(QtGui.QPixmap())

        # populate withdrawals
        self.withdraw_table.setRowCount(0)
        withdrawals = get_withdrawals(item_id)
        for w in withdrawals:
            row = self.withdraw_table.rowCount()
            self.withdraw_table.insertRow(row)
            self.withdraw_table.setItem(row, 0, QtWidgets.QTableWidgetItem(str(safe_int(w[1]))))
            self.withdraw_table.setItem(row, 1, QtWidgets.QTableWidgetItem(str(w[2])))
            self.withdraw_table.setItem(row, 2, QtWidgets.QTableWidgetItem(str(w[3] or '')))
            self.withdraw_table.setItem(row, 3, QtWidgets.QTableWidgetItem(str(w[4] or '')))

    # --- Item operations ---
    def add_item(self):
        dlg = AddEditItemDialog(self, item=None)
        if dlg.exec() == QtWidgets.QDialog.Accepted:
            data = dlg.get_data()
            if not data['code'] or not data['name']:
                QtWidgets.QMessageBox.critical(self, "خطأ", "الكود والاسم إجباريان")
                return
            if data['max_debt'] is None or data['max_debt'] <= 0:
                QtWidgets.QMessageBox.critical(self, "خطأ", "أدخل مبلغ سلفة صحيح موجب")
                return
            try:
                add_item(data['code'], data['name'], data['max_debt'], data['image'], father_name=data['father'], mother_name=data['mother'],
                         arrival_date=data['arrival'], transfer_date=data['transfer'], camp_name=data['camp'], break_value=data['break_value'])
                self.reload_items()
                QtWidgets.QMessageBox.information(self, "تم", "تمت إضافة العنصر")
            except sqlite3.IntegrityError:
                QtWidgets.QMessageBox.critical(self, "خطأ", "الكود مستخدم من قبل")
            except Exception:
                traceback.print_exc()
                QtWidgets.QMessageBox.critical(self, "خطأ", "حدث خطأ أثناء الإضافة")

    def edit_item(self):
        if not self.current_item_id:
            QtWidgets.QMessageBox.warning(self, "تنبيه", "اختر عنصراً أولاً")
            return
        item = get_item_full(self.current_item_id)
        dlg = AddEditItemDialog(self, item=item)
        if dlg.exec() == QtWidgets.QDialog.Accepted:
            data = dlg.get_data()
            if not data['code'] or not data['name']:
                QtWidgets.QMessageBox.critical(self, "خطأ", "الكود والاسم إجباريان")
                return
            if data['max_debt'] is None or data['max_debt'] <= 0:
                QtWidgets.QMessageBox.critical(self, "خطأ", "أدخل مبلغ سلفة صحيح موجب")
                return
            try:
                update_item(self.current_item_id, data['code'], data['name'], data['max_debt'], data['image'],
                            father_name=data['father'], mother_name=data['mother'],
                            arrival_date=data['arrival'], transfer_date=data['transfer'], camp_name=data['camp'], break_value=data['break_value'])
                self.reload_items()
                # restore selection
                try:
                    idx = self.displayed_ids.index(self.current_item_id)
                    self.items_list.setCurrentRow(idx)
                except Exception:
                    pass
                QtWidgets.QMessageBox.information(self, "تم", "تم تعديل بيانات العنصر")
            except sqlite3.IntegrityError:
                QtWidgets.QMessageBox.critical(self, "خطأ", "الكود مستخدم من قبل")
            except Exception:
                traceback.print_exc()
                QtWidgets.QMessageBox.critical(self, "خطأ", "حدث خطأ أثناء التعديل")

    def delete_item(self):
        if not self.current_item_id:
            QtWidgets.QMessageBox.warning(self, "تنبيه", "اختر عنصراً أولاً")
            return
        pw, ok = QtWidgets.QInputDialog.getText(self, "تأكيد الحذف", "أدخل كلمة سر الحذف:", QtWidgets.QLineEdit.Password)
        if not ok:
            return
        if not check_delete_item_password(pw or ""):
            QtWidgets.QMessageBox.critical(self, "خطأ", "كلمة سر الحذف غير صحيحة")
            return
        reply = QtWidgets.QMessageBox.question(self, "تأكيد", "هل أنت متأكد من حذف العنصر؟ سيتم حذف الصورة والسحوبات المرتبطة.")
        if reply != QtWidgets.QMessageBox.StandardButton.Yes:
            return
        try:
            delete_item(self.current_item_id)
            self.reload_items()
            self.current_item_id = None
            self.clear_display()
            QtWidgets.QMessageBox.information(self, "تم", "تم حذف العنصر بنجاح")
        except Exception:
            traceback.print_exc()
            QtWidgets.QMessageBox.critical(self, "خطأ", "فشل الحذف")

    # --- Withdrawals ---
    def open_add_withdrawal_dialog(self):
        if not self.current_item_id:
            QtWidgets.QMessageBox.warning(self, "تنبيه", "اختر عنصراً أولاً")
            return
        current_id = self.current_item_id
        dlg = AddWithdrawalDialog(self)
        if dlg.exec() == QtWidgets.QDialog.Accepted:
            data = dlg.get_data()
            if data['place'] not in ALLOWED_PLACES:
                QtWidgets.QMessageBox.critical(self, "خطأ", "اختر مكان سحب صحيح")
                return
            amount = safe_int(data['amount'], None)
            if amount is None or amount <= 0:
                QtWidgets.QMessageBox.critical(self, "خطأ", "أدخل مبلغ صحيح موجب")
                return
            ok = insert_withdrawal(current_id, amount, data['note'], data['place'])
            if not ok:
                QtWidgets.QMessageBox.critical(self, "خطأ", "فشل حفظ السحب")
                return
            # reload and reselect
            self.reload_items()
            try:
                idx = self.displayed_ids.index(current_id)
                self.items_list.setCurrentRow(idx)
            except Exception:
                pass
            self.display_item(current_id)
            QtWidgets.QMessageBox.information(self, "تم", "تمت إضافة السحب بنجاح")

    def edit_withdrawal(self):
        sel = self.withdraw_table.currentRow()
        if sel < 0:
            QtWidgets.QMessageBox.warning(self, "تنبيه", "اختر سحباً أولاً")
            return
        if not self.current_item_id:
            return
        withdrawals = get_withdrawals(self.current_item_id)
        if sel >= len(withdrawals):
            QtWidgets.QMessageBox.warning(self, "تنبيه", "اختيار غير صالح")
            return
        withdrawal = withdrawals[sel]  # (id, amount, date, note, place)
        dlg = EditWithdrawalDialog(self, withdrawal=withdrawal)
        if dlg.exec() == QtWidgets.QDialog.Accepted:
            data = dlg.get_data()
            if data['place'] not in ALLOWED_PLACES:
                QtWidgets.QMessageBox.critical(self, "خطأ", "اختر مكان سحب صحيح")
                return
            new_amount = safe_int(data['amount'], None)
            if new_amount is None or new_amount <= 0:
                QtWidgets.QMessageBox.critical(self, "خطأ", "أدخل مبلغ صحيح موجب")
                return
            pw, ok = QtWidgets.QInputDialog.getText(self, "تعديل السحب", "أدخل كلمة سر تعديل السحب:", QtWidgets.QLineEdit.Password)
            if not ok:
                return
            if not check_password(pw or ""):
                QtWidgets.QMessageBox.critical(self, "خطأ", "كلمة السر غير صحيحة")
                return
            ok2 = update_withdrawal(withdrawal[0], new_amount, data['note'], data['place'])
            if not ok2:
                QtWidgets.QMessageBox.critical(self, "خطأ", "فشل تعديل السحب")
                return
            self.display_item(self.current_item_id)
            QtWidgets.QMessageBox.information(self, "تم", "تم تعديل السحب")

    # --- Admin operations ---
    def reset_accounts(self):
        pw, ok = QtWidgets.QInputDialog.getText(self, "تأكيد التصفير", "أدخل كلمة سر التصفير:", QtWidgets.QLineEdit.Password)
        if not ok:
            return
        if not check_reset_all_password(pw or ""):
            QtWidgets.QMessageBox.critical(self, "خطأ", "كلمة سر التصفير غير صحيحة")
            return
        reply = QtWidgets.QMessageBox.question(self, "تأكيد", "سيتم تصفير جميع الحسابات وحذف كافة السحوبات!")
        if reply != QtWidgets.QMessageBox.StandardButton.Yes:
            return
        try:
            reset_all_debts()
            self.reload_items()
            self.current_item_id = None
            self.clear_display()
            QtWidgets.QMessageBox.information(self, "تم", "تمت عملية التصفير")
        except Exception:
            traceback.print_exc()
            QtWidgets.QMessageBox.critical(self, "خطأ", "فشل التصفير")

    def change_password(self):
        dlg = QtWidgets.QDialog(self)
        dlg.setWindowTitle("تغيير كلمة سر تعديل السحب")
        dlg.resize(400, 160)
        layout = QtWidgets.QFormLayout(dlg)
        old = QtWidgets.QLineEdit(); old.setEchoMode(QtWidgets.QLineEdit.Password)
        new = QtWidgets.QLineEdit(); new.setEchoMode(QtWidgets.QLineEdit.Password)
        layout.addRow("كلمة السر القديمة:", old)
        layout.addRow("كلمة السر الجديدة:", new)
        btns = QtWidgets.QHBoxLayout()
        ok = QtWidgets.QPushButton("تغيير"); style_button(ok, "#28a745"); ok.clicked.connect(dlg.accept)
        cancel = QtWidgets.QPushButton("إلغاء"); style_button(cancel, "#6c757d"); cancel.clicked.connect(dlg.reject)
        btns.addStretch(); btns.addWidget(ok); btns.addWidget(cancel)
        layout.addRow(btns)
        if dlg.exec() == QtWidgets.QDialog.Accepted:
            if not check_password(old.text()):
                QtWidgets.QMessageBox.critical(self, "خطأ", "كلمة السر القديمة غير صحيحة")
                return
            if not new.text():
                QtWidgets.QMessageBox.critical(self, "خطأ", "أدخل كلمة سر جديدة")
                return
            set_password(new.text())
            QtWidgets.QMessageBox.information(self, "تم", "تم تغيير كلمة السر")

    def change_delete_password(self):
        dlg = QtWidgets.QDialog(self)
        dlg.setWindowTitle("تغيير كلمة سر الحذف")
        dlg.resize(400, 160)
        layout = QtWidgets.QFormLayout(dlg)
        old = QtWidgets.QLineEdit(); old.setEchoMode(QtWidgets.QLineEdit.Password)
        new = QtWidgets.QLineEdit(); new.setEchoMode(QtWidgets.QLineEdit.Password)
        layout.addRow("كلمة السر القديمة للحذف:", old)
        layout.addRow("كلمة السر الجديدة:", new)
        btns = QtWidgets.QHBoxLayout()
        ok = QtWidgets.QPushButton("تغيير"); style_button(ok, "#17a2b8"); ok.clicked.connect(dlg.accept)
        cancel = QtWidgets.QPushButton("إلغاء"); style_button(cancel, "#6c757d"); cancel.clicked.connect(dlg.reject)
        btns.addStretch(); btns.addWidget(ok); btns.addWidget(cancel)
        layout.addRow(btns)
        if dlg.exec() == QtWidgets.QDialog.Accepted:
            if not check_delete_item_password(old.text()):
                QtWidgets.QMessageBox.critical(self, "خطأ", "كلمة السر القديمة للحذف غير صحيحة")
                return
            if not new.text():
                QtWidgets.QMessageBox.critical(self, "خطأ", "أدخل كلمة سر جديدة")
                return
            set_delete_item_password(new.text())
            QtWidgets.QMessageBox.information(self, "تم", "تم تغيير كلمة سر الحذف")

    def change_reset_password(self):
        dlg = QtWidgets.QDialog(self)
        dlg.setWindowTitle("تغيير كلمة سر التصفير")
        dlg.resize(400, 160)
        layout = QtWidgets.QFormLayout(dlg)
        old = QtWidgets.QLineEdit(); old.setEchoMode(QtWidgets.QLineEdit.Password)
        new = QtWidgets.QLineEdit(); new.setEchoMode(QtWidgets.QLineEdit.Password)
        layout.addRow("كلمة السر القديمة للتصفير:", old)
        layout.addRow("كلمة السر الجديدة:", new)
        btns = QtWidgets.QHBoxLayout()
        ok = QtWidgets.QPushButton("تغيير"); style_button(ok, "#17a2b8"); ok.clicked.connect(dlg.accept)
        cancel = QtWidgets.QPushButton("إلغاء"); style_button(cancel, "#6c757d"); cancel.clicked.connect(dlg.reject)
        btns.addStretch(); btns.addWidget(ok); btns.addWidget(cancel)
        layout.addRow(btns)
        if dlg.exec() == QtWidgets.QDialog.Accepted:
            if not check_reset_all_password(old.text()):
                QtWidgets.QMessageBox.critical(self, "خطأ", "كلمة السر القديمة للتصفير غير صحيحة")
                return
            if not new.text():
                QtWidgets.QMessageBox.critical(self, "خطأ", "أدخل كلمة سر جديدة")
                return
            set_reset_all_password(new.text())
            QtWidgets.QMessageBox.information(self, "تم", "تم تغيير كلمة سر التصفير")

    def change_all_passwords(self):
        dlg = QtWidgets.QDialog(self)
        dlg.setWindowTitle("تغيير جميع كلمات المرور بواسطة رئيسية")
        dlg.resize(500, 260)
        layout = QtWidgets.QFormLayout(dlg)
        master = QtWidgets.QLineEdit(); master.setEchoMode(QtWidgets.QLineEdit.Password)
        pw1 = QtWidgets.QLineEdit(); pw1.setEchoMode(QtWidgets.QLineEdit.Password)
        pw2 = QtWidgets.QLineEdit(); pw2.setEchoMode(QtWidgets.QLineEdit.Password)
        pw3 = QtWidgets.QLineEdit(); pw3.setEchoMode(QtWidgets.QLineEdit.Password)
        new_master = QtWidgets.QLineEdit(); new_master.setEchoMode(QtWidgets.QLineEdit.Password)
        layout.addRow("كلمة المرور الرئيسية:", master)
        layout.addRow("كلمة سر تعديل السحب الجديدة:", pw1)
        layout.addRow("كلمة سر الحذف الجديدة:", pw2)
        layout.addRow("كلمة سر التصفير الجديدة:", pw3)
        layout.addRow("كلمة المرور الرئيسية الجديدة (اختياري):", new_master)
        btns = QtWidgets.QHBoxLayout()
        ok = QtWidgets.QPushButton("تغيير"); style_button(ok, "#28a745"); ok.clicked.connect(dlg.accept)
        cancel = QtWidgets.QPushButton("إلغاء"); style_button(cancel, "#6c757d"); cancel.clicked.connect(dlg.reject)
        btns.addStretch(); btns.addWidget(ok); btns.addWidget(cancel)
        layout.addRow(btns)
        if dlg.exec() == QtWidgets.QDialog.Accepted:
            if not check_master_password(master.text()):
                QtWidgets.QMessageBox.critical(self, "خطأ", "كلمة المرور الرئيسية غير صحيحة")
                return
            if pw1.text():
                set_password(pw1.text())
            if pw2.text():
                set_delete_item_password(pw2.text())
            if pw3.text():
                set_reset_all_password(pw3.text())
            if new_master.text():
                set_master_password(new_master.text())
            QtWidgets.QMessageBox.information(self, "تم", "تم تغيير كلمات المرور بنجاح")

    # --- Import / Export / Barcode ---
    def import_from_excel(self):
        path, _ = QtWidgets.QFileDialog.getOpenFileName(self, "اختر ملف إكسل", "", "Excel Files (*.xlsx *.xls)")
        if path:
            import_items_from_excel(path)
            self.reload_items()
            QtWidgets.QMessageBox.information(self, "تم", "تم الاستيراد بنجاح (تأكد من وجود الصور في مجلد images)")

    def export_to_excel(self):
        path, _ = QtWidgets.QFileDialog.getSaveFileName(self, "حفظ ملف إكسل", "", "Excel Files (*.xlsx)")
        if path:
            try:
                export_withdrawals_to_excel(path)
                QtWidgets.QMessageBox.information(self, "تم", "تم التصدير بنجاح")
            except Exception:
                traceback.print_exc()
                QtWidgets.QMessageBox.critical(self, "خطأ", "فشل التصدير — راجع الطرفية لمعرفة السبب")

    def export_barcode(self):
        if not self.current_item_id:
            QtWidgets.QMessageBox.warning(self, "تنبيه", "اختر عنصراً أولاً")
            return
        item = get_item_full(self.current_item_id)
        if not item:
            QtWidgets.QMessageBox.critical(self, "خطأ", "العنصر غير موجود")
            return
        withdrawn_total = get_item_withdrawn_total(self.current_item_id)
        max_debt = safe_int(item.get('max_debt'))
        break_value = safe_int(item.get('break_value'))
        remaining = max_debt - break_value - withdrawn_total
        data = (
            f"كود: {item.get('code','')}\n"
            f"الاسم: {item.get('name','')}\n"
            f"اسم الأب: {item.get('father_name','')}\n"
            f"اسم الأم: {item.get('mother_name','')}\n"
            f"تاريخ الوصول: {item.get('arrival_date','')}\n"
            f"قيمة السلفة: {max_debt}\n"
            f"قيمة الكسر: {break_value}\n"
            f"المبلغ المتبقي: {remaining}\n"
        )
        try:
            qr = qrcode.QRCode(version=2, box_size=10, border=2)
            qr.add_data(data)
            qr.make(fit=True)
            img = qr.make_image(fill_color="black", back_color="white")
            filename = f"{item.get('code','item')}.png"
            path = os.path.join(BARCODE_DIR, filename)
            img.save(path)
            QtWidgets.QMessageBox.information(self, "تم", f"تم حفظ الباركود في:\n{path}")
        except Exception:
            traceback.print_exc()
            QtWidgets.QMessageBox.critical(self, "خطأ", "فشل إنشاء الباركود")

# utility to reset debts
def reset_all_debts():
    with db_connect() as conn:
        c = conn.cursor()
        c.execute("UPDATE items SET remaining_debt=0")
        c.execute("DELETE FROM withdrawals")
        conn.commit()

# Entry point
def main():
    db_init()
    app = QtWidgets.QApplication(sys.argv)
    # Apply dark theme by default
    try:
        qdarktheme.setup_theme("dark")
    except Exception:
        pass
    # increase default font size and make it bold (user requested a larger, bold font)
    font = app.font()
    font.setPointSize(font.pointSize() + 2)  # increase by approx two points
    font.setBold(True)
    app.setFont(font)

    win = MainWindow()
    win.show()
    sys.exit(app.exec())

if __name__ == "__main__":
    main()