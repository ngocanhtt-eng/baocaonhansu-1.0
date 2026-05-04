"""
BKE HR Dashboard — Pipeline xử lý data
========================================
Đọc tất cả file trong /inputs, xử lý, sinh /dashboard/data.json,
inject vào /dashboard/index.html (sẵn sàng deploy Netlify).

Cách chạy:
    python3 scripts/process_data.py
hoặc:
    cd scripts && python3 process_data.py

Yêu cầu file đầu vào (đặt trong /inputs):
    - nhan_su.csv                   (master danh sách nhân sự)
    - hop_dong.csv                  (danh sách hợp đồng)
    - bang_luong_2025.xlsx          (bảng lương cả năm 2025)
    - bang_luong_2026.xlsx          (bảng lương 2026 đến hiện tại)
    - checkin_thang_3.xlsx          (checkin tháng gần thứ 2)
    - checkin_thang_4.xlsx          (checkin tháng gần nhất)
    - form_tam_the.xlsx             (khảo sát tâm thế)
"""
import pandas as pd
import json
import math
from datetime import datetime
from pathlib import Path
from collections import Counter
import openpyxl
import sys

# ============================================================
# PATHS
# ============================================================
SCRIPT_DIR = Path(__file__).resolve().parent
ROOT = SCRIPT_DIR
INPUTS = ROOT / 'inputs'
DASHBOARD = ROOT  # flat layout: index.html lives at root

if not INPUTS.exists():
    print(f"ERROR: Không tìm thấy folder inputs/: {INPUTS}")
    sys.exit(1)

print(f"Project root: {ROOT}")
print(f"Inputs: {INPUTS}")
print(f"Dashboard: {DASHBOARD}")

DASHBOARD.mkdir(exist_ok=True)
OUTPUT = {}

# ============================================================
# MODULE 1 + 2: Nhân sự + Biến động
# ============================================================
print("\n[1/5] Xử lý nhân sự & biến động...")

df_ns = pd.read_csv(INPUTS / 'nhan_su.csv')
df_ns = df_ns[df_ns['Mã NV'].notna()].copy()

def parse_vn_date(s):
    if pd.isna(s) or s == '':
        return None
    try:
        return pd.to_datetime(s, dayfirst=True, errors='coerce')
    except Exception:
        return None

df_ns['_thoi_gian_vao'] = df_ns['Thời gian vào'].apply(parse_vn_date)
df_ns['_thoi_gian_nghi'] = df_ns['Thời gian nghỉ'].apply(parse_vn_date)

def status_simple(s):
    if pd.isna(s):
        return 'Khác'
    if 'Chính thức' in str(s):
        return 'Chính thức'
    if 'Thử việc' in str(s) or 'CTV' in str(s):
        return 'Thử việc/CTV'
    if 'Đã nghỉ' in str(s):
        return 'Đã nghỉ'
    return 'Khác'

df_ns['_status'] = df_ns['Trạng thái'].apply(status_simple)
df_ns['_active'] = df_ns['_status'].isin(['Chính thức', 'Thử việc/CTV'])
df_ns['_bo_phan'] = df_ns['Bộ phận'].fillna('(Không xác định)')
df_ns['_phong_ban'] = df_ns['Phòng ban'].fillna('(Không xác định)')

def normalize_hdld(s):
    if pd.isna(s):
        return 'Chưa rõ'
    s = str(s).strip()
    sl = s.lower()
    if 'không xác định' in sl or 'kxđth' in sl:
        return 'Không xác định thời hạn'
    if 'xác định thời hạn' in sl or 'xđth' in sl or '1 năm' in sl or '12 tháng' in sl or '3 năm' in sl:
        return 'Xác định thời hạn'
    if 'thử việc' in sl: return 'Thử việc'
    if 'dịch vụ' in sl or 'hđdv' in sl: return 'Dịch vụ'
    if 'ctv' in sl or 'cộng tác' in sl: return 'Cộng tác viên'
    if 'chính thức' in sl: return 'Chính thức (chưa phân loại)'
    if 'chưa ký' in sl or 'chưa kí' in sl: return 'Chưa ký HĐ'
    return s

df_ns['_hdld'] = df_ns['Loại HĐLĐ'].apply(normalize_hdld)
df_active = df_ns[df_ns['_active']].copy()
df_left = df_ns[df_ns['_status'] == 'Đã nghỉ'].copy()

OUTPUT['module1_overview'] = {
    'total': int(len(df_ns)),
    'active': int(df_active.shape[0]),
    'official': int((df_ns['_status'] == 'Chính thức').sum()),
    'probation': int((df_ns['_status'] == 'Thử việc/CTV').sum()),
    'left': int(df_left.shape[0]),
}

OUTPUT['module1_by_bo_phan'] = (
    df_active.groupby('_bo_phan').size().reset_index(name='count')
    .rename(columns={'_bo_phan': 'name'}).sort_values('count', ascending=False)
    .to_dict(orient='records')
)
OUTPUT['module1_by_phong_ban'] = (
    df_active.groupby('_phong_ban').size().reset_index(name='count')
    .rename(columns={'_phong_ban': 'name'}).sort_values('count', ascending=False)
    .to_dict(orient='records')
)

cap_bac = df_active['Cấp bậc'].fillna('(Không rõ)').value_counts().reset_index()
cap_bac.columns = ['name', 'count']
OUTPUT['module1_by_cap_bac'] = cap_bac.to_dict(orient='records')

gioi_tinh = df_active['Giới tính'].fillna('(Không rõ)').value_counts().reset_index()
gioi_tinh.columns = ['name', 'count']
OUTPUT['module1_by_gioi_tinh'] = gioi_tinh.to_dict(orient='records')

hinh_thuc = df_active['Hình thức làm việc'].fillna('(Không rõ)').value_counts().reset_index()
hinh_thuc.columns = ['name', 'count']
OUTPUT['module1_by_hinh_thuc'] = hinh_thuc.to_dict(orient='records')

hdld_dist = df_active['_hdld'].value_counts().reset_index()
hdld_dist.columns = ['name', 'count']
OUTPUT['module1_by_hdld'] = hdld_dist.to_dict(orient='records')

TODAY = pd.Timestamp.now().normalize()

def tenure_years(d):
    if pd.isna(d): return None
    return (TODAY - d).days / 365.25

df_active['_tenure'] = df_active['_thoi_gian_vao'].apply(tenure_years)

def tenure_bucket(y):
    if y is None or pd.isna(y): return '(Không rõ)'
    if y < 1: return '< 1 năm'
    if y < 2: return '1–2 năm'
    if y < 3: return '2–3 năm'
    if y < 5: return '3–5 năm'
    return '5+ năm'

tenure = df_active['_tenure'].apply(tenure_bucket).value_counts().reset_index()
tenure.columns = ['name', 'count']
order = ['< 1 năm', '1–2 năm', '2–3 năm', '3–5 năm', '5+ năm', '(Không rõ)']
tenure['_o'] = tenure['name'].apply(lambda x: order.index(x) if x in order else 99)
tenure = tenure.sort_values('_o').drop(columns=['_o'])
OUTPUT['module1_by_tenure'] = tenure.to_dict(orient='records')

df_active['_dob'] = df_active['Ngày sinh'].apply(parse_vn_date)
df_active['_age'] = df_active['_dob'].apply(lambda d: (TODAY - d).days / 365.25 if pd.notna(d) else None)

def age_bucket(y):
    if y is None or pd.isna(y): return '(Không rõ)'
    if y < 25: return '< 25'
    if y < 30: return '25–29'
    if y < 35: return '30–34'
    if y < 40: return '35–39'
    if y < 50: return '40–49'
    return '50+'

age_dist = df_active['_age'].apply(age_bucket).value_counts().reset_index()
age_dist.columns = ['name', 'count']
order_age = ['< 25', '25–29', '30–34', '35–39', '40–49', '50+', '(Không rõ)']
age_dist['_o'] = age_dist['name'].apply(lambda x: order_age.index(x) if x in order_age else 99)
age_dist = age_dist.sort_values('_o').drop(columns=['_o'])
OUTPUT['module1_by_age'] = age_dist.to_dict(orient='records')

# ============================================================
# MODULE 2: Biến động
# ============================================================
df_left['_nghi_ym'] = df_left['_thoi_gian_nghi'].dt.to_period('M').astype(str)
nghi_by_month = df_left.groupby('_nghi_ym').size().reset_index(name='nghi')
nghi_by_month.columns = ['month', 'nghi']
nghi_by_month = nghi_by_month[nghi_by_month['month'] != 'NaT']

df_ns['_vao_ym'] = df_ns['_thoi_gian_vao'].dt.to_period('M').astype(str)
vao_by_month = df_ns.groupby('_vao_ym').size().reset_index(name='vao')
vao_by_month.columns = ['month', 'vao']
vao_by_month = vao_by_month[vao_by_month['month'] != 'NaT']

end_period = pd.Period(TODAY, 'M')
start_period = end_period - 18
all_months = []
p = start_period
while p <= end_period:
    all_months.append(str(p))
    p += 1

bd_df = pd.DataFrame({'month': all_months})
bd_df = bd_df.merge(vao_by_month, on='month', how='left')
bd_df = bd_df.merge(nghi_by_month, on='month', how='left')
bd_df['vao'] = bd_df['vao'].fillna(0).astype(int)
bd_df['nghi'] = bd_df['nghi'].fillna(0).astype(int)
bd_df['net'] = bd_df['vao'] - bd_df['nghi']
OUTPUT['module2_monthly'] = bd_df.to_dict(orient='records')

df_left_known = df_left[df_left['_bo_phan'] != '(Không xác định)']
to_left_bp = df_left_known['_bo_phan'].value_counts().reset_index()
to_left_bp.columns = ['bo_phan', 'so_nghi']
hc = df_active.groupby('_bo_phan').size().reset_index(name='hien_co').rename(columns={'_bo_phan': 'bo_phan'})
turnover_dept = to_left_bp.merge(hc, on='bo_phan', how='outer').fillna(0)
turnover_dept['hien_co'] = turnover_dept['hien_co'].astype(int)
turnover_dept['so_nghi'] = turnover_dept['so_nghi'].astype(int)
turnover_dept['turnover_pct'] = (turnover_dept['so_nghi'] / (turnover_dept['so_nghi'] + turnover_dept['hien_co']) * 100).round(1).fillna(0)
turnover_dept = turnover_dept.sort_values('so_nghi', ascending=False)
OUTPUT['module2_turnover_by_dept'] = turnover_dept.to_dict(orient='records')
OUTPUT['module2_legacy_left_no_dept'] = int(len(df_left) - len(df_left_known))

def reason_clean(s):
    if pd.isna(s): return None
    s = str(s).strip()
    sl = s.lower()
    if len(s) > 80:
        if 'nguyện vọng' in sl: return 'Theo nguyện vọng cá nhân'
        if 'sang stt' in sl or 'sang tt' in sl or 'chuyển sang' in sl: return 'Chuyển sang đơn vị khác (STT/STH/...)'
        if 'cắt bhxh' in sl: return 'Cắt BHXH TTVN'
        return 'Khác (chi tiết trong note)'
    if 'cắt bhxh' in sl: return 'Cắt BHXH TTVN'
    if 'nguyện vọng' in sl: return 'Theo nguyện vọng cá nhân'
    if 'xin nghỉ' in sl: return 'Nhân sự xin nghỉ'
    if 'chuyển sang' in sl or 'sang stt' in sl or 'sang sách' in sl: return 'Chuyển sang đơn vị khác'
    if 'dừng nhận lương' in sl: return 'Dừng nhận lương / tự đóng BH'
    return s[:60]

df_left['_reason'] = df_left['Lý do nghỉ việc'].apply(reason_clean)
reasons = df_left['_reason'].value_counts(dropna=True).head(8).reset_index()
reasons.columns = ['reason', 'count']
OUTPUT['module2_reasons'] = reasons.to_dict(orient='records')
OUTPUT['module2_no_reason'] = int(df_left['_reason'].isna().sum())

# Hợp đồng
df_hd = pd.read_csv(INPUTS / 'hop_dong.csv')
df_hd['_tu'] = pd.to_datetime(df_hd['Từ ngày'], errors='coerce')
df_hd['_toi'] = pd.to_datetime(df_hd['Tới ngày'], errors='coerce')
df_hd_active = df_hd[df_hd['Trạng thái'] == 'Hiện hành'].copy()
hd_loai = df_hd_active['Loại HĐLD'].value_counts().reset_index()
hd_loai.columns = ['name', 'count']
OUTPUT['module2_hd_active_by_type'] = hd_loai.to_dict(orient='records')

df_hd_active['_days_to_expire'] = (df_hd_active['_toi'] - TODAY).dt.days
expiring = df_hd_active[df_hd_active['_days_to_expire'].between(0, 180)].copy()
expiring = expiring.sort_values('_days_to_expire')
expiring_list = expiring[['Mã NV', 'Phòng ban', 'Loại HĐLD', '_toi', '_days_to_expire']].copy()
expiring_list.columns = ['ten', 'phong_ban', 'loai_hd', 'toi_ngay', 'days_left']
expiring_list['toi_ngay'] = expiring_list['toi_ngay'].dt.strftime('%d/%m/%Y')
expiring_list['days_left'] = expiring_list['days_left'].astype(int)
OUTPUT['module2_expiring_contracts'] = expiring_list.head(30).to_dict(orient='records')
OUTPUT['module2_expiring_count'] = int(len(expiring_list))
expired = df_hd_active[df_hd_active['_days_to_expire'] < 0].copy()
OUTPUT['module2_expired_active_count'] = int(len(expired))

# ============================================================
# MODULE 3: Quỹ lương
# ============================================================
print("[2/5] Xử lý quỹ lương 2025...")

wb25 = openpyxl.load_workbook(INPUTS / 'bang_luong_2025.xlsx', read_only=True, data_only=True)
ws25 = wb25['LƯƠNG 2025']
rows25 = list(ws25.iter_rows(values_only=True))
df25 = pd.DataFrame(rows25[1:], columns=rows25[0])
df25 = df25[df25['Mã NV'].notna()]
wb25.close()

monthly_2025 = []
for i, m in enumerate(['T1', 'T2', 'T3']):
    col = f'Lương review {m}'
    if col in df25.columns:
        rev = pd.to_numeric(df25[col], errors='coerce')
        monthly_2025.append({'month': f'2025-{i+1:02d}', 'tong': float(rev.sum())})

if 'Lương T4 gross' in df25.columns:
    t4 = pd.to_numeric(df25['Lương T4 gross'], errors='coerce')
    monthly_2025.append({'month': '2025-04', 'tong': float(t4.sum())})

months_t = [
    ('Tổng thu nhập T5\n= Lương theo ngày công + Phụ cấp/Thưởng KD', '2025-05'),
    ('Tổng thu nhập T6\n= Lương theo ngày công + Phụ cấp/Thưởng KD', '2025-06'),
    ('Tổng thu nhập T7\n= Lương theo ngày công + Phụ cấp/Thưởng KD', '2025-07'),
    ('Tổng thu nhập T8\n= Lương theo ngày công + Phụ cấp/Thưởng KD', '2025-08'),
    ('Tổng thu nhập T9\n= Lương theo ngày công + Phụ cấp/Thưởng KD', '2025-09'),
    ('Tổng thu nhập T10\n= Lương ngày công + Phụ cấp/Thưởng', '2025-10'),
    ('Tổng thu nhập T11\n= Lương ngày công + Phụ cấp/Thưởng', '2025-11'),
    ('Tổng thu nhập T12\n= Lương ngày công + Phụ cấp/Thưởng', '2025-12'),
]
for col, lbl in months_t:
    if col in df25.columns:
        s = pd.to_numeric(df25[col], errors='coerce')
        monthly_2025.append({'month': lbl, 'tong': float(s.sum())})

print("[3/5] Xử lý quỹ lương 2026...")
df26 = pd.read_excel(INPUTS / 'bang_luong_2026.xlsx', sheet_name='LƯƠNG 2026', header=1)
df26 = df26[df26['Mã NV'].notna()]

monthly_2026 = []
mon_cols_26 = []
for i in range(1, 13):
    col_name = f'Tổng thu nhập T{i}\n= Lương ngày công + Phụ cấp/Thưởng'
    mon_cols_26.append((col_name, f'2026-{i:02d}'))

for col, lbl in mon_cols_26:
    if col in df26.columns:
        s = pd.to_numeric(df26[col], errors='coerce')
        if s.notna().sum() > 0 and s.sum() > 0:
            monthly_2026.append({'month': lbl, 'tong': float(s.sum())})

all_monthly = sorted(monthly_2025 + monthly_2026, key=lambda x: x['month'])

def headcount_for_month(df, col):
    if col not in df.columns: return 0
    s = pd.to_numeric(df[col], errors='coerce')
    return int(((s > 0) & s.notna()).sum())

hc_2025 = []
for i, m in enumerate(['T1', 'T2', 'T3']):
    hc_2025.append({'month': f'2025-{i+1:02d}', 'hc': headcount_for_month(df25, f'Lương review {m}')})
hc_2025.append({'month': '2025-04', 'hc': headcount_for_month(df25, 'Lương T4 gross')})
for col, lbl in months_t:
    hc_2025.append({'month': lbl, 'hc': headcount_for_month(df25, col)})

hc_2026 = []
for col, lbl in mon_cols_26:
    h = headcount_for_month(df26, col)
    if h > 0:
        hc_2026.append({'month': lbl, 'hc': h})

all_hc = sorted(hc_2025 + hc_2026, key=lambda x: x['month'])
hc_dict = {x['month']: x['hc'] for x in all_hc}
for r in all_monthly:
    r['hc'] = hc_dict.get(r['month'], 0)
    r['avg'] = r['tong'] / r['hc'] if r['hc'] > 0 else 0
OUTPUT['module3_monthly'] = all_monthly

# Find latest month with at least 5 employees paid
latest_month = None
latest_pay_col = None
for col, lbl in reversed(mon_cols_26):
    if col in df26.columns:
        s = pd.to_numeric(df26[col], errors='coerce')
        if s.notna().sum() > 5 and s.sum() > 0:
            latest_month = lbl
            latest_pay_col = col
            break

if latest_pay_col:
    df26_latest = df26.copy()
    df26_latest['_pay'] = pd.to_numeric(df26_latest[latest_pay_col], errors='coerce')
    df26_latest = df26_latest[df26_latest['_pay'] > 0]
    bp_pay = df26_latest.groupby('Phòng ban/Bộ phận').agg(
        tong=('_pay', 'sum'),
        hc=('_pay', 'count'),
    ).reset_index()
    bp_pay['avg'] = (bp_pay['tong'] / bp_pay['hc']).round(0)
    bp_pay = bp_pay.sort_values('tong', ascending=False)
    bp_pay = bp_pay[bp_pay['Phòng ban/Bộ phận'] != '#REF!']
    bp_pay.columns = ['phong_ban', 'tong', 'hc', 'avg']
    OUTPUT['module3_by_dept_latest'] = bp_pay.to_dict(orient='records')
    OUTPUT['module3_latest_month'] = latest_month

    buckets = [(0, 5e6), (5e6, 8e6), (8e6, 12e6), (12e6, 16e6), (16e6, 20e6), (20e6, 30e6), (30e6, 1e9)]
    labels = ['< 5tr', '5–8tr', '8–12tr', '12–16tr', '16–20tr', '20–30tr', '30tr+']
    dist = []
    for (lo, hi), lbl_ in zip(buckets, labels):
        n = ((df26_latest['_pay'] >= lo) & (df26_latest['_pay'] < hi)).sum()
        dist.append({'name': lbl_, 'count': int(n)})
    OUTPUT['module3_salary_dist_latest'] = dist
else:
    OUTPUT['module3_by_dept_latest'] = []
    OUTPUT['module3_salary_dist_latest'] = []
    OUTPUT['module3_latest_month'] = None

# Backward-compat keys (so dashboard JS still works)
OUTPUT['module3_by_dept_t3_2026'] = OUTPUT['module3_by_dept_latest']
OUTPUT['module3_salary_dist_t3_2026'] = OUTPUT['module3_salary_dist_latest']

# ============================================================
# MODULE 4: Check-in & nghỉ phép
# ============================================================
print("[4/5] Xử lý check-in...")

# Choose latest checkin file
ck_path = INPUTS / 'checkin_thang_4.xlsx'
if not ck_path.exists():
    ck_path = INPUTS / 'checkin_thang_3.xlsx'

def make_key(ma, ten):
    try:
        ma_int = int(float(ma))
    except (ValueError, TypeError):
        ma_int = ma
    return f"{ma_int}-{ten}"

dsns_active = df_active[['Mã NV', 'Họ và tên', 'Phòng ban', 'Bộ phận']].copy()
dsns_active['key'] = dsns_active.apply(lambda r: make_key(r['Mã NV'], r['Họ và tên']), axis=1)
dsns_active['Khu vực'] = ''

df_ck4 = pd.read_excel(ck_path, sheet_name='01.Checkin')
df_ck4['Date'] = pd.to_datetime(df_ck4['Thời gian'], errors='coerce')
df_ck4['date_only'] = df_ck4['Date'].dt.date
df_ck4 = df_ck4[df_ck4['Họ tên'].notna()].copy()

unique_dates = df_ck4['date_only'].dropna().unique()
WORKING_DAYS = sum(1 for d in unique_dates if d.weekday() < 6)
WORKING_DAYS = max(WORKING_DAYS, 20)

ck_per_person = df_ck4.groupby('Họ tên').agg(
    so_ngay=('date_only', 'nunique'),
    phong_ban=('Phòng ban', 'first'),
).reset_index().rename(columns={'Họ tên': 'ten'})
ck_per_person['ti_le'] = (ck_per_person['so_ngay'] / WORKING_DAYS * 100).clip(upper=100).round(1)
OUTPUT['module4_checkin_per_person'] = ck_per_person.sort_values('so_ngay', ascending=False).to_dict(orient='records')

ck_dept_summary = df_ck4.groupby('Phòng ban').agg(
    tong_lan=('Họ tên', 'count'),
    ngay_co_checkin=('date_only', 'nunique'),
).reset_index()
hc_dept = dsns_active.groupby('Phòng ban').size().reset_index(name='hc')
ck_dept_full = ck_dept_summary.merge(hc_dept, on='Phòng ban', how='left')
ck_dept_full['hc'] = ck_dept_full['hc'].fillna(0).astype(int)
ck_dept_full['expected'] = ck_dept_full['hc'] * WORKING_DAYS
ck_dept_full['ti_le'] = (ck_dept_full['tong_lan'] / ck_dept_full['expected'] * 100).round(1).where(ck_dept_full['expected'] > 0, 0)
ck_dept_full = ck_dept_full.sort_values('ti_le', ascending=False)
ck_dept_full.columns = ['phong_ban', 'tong_lan_ck', 'so_ngay', 'hc', 'expected', 'ti_le']
OUTPUT['module4_by_dept_apr'] = ck_dept_full.to_dict(orient='records')

ck_keys = set(df_ck4['Họ tên'].dropna().astype(str).unique())
expected_keys = set(dsns_active['key'].astype(str).unique())
no_checkin = expected_keys - ck_keys
no_checkin_details = dsns_active[dsns_active['key'].isin(no_checkin)][['Họ và tên', 'Phòng ban', 'Bộ phận', 'Khu vực']].to_dict(orient='records')
OUTPUT['module4_no_checkin'] = no_checkin_details
OUTPUT['module4_no_checkin_count'] = len(no_checkin_details)
OUTPUT['module4_expected_total'] = len(expected_keys)
OUTPUT['module4_actual_checked'] = len(ck_keys & expected_keys)

daily = df_ck4.groupby('date_only').size().reset_index(name='cnt')
daily['date_only'] = daily['date_only'].astype(str)
daily.columns = ['date', 'cnt']
OUTPUT['module4_daily_apr'] = daily.to_dict(orient='records')

df_np = pd.read_excel(ck_path, sheet_name='NghiPhep')
df_np = df_np[df_np['Loại nghỉ phép'].notna() & (df_np['Số ngày nghỉ'].fillna(0) > 0)].copy()
df_np['_tu'] = pd.to_datetime(df_np['Nghỉ từ ngày'], errors='coerce')
df_np['_thang'] = df_np['_tu'].dt.to_period('M').astype(str)
np_by_type = df_np['Loại nghỉ phép'].fillna('Không rõ').value_counts().reset_index()
np_by_type.columns = ['name', 'count']
OUTPUT['module4_leave_by_type'] = np_by_type.to_dict(orient='records')

np_by_dept = df_np.groupby('Phòng ban')['Số ngày nghỉ'].sum().reset_index()
np_by_dept.columns = ['phong_ban', 'tong_ngay']
np_by_dept = np_by_dept.sort_values('tong_ngay', ascending=False)
OUTPUT['module4_leave_by_dept'] = np_by_dept.to_dict(orient='records')
OUTPUT['module4_leave_total_days'] = float(df_np['Số ngày nghỉ'].sum())
OUTPUT['module4_leave_total_records'] = int(len(df_np))

# ============================================================
# MODULE 5: Tâm thế
# ============================================================
print("[5/5] Xử lý tâm thế...")

wb_tt = openpyxl.load_workbook(INPUTS / 'form_tam_the.xlsx', read_only=True, data_only=True)
# Pick the first sheet that has data (form may have multiple tabs per cohort)
ws_tt = None
for sn in wb_tt.sheetnames:
    ws = wb_tt[sn]
    rows_test = list(ws.iter_rows(values_only=True))
    if len(rows_test) > 1 and any(r[0] for r in rows_test[1:5]):
        ws_tt = ws
        rows_tt = rows_test
        break

if ws_tt is None:
    ws_tt = wb_tt[wb_tt.sheetnames[0]]
    rows_tt = list(ws_tt.iter_rows(values_only=True))

data_tt = [r for r in rows_tt[1:] if r[0] is not None]
wb_tt.close()

OUTPUT['module5_total_responses'] = len(data_tt)

video_q = [r[2] for r in data_tt if r[2] is not None]
video_dist = Counter(video_q)
video_summary = []
for k, v in video_dist.most_common():
    short = 'Đã xem 100%' if '100%' in str(k) else 'Chưa xem trọn vẹn'
    video_summary.append({'name': short, 'count': v})
OUTPUT['module5_video'] = video_summary

samples = []
for r in data_tt[:15]:
    samples.append({
        'ten': str(r[1])[:40] if r[1] else '',
        'video': 'Đã xem 100%' if r[2] and '100%' in str(r[2]) else 'Chưa trọn vẹn',
        'gia_tri': (str(r[3])[:200] + '...') if r[3] and len(str(r[3])) > 200 else str(r[3] or ''),
        'nang_cao': (str(r[4])[:200] + '...') if r[4] and len(str(r[4])) > 200 else str(r[4] or ''),
        'muc_tieu': (str(r[5])[:200] + '...') if r[5] and len(str(r[5])) > 200 else str(r[5] or ''),
    })
OUTPUT['module5_samples'] = samples

def collect_words(rows, idx):
    return ' '.join(str(r[idx] or '').lower() for r in rows)

text_giatri = collect_words(data_tt, 3)
text_nangcao = collect_words(data_tt, 4)
kws = ['học viên', 'lan tỏa', 'truyền thông', 'sales', 'kinh doanh', 'nhân sự', 'sản phẩm',
       'kế toán', 'marketing', 'đào tạo', 'thầy', 'cộng đồng', '3 gốc', 'tử tế',
       'doanh thu', 'hỗ trợ', 'khóa học', 'fanpage', 'thiết kế', 'content',
       'kaizen', 'tập trung', 'ai', 'kỹ năng', 'học tập', 'chuyên môn']

def count_kw(text, kw_list):
    out = []
    for kw in kw_list:
        c = text.count(kw)
        if c > 0:
            out.append({'kw': kw, 'count': c})
    return sorted(out, key=lambda x: -x['count'])

OUTPUT['module5_kw_giatri'] = count_kw(text_giatri, kws)[:15]
OUTPUT['module5_kw_nangcao'] = count_kw(text_nangcao, kws)[:15]

# ============================================================
# Save & inject
# ============================================================
OUTPUT['_meta'] = {
    'generated_at': datetime.now().isoformat(),
    'today': str(TODAY.date()),
    'data_period': f'tới {TODAY.strftime("%m/%Y")}',
}

def clean_for_json(obj):
    if isinstance(obj, dict):
        return {k: clean_for_json(v) for k, v in obj.items()}
    if isinstance(obj, list):
        return [clean_for_json(v) for v in obj]
    if isinstance(obj, float) and (math.isnan(obj) or math.isinf(obj)):
        return None
    return obj

OUTPUT_clean = clean_for_json(OUTPUT)

data_json_path = DASHBOARD / 'data.json'
with open(data_json_path, 'w', encoding='utf-8') as f:
    json.dump(OUTPUT_clean, f, ensure_ascii=False, indent=2, default=str)
print(f"\nOK data.json saved -> {data_json_path}")

template_path = DASHBOARD / 'index_template.html'
index_path = DASHBOARD / 'index.html'

if not template_path.exists():
    print(f"WARN: Không tìm thấy template: {template_path}")
    print(f"data.json đã sinh nhưng index.html chưa được rebuild.")
    sys.exit(0)

with open(data_json_path, 'r', encoding='utf-8') as f:
    data_str = f.read()
with open(template_path, 'r', encoding='utf-8') as f:
    template = f.read()

final_html = template.replace('__DATA_PLACEHOLDER__', data_str.replace('</', '<\\/'))

with open(index_path, 'w', encoding='utf-8') as f:
    f.write(final_html)

print(f"OK index.html rebuilt -> {index_path}")
print(f"   Size: {len(final_html):,} bytes ({len(final_html)//1024} KB)")
print(f"\nSUMMARY")
print(f"   Active employees: {OUTPUT['module1_overview']['active']}")
print(f"   Latest salary month: {OUTPUT.get('module3_latest_month')}")
print(f"   Check-in source: {ck_path.name}")
print(f"   Tâm thế responses: {OUTPUT['module5_total_responses']}")
print("=" * 60)
print(f"XONG! File index.html đã sẵn sàng.")
print(f"   Vị trí: {index_path}")
print(f"")
print(f"Bước tiếp: kéo file index.html lên https://app.netlify.com/drop")
print("=" * 60)
