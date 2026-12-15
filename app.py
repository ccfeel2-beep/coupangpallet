from copy import deepcopy
from datetime import date, datetime
from pathlib import Path
from io import BytesIO
import json
import re
import time
from urllib.request import Request, urlopen

import streamlit as st
from pptx import Presentation
import pdfplumber
import gspread
from google.oauth2.service_account import Credentials

st.set_page_config(page_title="쿠팡 파렛트 적재리스트 생성기", page_icon="📦", layout="wide")

TEMPLATE_PATH = Path(__file__).parent / '쿠팡 파렛트 양식.pptx'
PRODUCTS_PATH = Path(__file__).parent / 'products.json'
GITHUB_PRODUCTS_URL = 'https://raw.githubusercontent.com/ccfeel2-beep/coupangpallet/main/products.json'

# 구글 시트 설정
SPREADSHEET_ID = '1VRpilTQbfFwi96sAKx5VNvSd-KyXmq_uhuShAlOasBY'
TEMPLATE_SHEET_NAME = '12.16 예시'
MAX_ORDERS_PER_SHEET = 5
WEEKDAYS_KR = ['월요일', '화요일', '수요일', '목요일', '금요일', '토요일', '일요일']

# 하단 바구니 계산 표 고정 품목 (품목명, 바구니당 입수량)
BASKET_PRODUCTS = [
    ('태국 남독마이 망고 1.1kg(4입)(S)', 4),
    ('태국 남독마이 망고 900g (3입/팩)', 6),
    ('태국 남독마이 망고,1.3kg(4입)(L),1개', 4),
    ('태국 남독마이 망고 1.1kg (3입)(XL)', 6),
]


def norm(v):
    return re.sub(r'\s+', '', str(v or '')).lower()


def cell_text(v):
    if v is None:
        return ''
    if isinstance(v, datetime):
        return v.date().isoformat()
    if isinstance(v, date):
        return v.isoformat()
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def parse_date(value):
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    text = str(value or '').strip()
    for fmt in ('%Y-%m-%d', '%Y-%m-%d %H:%M:%S', '%Y.%m.%d', '%Y/%m/%d', '%Y%m%d', '%Y년 %m월 %d일'):
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            pass
    raise ValueError(f'날짜 형식을 확인할 수 없습니다: {text}')


def korean_date(value):
    d = parse_date(value)
    return f'{d.month}월 {d.day}일'


def dotted_date(value):
    d = parse_date(value)
    return d.strftime('%Y.%m.%d')


def col_idx_to_letter(idx):
    """1-based 열 번호를 엑셀 열 문자(A, B, ..., AH)로 변환"""
    result = ''
    while idx > 0:
        idx, rem = divmod(idx - 1, 26)
        result = chr(65 + rem) + result
    return result


def clean_product_name(raw_name):
    """[로켓프레시][과일] 이웃마을 등 불필요한 태그 제거 및 공백/괄호 정리"""
    text = re.sub(r'\s+', ' ', str(raw_name or '')).strip()
    text = re.sub(r'\[?\s*로켓프레시\s*\]?', '', text)
    text = re.sub(r'\[?\s*(?:과일|광일|채소|신선)\s*\]?', '', text)
    text = re.sub(r'\[[^\]]*\]', '', text)
    text = text.replace('이웃마을', '')
    text = re.sub(r'^[\]\)\s,]+', '', text)
    text = re.sub(r'\s+', ' ', text).strip()
    # 괄호 앞뒤 불필요한 공백 정리 (예: "(3입 )" -> "(3입)")
    text = re.sub(r'\(\s+', '(', text)
    text = re.sub(r'\s+\)', ')', text)
    return text


def extract_weight_kg(product_name):
    """상품명에서 kg 또는 g 단위 숫자를 추출해 kg 단위 실수로 반환"""
    text = str(product_name or '').lower()
    kg_match = re.search(r'(\d+(?:\.\d+)?)\s*kg', text)
    if kg_match:
        val = float(kg_match.group(1))
        return int(val) if val.is_integer() else round(val, 3)
    g_match = re.search(r'(\d+(?:\.\d+)?)\s*g(?![a-z])', text)
    if g_match:
        val = round(float(g_match.group(1)) / 1000.0, 3)
        return int(val) if val.is_integer() else val
    return 0


def parse_coupang_order_pdf(file_bytes):
    """
    쿠팡 거래명세서 PDF 파싱 (단일 발주서 및 여러 발주서가 합쳐진 통합 PDF 모두 지원).
    - 페이지별 발주번호를 기준으로 서로 다른 발주서를 자동 분리
    - '업체 보관용' 중복 페이지 제외
    - 3. 상품정보 표에서 2번 열(상품코드 / 상품명 / R바코드)과 오른쪽 확정수량을 정확히 매칭
    """
    orders_map = {}  # order_no -> {'order_no', 'delivery_date', 'fc_name', 'items', 'seen_codes'}
    current_order_no = None
    skip_supplier_copy = False

    with pdfplumber.open(BytesIO(file_bytes)) as pdf:
        for page in pdf.pages:
            page_text = page.extract_text() or ''

            # 새 거래명세서 시작 여부 확인 ('쿠팡 제출용' 또는 '업체 보관용')
            if '업체 보관용' in page_text:
                skip_supplier_copy = True
                continue
            if '쿠팡 제출용' in page_text:
                skip_supplier_copy = False

            if skip_supplier_copy:
                continue

            # 페이지 내 발주번호 / 입고예정일 / FC명 갱신
            order_no_m = re.search(r'발주번호\s+(\d+)', page_text)
            date_m = re.search(r'입고예정일\s+(\d{4}-\d{2}-\d{2})', page_text)
            fc_m = re.search(r'FC명\s+([^\s]+)', page_text)

            if order_no_m:
                current_order_no = order_no_m.group(1).strip()

            if not current_order_no:
                continue

            if current_order_no not in orders_map:
                if not date_m:
                    continue
                orders_map[current_order_no] = {
                    'order_no': current_order_no,
                    'delivery_date': parse_date(date_m.group(1).strip()),
                    'fc_name': fc_m.group(1).strip() if fc_m else '',
                    'items': [],
                    'seen_codes': set(),
                }
            else:
                if date_m:
                    orders_map[current_order_no]['delivery_date'] = parse_date(date_m.group(1).strip())
                if fc_m and not orders_map[current_order_no]['fc_name']:
                    orders_map[current_order_no]['fc_name'] = fc_m.group(1).strip()

            order_entry = orders_map[current_order_no]
            seen_codes = order_entry['seen_codes']

            # 표(Table) 단위 추출: 2번 열의 '상품코드 -> 상품명 -> R바코드' 블록과 오른쪽 수량 열 매칭
            tables = page.extract_tables() or []
            for tbl in tables:
                for row in tbl:
                    if not row:
                        continue
                    cells = [str(c or '').strip() for c in row]

                    # 상품코드(7~10자리 숫자)가 포함된 열(보통 2번 열) 찾기
                    target_cell_idx = None
                    for idx, c_val in enumerate(cells):
                        lines = [ln.strip() for ln in c_val.splitlines() if ln.strip()]
                        if any(re.fullmatch(r'\d{7,10}', ln) and ln != current_order_no for ln in lines):
                            target_cell_idx = idx
                            break

                    if target_cell_idx is None:
                        continue

                    cell_lines = [ln.strip() for ln in cells[target_cell_idx].splitlines() if ln.strip()]
                    i = 0
                    sub_items = []
                    while i < len(cell_lines):
                        ln = cell_lines[i]
                        if re.fullmatch(r'\d{7,10}', ln) and ln != current_order_no:
                            sku_code = ln
                            name_lines = []
                            i += 1
                            # 2번째 줄부터 R로 시작하는 바코드 줄(또는 다음 상품코드) 직전까지 상품명으로 수집
                            while i < len(cell_lines):
                                cur = cell_lines[i]
                                if re.match(r'^[0-9]*R[0-9A-Z]{6,}', cur):
                                    i += 1
                                    while i < len(cell_lines) and re.match(r'^[0-9]*R[0-9A-Z]{6,}', cell_lines[i]):
                                        i += 1
                                    break
                                if re.fullmatch(r'\d{7,10}', cur) and cur != current_order_no:
                                    break
                                name_lines.append(cur)
                                i += 1

                            cleaned_name = clean_product_name(' '.join(name_lines))
                            weight_kg = extract_weight_kg(cleaned_name)
                            if cleaned_name:
                                sub_items.append({
                                    'sku_code': sku_code,
                                    'sku_name': cleaned_name,
                                    'weight_kg': weight_kg,
                                })
                        else:
                            i += 1

                    if not sub_items:
                        continue

                    # 오른쪽 열에서 숫자 리스트 추출:
                    # 1번 열이 No인 경우 오른쪽 열은 [발주수량, 업체발주확정수량, 최종입고수량] -> index 1이 확정수량
                    # 1번 열에 No가 없는 경우 오른쪽 열은 [No, 발주수량, 업체발주확정수량] -> index 2가 확정수량
                    left_has_no = any(
                        t.strip().isdigit()
                        for lc in cells[:target_cell_idx]
                        for t in lc.splitlines()
                    )

                    right_cells = cells[target_cell_idx + 1:]
                    qty_cols = []
                    for rc in right_cells:
                        nums = [
                            int(t.strip().replace(',', ''))
                            for t in rc.splitlines()
                            if t.strip().replace(',', '').isdigit()
                        ]
                        if nums:
                            qty_cols.append(nums)

                    confirmed_qtys = []
                    if left_has_no:
                        if len(qty_cols) >= 2:
                            confirmed_qtys = qty_cols[1]
                        elif len(qty_cols) == 1:
                            confirmed_qtys = qty_cols[0]
                    else:
                        if len(qty_cols) >= 3:
                            confirmed_qtys = qty_cols[2]
                        elif len(qty_cols) == 2:
                            confirmed_qtys = qty_cols[1]

                    for sub_idx, s_item in enumerate(sub_items):
                        code = s_item['sku_code']
                        if code in seen_codes:
                            continue
                        seen_codes.add(code)
                        qty_val = confirmed_qtys[sub_idx] if sub_idx < len(confirmed_qtys) else 0
                        order_entry['items'].append({
                            'sku_code': code,
                            'sku_name': s_item['sku_name'],
                            'weight_kg': s_item['weight_kg'],
                            'qty': qty_val,
                        })

    result_orders = []
    for o_no, entry in orders_map.items():
        if entry['items']:
            result_orders.append({
                'order_no': entry['order_no'],
                'delivery_date': entry['delivery_date'],
                'fc_name': entry['fc_name'],
                'items': entry['items'],
            })

    if not result_orders:
        raise ValueError('PDF에서 유효한 발주번호 및 상품 목록을 추출하지 못했습니다.')

    return result_orders


def get_gspread_client():
    if 'gcp_service_account' not in st.secrets:
        raise ValueError('Streamlit Secrets에 [gcp_service_account] 설정이 없습니다.')
    scopes = [
        'https://www.googleapis.com/auth/spreadsheets',
        'https://www.googleapis.com/auth/drive',
    ]
    creds = Credentials.from_service_account_info(dict(st.secrets['gcp_service_account']), scopes=scopes)
    return gspread.authorize(creds)


def apply_sheet_formatting(ws, product_start_row, num_products, sum_row, basket_title_row, basket_start_row):
    """
    12.16 예시 시트 규격에 맞춰 줄무늬 배경색(흰색 / 연한 회색 교차) 및 테두리 적용
    - 좌측 표: A{product_start_row}:J{sum_row - 1}
    - 우측 파렛트 표: L{product_start_row}:AH{sum_row - 1}
    """
    sheet_id = ws.id
    requests = []

    white_bg = {'red': 1.0, 'green': 1.0, 'blue': 1.0}
    zebra_bg = {'red': 0.949, 'green': 0.957, 'blue': 0.969}  # #F2F4F7 연한 회색
    total_bg = {'red': 0.851, 'green': 0.882, 'blue': 0.949}  # #D9E1F2 합계 행 배경
    thin_border = {
        'style': 'SOLID',
        'width': 1,
        'color': {'red': 0.75, 'green': 0.75, 'blue': 0.75}
    }

    # 1) 상품 행 교차 색상(줄무늬) 및 테두리 적용 (좌측 A~J, 우측 L~AH)
    for idx in range(num_products):
        r_zero = (product_start_row - 1) + idx
        bg = white_bg if idx % 2 == 0 else zebra_bg
        for start_c, end_c in [(0, 10), (11, 34)]:  # A:J (0~10), L:AH (11~34)
            requests.append({
                'repeatCell': {
                    'range': {
                        'sheetId': sheet_id,
                        'startRowIndex': r_zero,
                        'endRowIndex': r_zero + 1,
                        'startColumnIndex': start_c,
                        'endColumnIndex': end_c,
                    },
                    'cell': {
                        'userEnteredFormat': {
                            'backgroundColor': bg,
                            'borders': {
                                'top': thin_border,
                                'bottom': thin_border,
                                'left': thin_border,
                                'right': thin_border,
                            }
                        }
                    },
                    'fields': 'userEnteredFormat(backgroundColor,borders)'
                }
            })

    # 2) 합계 행 스타일 (A:J, L:AH)
    sum_r_zero = sum_row - 1
    for start_c, end_c in [(0, 10), (11, 34)]:
        requests.append({
            'repeatCell': {
                'range': {
                    'sheetId': sheet_id,
                    'startRowIndex': sum_r_zero,
                    'endRowIndex': sum_r_zero + 1,
                    'startColumnIndex': start_c,
                    'endColumnIndex': end_c,
                },
                'cell': {
                    'userEnteredFormat': {
                        'backgroundColor': total_bg,
                        'textFormat': {'bold': True},
                        'borders': {
                            'top': thin_border,
                            'bottom': thin_border,
                            'left': thin_border,
                            'right': thin_border,
                        }
                    }
                },
                'fields': 'userEnteredFormat(backgroundColor,textFormat.bold,borders)'
            }
        })

    # 3) 하단 과일팩 바구니 표 스타일 (B~E열)
    b_head_zero = basket_title_row - 1
    b_end_zero = basket_start_row - 1 + len(BASKET_PRODUCTS)
    requests.append({
        'repeatCell': {
            'range': {
                'sheetId': sheet_id,
                'startRowIndex': b_head_zero,
                'endRowIndex': b_head_zero + 1,
                'startColumnIndex': 1,
                'endColumnIndex': 5,
            },
            'cell': {
                'userEnteredFormat': {
                    'backgroundColor': total_bg,
                    'textFormat': {'bold': True},
                    'borders': {
                        'top': thin_border,
                        'bottom': thin_border,
                        'left': thin_border,
                        'right': thin_border,
                    }
                }
            },
            'fields': 'userEnteredFormat(backgroundColor,textFormat.bold,borders)'
        }
    })
    for idx in range(len(BASKET_PRODUCTS)):
        r_zero = (basket_start_row - 1) + idx
        bg = white_bg if idx % 2 == 0 else zebra_bg
        requests.append({
            'repeatCell': {
                'range': {
                    'sheetId': sheet_id,
                    'startRowIndex': r_zero,
                    'endRowIndex': r_zero + 1,
                    'startColumnIndex': 1,
                    'endColumnIndex': 5,
                },
                'cell': {
                    'userEnteredFormat': {
                        'backgroundColor': bg,
                        'borders': {
                            'top': thin_border,
                            'bottom': thin_border,
                            'left': thin_border,
                            'right': thin_border,
                        }
                    }
                },
                'fields': 'userEnteredFormat(backgroundColor,borders)'
            }
        })

    if requests:
        ws.spreadsheet.batch_update({'requests': requests})


def sync_orders_to_google_sheet(parsed_orders):
    """
    12.16 예시 시트 구조를 그대로 복제·유지하면서 입고예정일 탭에 발주 데이터 반영:
    - A: 상품코드(오름차순), B: 상품명, C: 개당무게, D~H: 발주1~발주5, I: 합계, J: 무게
    - L2: 입고예정일, M2: 요일
    - L4~: =B4~ (상품명), M4~: =I4~ (수량합계), AH4~: =M4-SUM(N4:AG4) (남은양)
    - 하단 표: 태국 남독마이 망고 4종 바구니 필요 개수 자동 계산
    """
    gc = get_gspread_client()
    sh = gc.open_by_key(SPREADSHEET_ID)

    by_date = {}
    for order in parsed_orders:
        d = order['delivery_date']
        by_date.setdefault(d, []).append(order)

    results_summary = []

    for d, orders in sorted(by_date.items()):
        sheet_title = f"{d.month}.{d.day}"
        weekday_str = WEEKDAYS_KR[d.weekday()]
        dotted_str = f"{d.year}. {d.month}. {d.day}"

        existing_titles = [ws.title for ws in sh.worksheets()]
        is_new_sheet = sheet_title not in existing_titles

        if is_new_sheet:
            if TEMPLATE_SHEET_NAME not in existing_titles:
                raise ValueError(f"기준 시트('{TEMPLATE_SHEET_NAME}')를 찾을 수 없습니다.")
            template_ws = sh.worksheet(TEMPLATE_SHEET_NAME)
            ws = sh.duplicate_sheet(
                source_sheet_id=template_ws.id,
                insert_sheet_index=0,
                new_sheet_name=sheet_title,
            )
        else:
            ws = sh.worksheet(sheet_title)

        all_values = ws.get_all_values()

        # 기존 데이터 로드 (기존 탭에 이미 발주 데이터가 들어있는 경우)
        order_slots = []          # [{'label': '발주1(150095673)', 'order_no': '150095673', 'qtys': {sku_code: qty}}]
        product_catalog = {}      # sku_code -> {'sku_name': ..., 'weight_kg': ...}

        if not is_new_sheet and len(all_values) >= 4:
            header_row = all_values[2]  # 3행: A=상품코드, B=상품명, C=개당무게, D~H=발주1~5
            slot_cols = []
            for c_idx in range(3, min(8, len(header_row))):  # D(3) ~ H(7)
                h_val = str(header_row[c_idx]).strip()
                m_no = re.search(r'\((\d+)\)', h_val)
                if m_no:
                    o_no = m_no.group(1)
                    slot_cols.append((c_idx, len(order_slots)))
                    order_slots.append({'label': h_val, 'order_no': o_no, 'qtys': {}})

            for r_idx in range(3, len(all_values)):
                row = all_values[r_idx]
                col_a = str(row[0]).strip() if len(row) > 0 else ''
                col_b = str(row[1]).strip() if len(row) > 1 else ''
                if col_a == '합계' or col_b == '합계' or (not col_a and not col_b):
                    break
                sku_c = col_a if col_a else f"EXIST_{r_idx:04d}_{col_b}"
                w_val = str(row[2]).strip() if len(row) > 2 else '0'
                try:
                    w_num = float(w_val) if w_val else extract_weight_kg(col_b)
                except ValueError:
                    w_num = extract_weight_kg(col_b)

                product_catalog[sku_c] = {
                    'sku_name': col_b,
                    'weight_kg': int(w_num) if float(w_num).is_integer() else w_num,
                }
                for c_idx, slot_idx in slot_cols:
                    raw_q = str(row[c_idx]).strip() if len(row) > c_idx else ''
                    q_num = int(float(raw_q)) if raw_q.replace('.', '', 1).isdigit() else 0
                    order_slots[slot_idx]['qtys'][sku_c] = q_num

        existing_order_nos = {s['order_no'] for s in order_slots}
        added_orders = []
        skipped_orders = []
        overflow_orders = []

        for order in orders:
            order_no = order['order_no']
            if order_no in existing_order_nos:
                skipped_orders.append(order_no)
                continue
            if len(order_slots) >= MAX_ORDERS_PER_SHEET:
                overflow_orders.append(order_no)
                continue

            existing_order_nos.add(order_no)
            added_orders.append(order_no)
            slot_num = len(order_slots) + 1
            new_slot = {
                'label': f"발주{slot_num}({order_no})",
                'order_no': order_no,
                'qtys': {},
            }

            for item in order['items']:
                code = item['sku_code']
                product_catalog[code] = {
                    'sku_name': item['sku_name'],
                    'weight_kg': item['weight_kg'],
                }
                new_slot['qtys'][code] = item['qty']

            order_slots.append(new_slot)

        if not is_new_sheet and not added_orders:
            results_summary.append({
                'sheet_title': sheet_title,
                'is_new': False,
                'added_orders': [],
                'skipped_orders': skipped_orders,
                'overflow_orders': overflow_orders,
                'order_count': len(order_slots),
                'product_count': len(product_catalog),
            })
            continue

        # 상품코드 기준 오름차순 정렬
        sorted_codes = sorted(
            product_catalog.keys(),
            key=lambda c: (0, int(c)) if str(c).isdigit() else (1, str(c))
        )
        num_products = len(sorted_codes)
        start_row = 4
        end_product_row = start_row + num_products - 1
        sum_row = end_product_row + 1
        basket_title_row = sum_row + 2
        basket_start_row = basket_title_row + 1

        # 기존 예시 잔여 데이터 초기화 (A3:M35 및 L4:M35, AH4:AH35)
        ws.batch_clear(["A3:J35", "L4:M35", "AH4:AH35"])

        updates = []

        # 1) 상단 날짜 및 요일 (L2, M2) + A2:C2 기본 정보 유지
        updates.append({
            'range': 'A2:C2',
            'values': [[dotted_str, weekday_str, '쿠팡']]
        })
        updates.append({
            'range': 'L2:N2',
            'values': [[dotted_str, weekday_str, '쿠팡']]
        })

        # 2) 3행 헤더 (A3:J3) - 발주1 ~ 발주5 고정 5칸
        order_headers = []
        for idx in range(MAX_ORDERS_PER_SHEET):
            if idx < len(order_slots):
                order_headers.append(order_slots[idx]['label'])
            else:
                order_headers.append(f"발주{idx + 1}")

        updates.append({
            'range': 'A3:J3',
            'values': [['상품코드', '상품명', '개당무게'] + order_headers + ['합계', '무게']]
        })

        # 3) 상품별 행 (4행~) 및 우측 L/M/AH 수식
        left_rows = []
        right_lm_rows = []
        right_ah_rows = []

        for idx, code in enumerate(sorted_codes):
            r = start_row + idx
            info = product_catalog[code]
            qty_cells = []
            for s_idx in range(MAX_ORDERS_PER_SHEET):
                if s_idx < len(order_slots):
                    q = order_slots[s_idx]['qtys'].get(code, 0)
                    qty_cells.append(q if q > 0 else '')
                else:
                    qty_cells.append('')

            sum_formula = f"=SUM(D{r}:H{r})"
            weight_formula = f"=C{r}*I{r}"
            left_rows.append([code, info['sku_name'], info['weight_kg']] + qty_cells + [sum_formula, weight_formula])

            # 우측 파렛트 표: L열=상품명(=B4), M열=수량(=I4), AH열=남은양(=M4-SUM(N4:AG4))
            right_lm_rows.append([f"=B{r}", f"=I{r}"])
            right_ah_rows.append([f"=M{r}-SUM(N{r}:AG{r})"])

        # 합계 행 (sum_row)
        order_sum_formulas = [
            f"=SUM({col_idx_to_letter(c)}{start_row}:{col_idx_to_letter(c)}{end_product_row})"
            for c in range(4, 9)  # D(4) ~ H(8)
        ]
        total_qty_formula = f"=SUM(I{start_row}:I{end_product_row})"
        total_weight_formula = f"=SUM(J{start_row}:J{end_product_row})"
        left_rows.append(['', '합계', ''] + order_sum_formulas + [total_qty_formula, total_weight_formula])

        # 우측 파렛트 표 합계 행 (L{sum_row}:AH{sum_row})
        pallet_col_sums = [
            f"=SUM({col_idx_to_letter(c)}{start_row}:{col_idx_to_letter(c)}{end_product_row})"
            for c in range(13, 35)  # M(13) ~ AH(34)
        ]

        updates.append({
            'range': f"A{start_row}:J{sum_row}",
            'values': left_rows
        })
        updates.append({
            'range': f"L{start_row}:M{end_product_row}",
            'values': right_lm_rows
        })
        updates.append({
            'range': f"AH{start_row}:AH{end_product_row}",
            'values': right_ah_rows
        })
        updates.append({
            'range': f"L{sum_row}:AH{sum_row}",
            'values': [['합계'] + pallet_col_sums]
        })

        # 4) 하단 과일팩 바구니 계산 표 (태국 남독마이 망고 4종)
        basket_rows = [
            ['상품명', '발주수량', '바구니에 들어가는 갯수', '필요 바구니 갯수']
        ]
        for b_idx, (b_name, cap_per_basket) in enumerate(BASKET_PRODUCTS):
            br = basket_start_row + b_idx
            # 위쪽 표 B열에서 상품명이 일치하는 행의 I열(발주수량 합계)을 자동으로 가져옴
            qty_lookup_formula = f'=SUMIF($B${start_row}:$B${end_product_row}, B{br}, $I${start_row}:$I${end_product_row})'
            need_basket_formula = f'=ROUNDUP(C{br}/D{br}, 0)'
            basket_rows.append([b_name, qty_lookup_formula, cap_per_basket, need_basket_formula])

        updates.append({
            'range': f"B{basket_title_row}:E{basket_start_row + len(BASKET_PRODUCTS) - 1}",
            'values': basket_rows
        })

        ws.batch_update(updates, value_input_option='USER_ENTERED')

        # 줄무늬 배경색 및 테두리 서식 적용
        apply_sheet_formatting(ws, start_row, num_products, sum_row, basket_title_row, basket_start_row)

        results_summary.append({
            'sheet_title': sheet_title,
            'is_new': is_new_sheet,
            'added_orders': added_orders,
            'skipped_orders': skipped_orders,
            'overflow_orders': overflow_orders,
            'order_count': len(order_slots),
            'product_count': num_products,
        })

    return results_summary


def load_products_from_github():
    url = f"{GITHUB_PRODUCTS_URL}?v={int(time.time())}"
    request = Request(url, headers={
        'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64)',
        'Cache-Control': 'no-cache',
        'Pragma': 'no-cache',
    })
    with urlopen(request, timeout=15) as response:
        raw_bytes = response.read()
    raw = json.loads(raw_bytes.decode('utf-8-sig'))
    return validate_products(raw)


def load_products_file():
    if not PRODUCTS_PATH.exists():
        return []
    with open(PRODUCTS_PATH, 'r', encoding='utf-8-sig') as f:
        raw = json.load(f)
    return validate_products(raw)


def initialize_products():
    try:
        return load_products_from_github(), 'GitHub', None
    except Exception as github_error:
        try:
            fallback = load_products_file()
            return fallback, '앱 내 예비 JSON', f'GitHub 상품 목록을 읽지 못했습니다: {github_error}'
        except Exception as local_error:
            return [], '불러오기 실패', (
                f'GitHub 상품 목록과 앱 내 예비 JSON을 모두 읽지 못했습니다. '
                f'GitHub 오류: {github_error} / 예비 JSON 오류: {local_error}'
            )


def validate_products(raw):
    if isinstance(raw, dict):
        raw = raw.get('products', [])
    if not isinstance(raw, list):
        raise ValueError('JSON은 products 배열을 포함해야 합니다.')
    result, seen = [], set()
    for i, item in enumerate(raw, start=1):
        if not isinstance(item, dict):
            raise ValueError(f'{i}번째 상품 형식이 올바르지 않습니다.')
        sku = str(item.get('sku_no', '')).strip()
        name = str(item.get('sku_name', '')).strip()
        active = item.get('active', True)
        if not sku or not name:
            raise ValueError(f'{i}번째 상품의 SKU No 또는 SKU Name이 비어 있습니다.')
        if sku in seen:
            raise ValueError(f'SKU No 중복: {sku}')
        if not isinstance(active, bool):
            raise ValueError(f'{sku}의 active 값은 true 또는 false여야 합니다.')
        seen.add(sku)
        result.append({'sku_no': sku, 'sku_name': name, 'active': active})
    return result


def replace_text(shape, new_text):
    if not shape.has_text_frame:
        return
    tf = shape.text_frame
    if not tf.paragraphs:
        tf.text = new_text
        return
    p = tf.paragraphs[0]
    if p.runs:
        p.runs[0].text = new_text
        for run in p.runs[1:]:
            run.text = ''
    else:
        p.text = new_text
    for para in tf.paragraphs[1:]:
        for run in para.runs:
            run.text = ''


def set_cell(cell, value):
    text = cell_text(value)
    tf = cell.text_frame
    if not tf.paragraphs:
        cell.text = text
        return
    p = tf.paragraphs[0]
    if p.runs:
        p.runs[0].text = text
        for r in p.runs[1:]:
            r.text = ''
    else:
        p.text = text
    for para in tf.paragraphs[1:]:
        for r in para.runs:
            r.text = ''


def clone_slide(prs, source_slide):
    slide = prs.slides.add_slide(source_slide.slide_layout)
    for shp in list(slide.shapes):
        shp._element.getparent().remove(shp._element)
    for shp in source_slide.shapes:
        newel = deepcopy(shp.element)
        slide.shapes._spTree.insert_element_before(newel, 'p:extLst')
    for rel in source_slide.part.rels.values():
        if 'notesSlide' not in rel.reltype and 'slideLayout' not in rel.reltype:
            try:
                slide.part.rels.add_relationship(rel.reltype, rel._target, rel.rId, is_external=rel.is_external)
            except Exception:
                pass
    return slide


def rebuild_table(table, records):
    while len(table.rows) > 2:
        table._tbl.remove(table.rows[len(table.rows) - 1]._tr)
    template_tr = deepcopy(table.rows[1]._tr)
    if records:
        for i, rec in enumerate(records):
            if i == 0:
                row = table.rows[1]
            else:
                new_tr = table._tbl.add_tr(height=template_tr.h)
                for tc in list(new_tr.tc_lst):
                    new_tr.remove(tc)
                for tc in template_tr.tc_lst:
                    new_tr.append(deepcopy(tc))
                row = table.rows[len(table.rows) - 1]
            vals = [i + 1, rec['SKU No'], rec['SKU NAME'], rec['box수량'], rec['수량'], rec['제조일자']]
            for c, val in zip(row.cells, vals):
                set_cell(c, val)
    else:
        for c, val in zip(table.rows[1].cells, ['', '', '자료 없음', '', '', '']):
            set_cell(c, val)


def make_ppt(template_path, meta, records):
    prs = Presentation(template_path)
    if not prs.slides:
        raise ValueError('PPT 템플릿에 슬라이드가 없습니다.')
    first = prs.slides[0]
    slide_id_list = prs.slides._sldIdLst
    for sid in list(slide_id_list)[1:]:
        prs.part.drop_rel(sid.rId)
        slide_id_list.remove(sid)
    grouped = {}
    for rec in records:
        grouped.setdefault(str(rec['파렛트']), []).append(rec)
    keys = sorted(grouped, key=lambda x: (0, int(x)) if str(x).isdigit() else (1, str(x)))
    total = len(keys)
    for n, key in enumerate(keys, start=1):
        slide = first if n == 1 else clone_slide(prs, first)
        box_total = 0.0
        for r in grouped[key]:
            try:
                box_total += float(str(r['box수량'] or 0).replace(',', '').strip() or 0)
            except (TypeError, ValueError):
                raise ValueError(f'파렛트 {key}의 BOX 수량이 숫자가 아닙니다: {r["box수량"]}')
        box_label = str(int(box_total)) if box_total.is_integer() else str(box_total)
        for shape in slide.shapes:
            if shape.has_text_frame:
                if shape.text.startswith('  6 - 1') or ('총 박스수량' in shape.text and 'BOX' in shape.text):
                    replace_text(shape, f'  {total} - {n}                     / 총 박스수량  (   {box_label}   BOX)')
                elif '입고예정일자' in shape.text and '발주번호' in shape.text:
                    text = (f'입고예정일자 (   {korean_date(meta["입고예정일자"])}  )   / 납품센터명 (      {meta["납품센터명"]}  )\n'
                            f'업체명    ( 주식회사 봉우리   )\t  발주센터명 (\t {meta["발주센터명"]} )\n'
                            f'발주번호      ({meta["발주번호"]} )')
                    replace_text(shape, text)
            if shape.has_table:
                rebuild_table(shape.table, [dict(r, 제조일자=dotted_date(meta['입고예정일자'])) for r in grouped[key]])
    out = BytesIO()
    prs.save(out)
    out.seek(0)
    return out, total, len(records)


def validate_job(meta, records):
    missing = [k for k in ('입고예정일자', '납품센터명', '발주센터명', '발주번호') if not str(meta.get(k, '')).strip()]
    if missing:
        raise ValueError('기본 정보가 비어 있습니다: ' + ', '.join(missing))
    if not records:
        raise ValueError('입력된 상품이 없습니다.')
    for i, rec in enumerate(records, start=1):
        if not str(rec.get('SKU No', '')).strip() or not str(rec.get('SKU NAME', '')).strip():
            raise ValueError(f'{i}번째 상품의 SKU 정보가 비어 있습니다.')
        for field in ('box수량', '수량'):
            try:
                if float(str(rec.get(field, 0)).replace(',', '')) < 0:
                    raise ValueError
            except Exception:
                raise ValueError(f'{i}번째 상품의 {field}은 0 이상의 숫자여야 합니다.')


# 세션 상태 초기화
if 'products' not in st.session_state:
    initial_products, initial_source, initial_error = initialize_products()
    st.session_state.products = initial_products
    st.session_state.products_source = initial_source
    st.session_state.products_load_error = initial_error
if 'pallet_items' not in st.session_state:
    st.session_state.pallet_items = {}
if 'next_item_id' not in st.session_state:
    st.session_state.next_item_id = 1


def sync_box_qty(pallet_no, item_id):
    qty_key = f'manual_qty_{pallet_no}_{item_id}'
    box_key = f'manual_box_{pallet_no}_{item_id}'
    if qty_key in st.session_state:
        st.session_state[box_key] = st.session_state[qty_key]


st.title('📦 쿠팡 파렛트 적재리스트 생성기')
st.write('발주서 PDF 구글 시트 자동 정리 및 파렛트 적재리스트 PPT 생성 프로그램입니다.')

if not TEMPLATE_PATH.exists():
    st.error('PPT 양식 파일을 찾을 수 없습니다. GitHub 저장소에 “쿠팡 파렛트 양식.pptx” 파일이 있는지 확인해 주세요.')
else:
    tab_pdf_sheet, tab_manual, tab_products = st.tabs([
        '📥 1. 발주서 → 구글시트',
        '✍️ 2. 파렛트 직접 입력',
        '🗂️ 3. 상품 관리'
    ])

    # ==========================================
    # 탭 1: 쿠팡 발주서 PDF -> 구글 시트 자동 입력
    # ==========================================
    with tab_pdf_sheet:
        st.subheader('쿠팡 거래명세서(발주서) PDF → 구글 시트 자동 등록')
        st.write('개별 발주서 PDF 여러 개 또는 여러 발주서가 합쳐진 통합 PDF를 업로드하면 발주번호별로 자동 구분하여 입고예정일 탭(최대 발주1~5)에 반영합니다.')

        uploaded_pdfs = st.file_uploader(
            '쿠팡 발주서 PDF 선택 (개별 파일 여러 개 또는 통합 파일 1개 모두 가능)',
            type=['pdf'],
            accept_multiple_files=True,
            key='coupang_pdf_upload'
        )

        if uploaded_pdfs:
            parsed_list = []
            seen_upload_nos = set()
            parse_errors = []
            for pdf_file in uploaded_pdfs:
                try:
                    extracted_orders = parse_coupang_order_pdf(pdf_file.getvalue())
                    for parsed in extracted_orders:
                        if parsed['order_no'] in seen_upload_nos:
                            st.warning(f"{pdf_file.name}: 발주번호 {parsed['order_no']}가 중복 포함되어 1건만 반영합니다.")
                            continue
                        seen_upload_nos.add(parsed['order_no'])
                        parsed_list.append(parsed)
                except Exception as e:
                    parse_errors.append(f"{pdf_file.name}: {e}")

            for err in parse_errors:
                st.error(err)

            if parsed_list:
                for p_order in parsed_list:
                    d_str = p_order['delivery_date'].strftime('%Y-%m-%d')
                    tab_name = f"{p_order['delivery_date'].month}.{p_order['delivery_date'].day}"
                    with st.expander(f"발주번호 {p_order['order_no']} | 입고예정일: {d_str} (시트탭: {tab_name}) | 총 {len(p_order['items'])}개 품목", expanded=True):
                        preview_rows = [
                            {
                                '상품코드': it['sku_code'],
                                '정제된 상품명': it['sku_name'],
                                '개당무게(kg)': it['weight_kg'],
                                '업체발주확정수량': it['qty']
                            }
                            for it in p_order['items']
                        ]
                        st.dataframe(preview_rows, use_container_width=True, hide_index=True)

                if st.button('🚀 구글 시트에 자동 반영하기', type='primary', use_container_width=True):
                    try:
                        with st.spinner('구글 시트에 시트 생성 및 데이터를 입력하고 있습니다...'):
                            summaries = sync_orders_to_google_sheet(parsed_list)
                        for s in summaries:
                            if s['added_orders']:
                                action_txt = '새 시트 생성 완료' if s['is_new'] else '신규 발주 추가 완료'
                                added_str = ', '.join(s['added_orders'])
                                st.success(f"[{s['sheet_title']}] {action_txt} (추가된 발주: {added_str}) — 현재 총 발주 {s['order_count']}건, 품목 {s['product_count']}개")
                            if s['skipped_orders']:
                                skipped_str = ', '.join(s['skipped_orders'])
                                st.info(f"[{s['sheet_title']}] 이미 등록된 발주번호({skipped_str})는 중복 추가하지 않고 건너뛰었습니다.")
                            if s.get('overflow_orders'):
                                ov_str = ', '.join(s['overflow_orders'])
                                st.warning(f"[{s['sheet_title']}] 최대 발주 개수(5개)를 초과하여 다음 발주번호는 추가되지 않았습니다: {ov_str}")
                        st.markdown(f"[👉 쿠팡발주계산 구글 시트 바로 열기](https://docs.google.com/spreadsheets/d/{SPREADSHEET_ID}/edit)")
                    except Exception as exc:
                        st.error(f'구글 시트 반영 중 오류가 발생했습니다: {exc}')

    # ==========================================
    # 탭 2: 직접 입력
    # ==========================================
    with tab_manual:
        st.subheader('납품 기본정보')
        c1, c2 = st.columns(2)
        delivery_date = c1.date_input('입고예정일자', value=date.today())
        order_no = c2.text_input('발주번호')

        if 'delivery_center' not in st.session_state:
            st.session_state.delivery_center = '인천17센터'
        if 'order_center' not in st.session_state:
            st.session_state.order_center = '인천17센터'

        c3, c4 = st.columns(2)
        delivery_center = c3.text_input('납품센터명', key='delivery_center')
        order_center = c4.text_input('발주센터명', key='order_center')

        st.caption('업체명: 주식회사 봉우리 (자동 입력) · 제조일자는 입고예정일자와 동일하게 자동 적용됩니다.')
        st.divider()
        st.subheader('파렛트별 상품 배치')
        pallet_count = st.number_input('파렛트 개수', min_value=1, max_value=50, value=6, step=1)

        active_products = [p for p in st.session_state.products if p['active']]
        if not active_products:
            st.warning('사용 중인 상품이 없습니다. 상품 관리 메뉴에서 상품을 등록하거나 사용 중으로 변경해 주세요.')
        else:
            sorted_active_products = sorted(
                active_products,
                key=lambda p: int(p['sku_no']) if str(p['sku_no']).isdigit() else str(p['sku_no'])
            )
            product_labels = {f"{p['sku_no']} | {p['sku_name']}": p for p in sorted_active_products}
            labels = list(product_labels.keys())
            manual_records = []

            for pallet_no in range(1, int(pallet_count) + 1):
                with st.expander(f'파렛트 {pallet_no}', expanded=(pallet_no == 1)):
                    if pallet_no not in st.session_state.pallet_items:
                        st.session_state.pallet_items[pallet_no] = [st.session_state.next_item_id]
                        st.session_state.next_item_id += 1
                    item_ids = st.session_state.pallet_items[pallet_no]
                    st.caption('상품                                      BOX 수량                 수량')
                    for item_id in list(item_ids):
                        a, b, c, d = st.columns([3.5, 1, 1, 0.35])
                        selected_label = a.selectbox('상품', labels, key=f'manual_product_{pallet_no}_{item_id}', label_visibility='collapsed')

                        box_key = f'manual_box_{pallet_no}_{item_id}'
                        qty_key = f'manual_qty_{pallet_no}_{item_id}'

                        if box_key not in st.session_state:
                            st.session_state[box_key] = 0
                        if qty_key not in st.session_state:
                            st.session_state[qty_key] = 0

                        qty = c.number_input(
                            '수량', min_value=0, step=1,
                            key=qty_key,
                            on_change=sync_box_qty,
                            args=(pallet_no, item_id),
                            label_visibility='collapsed'
                        )
                        box_qty = b.number_input(
                            'BOX 수량', min_value=0, step=1,
                            key=box_key,
                            label_visibility='collapsed'
                        )

                        if d.button('✕', key=f'delete_item_{pallet_no}_{item_id}', help='이 상품 행 삭제', use_container_width=True):
                            st.session_state.pallet_items[pallet_no].remove(item_id)
                            st.rerun()

                        chosen = product_labels[selected_label]
                        manual_records.append({'파렛트': str(pallet_no), 'SKU No': chosen['sku_no'], 'SKU NAME': chosen['sku_name'], 'box수량': box_qty, '수량': qty, '제조일자': dotted_date(delivery_date)})

                    if st.button('＋ 상품 추가', key=f'add_row_{pallet_no}', use_container_width=True):
                        st.session_state.pallet_items[pallet_no].append(st.session_state.next_item_id)
                        st.session_state.next_item_id += 1
                        st.rerun()
                    if not st.session_state.pallet_items[pallet_no]:
                        st.caption('등록된 상품 행이 없습니다. 상품 추가를 눌러주세요.')
            st.divider()
            st.subheader('PPT 생성')
            if st.button('📦 직접 입력한 내용으로 PPT 만들기', type='primary', use_container_width=True):
                try:
                    meta = {'입고예정일자': delivery_date.strftime('%Y-%m-%d'), '납품센터명': delivery_center.strip(), '발주센터명': order_center.strip(), '발주번호': order_no.strip()}
                    validate_job(meta, manual_records)
                    with st.spinner('PPT를 생성하고 있습니다...'):
                        result, pallet_total, row_total = make_ppt(TEMPLATE_PATH, meta, manual_records)
                    st.success(f'완료! 파렛트 {pallet_total}개, 상품 행 {row_total}개를 처리했습니다.')
                    st.download_button('📥 완성된 PPT 다운로드', data=result.getvalue(), file_name=f'쿠팡_파렛트적재리스트_{delivery_date.strftime("%Y%m%d")}.pptx', mime='application/vnd.openxmlformats-officedocument.presentationml.presentation', use_container_width=True, key='manual_ppt_download')
                except Exception as exc:
                    st.error(f'PPT를 생성하지 못했습니다: {exc}')

    # ==========================================
    # 탭 3: 상품 관리
    # ==========================================
    with tab_products:
        st.subheader('상품 목록 관리')
        st.caption('상품 목록 원본은 GitHub 저장소의 products.json입니다. 사이트 접속 시 자동으로 불러오며, 중지 상품은 파렛트 입력 드롭다운에 표시되지 않습니다.')
        st.caption('GitHub 원본: ccfeel2-beep/coupangpallet · main / products.json')

        if st.session_state.get('products_load_error'):
            st.warning(st.session_state.products_load_error)
        else:
            st.success(f"상품 목록을 {st.session_state.get('products_source', 'GitHub')}에서 불러왔습니다.")

        if st.button('🔄 GitHub 상품 목록 새로고침', use_container_width=True):
            try:
                latest_products = load_products_from_github()
                st.session_state.products = latest_products
                st.session_state.products_source = 'GitHub'
                st.session_state.products_load_error = None
                st.success(f'GitHub에서 상품 {len(latest_products)}개를 불러왔습니다.')
                st.rerun()
            except Exception as exc:
                st.error(f'GitHub 상품 목록을 새로고침하지 못했습니다. 현재 화면의 상품 목록은 유지됩니다. 오류: {exc}')

        with st.form('add_product_form', clear_on_submit=True):
            c1, c2 = st.columns(2)
            new_sku = c1.text_input('SKU No', placeholder='예: 10001')
            new_name = c2.text_input('SKU Name', placeholder='예: 태국 망고 5kg')
            add_clicked = st.form_submit_button('상품 등록', type='primary', use_container_width=True)
        if add_clicked:
            sku, name = new_sku.strip(), new_name.strip()
            if not sku or not name:
                st.error('SKU No와 SKU Name을 모두 입력해 주세요.')
            elif any(p['sku_no'] == sku for p in st.session_state.products):
                st.error('이미 등록된 SKU No입니다.')
            else:
                st.session_state.products.append({'sku_no': sku, 'sku_name': name, 'active': True})
                st.success(f'{sku} 상품을 등록했습니다. GitHub에 반영하려면 아래 JSON을 다운로드해 저장소의 products.json을 교체해 주세요.')
                st.rerun()

        if st.session_state.products:
            st.markdown('**등록된 상품**')
            for idx, product in enumerate(st.session_state.products):
                with st.container(border=True):
                    c1, c2, c3 = st.columns([1.1, 2.2, 1.2])
                    c1.write(product['sku_no'])
                    c2.write(product['sku_name'])
                    status_options = ['사용 중', '중지']
                    selected = c3.selectbox('상태', status_options, index=0 if product['active'] else 1, key=f"product_status_{product['sku_no']}", label_visibility='collapsed')
                    new_active = selected == '사용 중'
                    if new_active != product['active']:
                        st.session_state.products[idx]['active'] = new_active
                        st.rerun()
        else:
            st.warning('등록된 상품이 없습니다. 위에서 상품을 먼저 추가해 주세요.')

        st.divider()
        st.markdown('**GitHub에 저장할 상품 목록 다운로드**')
        json_data = json.dumps({'products': st.session_state.products}, ensure_ascii=False, indent=2).encode('utf-8')
        st.download_button('⬇️ 현재 상품 목록 JSON 다운로드', data=json_data, file_name='products.json', mime='application/json', use_container_width=True)
        st.warning('상품을 추가하거나 사용/중지 상태를 변경한 뒤 JSON을 다운로드하고, GitHub 저장소의 최상위 products.json 파일을 교체해 Commit changes를 눌러 주세요.')

st.divider()
st.caption('주의: 실제 납품 전에 생성된 PPT의 품목, 수량, 박스 합계와 표 넘침 여부를 확인해 주세요.')
