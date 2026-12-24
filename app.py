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
import openpyxl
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

# 하단 바구니 계산 표 고정 품목 (상품코드, 바구니당 입수량)
BASKET_PRODUCTS = [
    ('27080242', 4),  # 태국 남독마이 망고 1.1kg(4입)(S)
    ('34302994', 6),  # 태국 남독마이 망고 900g (3입/팩)
    ('43530568', 4),  # 태국 남독마이 망고,1.3kg(4입)(L),1개
    ('43530633', 6),  # 태국 남독마이 망고 1.1kg (3입)(XL)
]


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


def format_weight(value):
    try:
        num = float(str(value or 0).replace(',', '').strip() or 0)
        return int(num) if num.is_integer() else round(num, 3)
    except (TypeError, ValueError):
        return 0


def parse_date(value):
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    text = str(value or '').strip()
    date_part_m = re.search(r'(\d{4}[-./]\d{1,2}[-./]\d{1,2})', text)
    if date_part_m:
        text = date_part_m.group(1)
    for fmt in ('%Y-%m-%d', '%Y.%m.%d', '%Y/%m/%d', '%Y%m%d', '%Y년 %m월 %d일'):
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            pass
    raise ValueError(f'날짜 형식을 확인할 수 없습니다: {value}')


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


def build_product_map(products):
    """상품코드(sku_no) 기준 조회용 딕셔너리 생성"""
    return {str(p['sku_no']).strip(): p for p in products}


def parse_coupang_order_excel(file_bytes, product_map):
    """
    쿠팡 엑셀 발주서(PO_*.xlsx) 파싱:
    - C10: 발주번호
    - F13: 입고예정일시
    - C13: 물류센터명
    - A20 표 아래(22행~): B열=상품코드, H열=업체납품가능수량
    - 상품명(sheet_name) 및 중량(weight_kg)은 등록된 상품 목록(products.json)에서 매칭
    """
    wb = openpyxl.load_workbook(BytesIO(file_bytes), data_only=True)
    result_orders = []

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]

        raw_order_no = cell_text(ws['C10'].value)
        raw_delivery_date = ws['F13'].value
        fc_name = cell_text(ws['C13'].value)

        if not raw_order_no or raw_delivery_date is None:
            continue

        order_no = re.sub(r'[^0-9]', '', raw_order_no) or raw_order_no
        delivery_date = parse_date(raw_delivery_date)

        items = []
        seen_codes = set()

        for r in range(21, ws.max_row + 1):
            col_a = cell_text(ws.cell(r, 1).value)
            if col_a == '합계':
                break

            sku_code = cell_text(ws.cell(r, 2).value)  # B열: 상품코드
            raw_qty = ws.cell(r, 8).value              # H열: 업체납품가능수량

            if not sku_code or not re.fullmatch(r'\d{5,12}', sku_code):
                continue
            if sku_code in seen_codes:
                continue

            try:
                qty_val = int(float(str(raw_qty or 0).replace(',', '').strip() or 0))
            except ValueError:
                qty_val = 0

            matched = product_map.get(sku_code)
            if matched:
                display_name = matched.get('sheet_name') or matched.get('sku_name', '')
                weight_kg = format_weight(matched.get('weight_kg', 0))
                is_registered = True
            else:
                # 미등록 상품코드는 누락 방지용으로 임시 표시
                excel_name = cell_text(ws.cell(r, 3).value)
                display_name = f'[미등록] {excel_name}' if excel_name else f'[미등록] {sku_code}'
                weight_kg = 0
                is_registered = False

            seen_codes.add(sku_code)
            items.append({
                'sku_code': sku_code,
                'sku_name': display_name,
                'weight_kg': weight_kg,
                'qty': qty_val,
                'registered': is_registered,
            })

        if items:
            result_orders.append({
                'order_no': order_no,
                'delivery_date': delivery_date,
                'fc_name': fc_name,
                'items': items,
            })

    if not result_orders:
        raise ValueError('엑셀 파일에서 발주번호(C10), 입고예정일(F13) 및 상품 목록(B/H열)을 찾지 못했습니다.')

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
    12.16 예시 시트 규격에 맞춰 서식 정리:
    - 4행(대표 데이터 행)의 전체 서식(정렬, 글자색, 폰트, 소수점 형식 등)을 모든 상품 행에 복사
    - 상품 데이터 행(4행~합계 전행) 교차 줄무늬 배경색 및 행 높이 통일
    - I열(합계)만 굵게 유지
    - 하단 바구니 표(A:E) 서식 통일 및 헤더 줄바꿈(WRAP) 적용
    """
    sheet_id = ws.id
    requests = []

    white_bg = {'red': 1.0, 'green': 1.0, 'blue': 1.0}
    zebra_bg = {'red': 0.949, 'green': 0.957, 'blue': 0.969}  # #F2F4F7 연한 회색
    total_bg = {'red': 0.851, 'green': 0.882, 'blue': 0.949}  # #D9E1F2 합계 행 배경
    black_color = {'red': 0.0, 'green': 0.0, 'blue': 0.0}
    thin_border = {
        'style': 'SOLID',
        'width': 1,
        'color': {'red': 0.75, 'green': 0.75, 'blue': 0.75}
    }

    p_first_zero = product_start_row - 1
    p_end_zero = p_first_zero + num_products

    # 0) 4행(대표 서식 행)의 정렬·글자색·숫자형식·폰트 등을 상품 데이터 행 전체에 복사
    if num_products > 1:
        for start_c, end_c in [(0, 10), (11, 34)]:  # A:J, L:AH
            requests.append({
                'copyPaste': {
                    'source': {
                        'sheetId': sheet_id,
                        'startRowIndex': p_first_zero,
                        'endRowIndex': p_first_zero + 1,
                        'startColumnIndex': start_c,
                        'endColumnIndex': end_c,
                    },
                    'destination': {
                        'sheetId': sheet_id,
                        'startRowIndex': p_first_zero + 1,
                        'endRowIndex': p_end_zero,
                        'startColumnIndex': start_c,
                        'endColumnIndex': end_c,
                    },
                    'pasteType': 'PASTE_FORMAT',
                    'pasteOrientation': 'NORMAL'
                }
            })

    # 1) 상품 데이터 행 교차 줄무늬 + bold 초기화 + 검은 글자색 고정
    for idx in range(num_products):
        r_zero = p_first_zero + idx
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
                            'textFormat': {'bold': False, 'foregroundColor': black_color},
                            'borders': {
                                'top': thin_border,
                                'bottom': thin_border,
                                'left': thin_border,
                                'right': thin_border,
                            }
                        }
                    },
                    'fields': 'userEnteredFormat(backgroundColor,textFormat.bold,textFormat.foregroundColor,borders)'
                }
            })

        # 좌측 표 I열(합계 수량)만 굵게 표시
        requests.append({
            'repeatCell': {
                'range': {
                    'sheetId': sheet_id,
                    'startRowIndex': r_zero,
                    'endRowIndex': r_zero + 1,
                    'startColumnIndex': 8,
                    'endColumnIndex': 9,
                },
                'cell': {
                    'userEnteredFormat': {
                        'textFormat': {'bold': True},
                    }
                },
                'fields': 'userEnteredFormat.textFormat.bold'
            }
        })

    # 상품 데이터 행 높이 통일 (24px)
    requests.append({
        'updateDimensionProperties': {
            'range': {
                'sheetId': sheet_id,
                'dimension': 'ROWS',
                'startIndex': p_first_zero,
                'endIndex': p_end_zero,
            },
            'properties': {
                'pixelSize': 24
            },
            'fields': 'pixelSize'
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
                        'textFormat': {'bold': True, 'foregroundColor': black_color},
                        'borders': {
                            'top': thin_border,
                            'bottom': thin_border,
                            'left': thin_border,
                            'right': thin_border,
                        }
                    }
                },
                'fields': 'userEnteredFormat(backgroundColor,textFormat.bold,textFormat.foregroundColor,borders)'
            }
        })

    # 3) 하단 바구니 표(A:E) 서식 통일: 24번 행(대표 서식)의 서식을 데이터 행 + 합계 행 전체에 복사
    b_head_zero = basket_title_row - 1
    b_first_zero = basket_start_row - 1
    b_total_end_zero = b_first_zero + len(BASKET_PRODUCTS) + 1  # 데이터 4행 + 합계 1행
    ref_row_zero = 23  # 24번 행 (0-based index 23)

    # 헤더 행 스타일 (A:E) + 텍스트 줄바꿈(WRAP)으로 글자 잘림 방지
    requests.append({
        'repeatCell': {
            'range': {
                'sheetId': sheet_id,
                'startRowIndex': b_head_zero,
                'endRowIndex': b_head_zero + 1,
                'startColumnIndex': 0,
                'endColumnIndex': 5,
            },
            'cell': {
                'userEnteredFormat': {
                    'backgroundColor': total_bg,
                    'textFormat': {'bold': True, 'foregroundColor': black_color},
                    'wrapStrategy': 'WRAP',
                    'borders': {
                        'top': thin_border,
                        'bottom': thin_border,
                        'left': thin_border,
                        'right': thin_border,
                    }
                }
            },
            'fields': 'userEnteredFormat(backgroundColor,textFormat.bold,textFormat.foregroundColor,wrapStrategy,borders)'
        }
    })

    # 24번 행 서식을 바구니 데이터 행 + 합계 행 전체에 붙여넣기 (A:E)
    requests.append({
        'copyPaste': {
            'source': {
                'sheetId': sheet_id,
                'startRowIndex': ref_row_zero,
                'endRowIndex': ref_row_zero + 1,
                'startColumnIndex': 0,
                'endColumnIndex': 5,
            },
            'destination': {
                'sheetId': sheet_id,
                'startRowIndex': b_first_zero,
                'endRowIndex': b_total_end_zero,
                'startColumnIndex': 0,
                'endColumnIndex': 5,
            },
            'pasteType': 'PASTE_FORMAT',
            'pasteOrientation': 'NORMAL'
        }
    })

    # 바구니 데이터 행 + 합계 행 높이 동일하게 맞춤 (24px)
    requests.append({
        'updateDimensionProperties': {
            'range': {
                'sheetId': sheet_id,
                'dimension': 'ROWS',
                'startIndex': b_first_zero,
                'endIndex': b_total_end_zero,
            },
            'properties': {
                'pixelSize': 24
            },
            'fields': 'pixelSize'
        }
    })

    if requests:
        ws.spreadsheet.batch_update({'requests': requests})


def sync_orders_to_google_sheet(parsed_orders, product_map):
    """
    12.16 예시 시트 구조를 그대로 복제·유지하면서 입고예정일 탭에 발주 데이터 반영:
    - A: 상품코드(오름차순), B: 상품명, C: 개당무게, D~H: 발주1~발주5, I: 합계, J: 무게
    - L2: 입고예정일, M2: 요일
    - L4~: =B4~ (상품명), M4~: =I4~ (수량합계), AH4~: =M4-SUM(N4:AG4) (남은양)
    - 기존 시트에 발주 추가 시, 이전에 입력한 N4:AG 파렛트 수량이 상품코드를 따라 이동하며
      옛날 합계 행의 SUM 수식은 깨끗하게 지워짐
    - 하단 바구니 표(A:E): 상품코드 기준 매칭 및 합계 자동 계산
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
            ws.show()
        else:
            ws = sh.worksheet(sheet_title)

        all_values = ws.get_all_values()

        order_slots = []
        product_catalog = {}
        # 기존 시트에 입력된 파렛트 수량 백업: {sku_code: [p1, ..., p20]}
        pallet_backup = {}

        if not is_new_sheet and len(all_values) >= 4:
            header_row = all_values[2]
            slot_cols = []
            for c_idx in range(3, min(8, len(header_row))):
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
                # '합계' 행을 만나면 즉시 종료 (옛날 합계 행의 =SUM 수식 백업 방지)
                if col_a == '합계' or col_b == '합계' or (not col_a and not col_b):
                    break
                sku_c = col_a if col_a else f"EXIST_{r_idx:04d}_{col_b}"
                w_val = str(row[2]).strip() if len(row) > 2 else '0'
                w_num = format_weight(w_val)

                # 기존 행도 최신 상품 관리 정보가 있으면 반영
                matched = product_map.get(sku_c)
                product_catalog[sku_c] = {
                    'sku_name': (matched.get('sheet_name') or matched.get('sku_name', col_b)) if matched else col_b,
                    'weight_kg': format_weight(matched.get('weight_kg', w_num)) if matched else w_num,
                }
                for c_idx, slot_idx in slot_cols:
                    raw_q = str(row[c_idx]).strip() if len(row) > c_idx else ''
                    q_num = int(float(raw_q)) if raw_q.replace('.', '', 1).isdigit() else 0
                    order_slots[slot_idx]['qtys'][sku_c] = q_num

                # N열(index 13) ~ AG열(index 32) 파렛트 1~20번 입력값 백업
                p_vals = []
                for p_col in range(13, 33):
                    val = str(row[p_col]).strip() if len(row) > p_col else ''
                    p_vals.append(val)
                pallet_backup[sku_c] = p_vals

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
        basket_end_row = basket_start_row + len(BASKET_PRODUCTS) - 1
        basket_sum_row = basket_end_row + 1

        # 기존 잔여 데이터 및 옛날 합계 행의 SUM 수식까지 모두 깨끗하게 초기화
        clear_ranges = ["A3:J35", "L4:AG35", "AH4:AH35"]
        ws.batch_clear(clear_ranges)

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

        # 3) 상품별 행 (4행~) 및 우측 L/M/N~AG/AH
        left_rows = []
        right_lm_rows = []
        right_pallet_rows = []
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

            # 우측 파렛트 표: L열=상품명(=B4), M열=수량(=I4), N~AG열=백업한 파렛트 수량, AH열=남은양
            right_lm_rows.append([f"=B{r}", f"=I{r}"])
            right_pallet_rows.append(pallet_backup.get(code, [''] * 20))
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
            'range': f"N{start_row}:AG{end_product_row}",
            'values': right_pallet_rows
        })
        updates.append({
            'range': f"AH{start_row}:AH{end_product_row}",
            'values': right_ah_rows
        })
        updates.append({
            'range': f"L{sum_row}:AH{sum_row}",
            'values': [['합계'] + pallet_col_sums]
        })

        # 4) 하단 과일팩 바구니 계산 표 (A:E) — 상품코드 기준 매칭 및 합계
        basket_rows = [
            ['상품코드', '상품명', '발주수량', '바구니에 들어가는 갯수', '필요 바구니 갯수']
        ]
        for b_idx, (b_code, cap_per_basket) in enumerate(BASKET_PRODUCTS):
            br = basket_start_row + b_idx
            matched = product_map.get(b_code)
            b_name = (matched.get('sheet_name') or matched.get('sku_name', '')) if matched else f'[미등록] {b_code}'
            qty_lookup_formula = f'=SUMIF($A${start_row}:$A${end_product_row}, A{br}, $I${start_row}:$I${end_product_row})'
            need_basket_formula = f'=ROUNDUP(C{br}/D{br}, 0)'
            basket_rows.append([b_code, b_name, qty_lookup_formula, cap_per_basket, need_basket_formula])

        # 바구니 표 마지막 줄: D열 '합계', E열 '=SUM(E시작행:E끝행)'
        basket_rows.append(['', '', '', '합계', f'=SUM(E{basket_start_row}:E{basket_end_row})'])

        updates.append({
            'range': f"A{basket_title_row}:E{basket_sum_row}",
            'values': basket_rows
        })

        ws.batch_update(updates, value_input_option='USER_ENTERED')

        # 서식 정리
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
    """
    기존 products.json({sku_no, sku_name, active})과
    신규 products.json({sku_no, sheet_name, sku_name, weight_kg, active}) 모두 호환
    """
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
        sheet_name = str(item.get('sheet_name', '')).strip() or name
        weight_kg = format_weight(item.get('weight_kg', 0))
        active = item.get('active', True)
        if not sku or not name:
            raise ValueError(f'{i}번째 상품의 SKU No 또는 SKU Name이 비어 있습니다.')
        if sku in seen:
            raise ValueError(f'SKU No 중복: {sku}')
        if not isinstance(active, bool):
            raise ValueError(f'{sku}의 active 값은 true 또는 false여야 합니다.')
        seen.add(sku)
        result.append({
            'sku_no': sku,
            'sheet_name': sheet_name,
            'sku_name': name,
            'weight_kg': weight_kg,
            'active': active,
        })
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
st.write('발주서 엑셀 구글 시트 자동 정리 및 파렛트 적재리스트 PPT 생성 프로그램입니다.')

if not TEMPLATE_PATH.exists():
    st.error('PPT 양식 파일을 찾을 수 없습니다. GitHub 저장소에 “쿠팡 파렛트 양식.pptx” 파일이 있는지 확인해 주세요.')
else:
    tab_excel_sheet, tab_manual, tab_products = st.tabs([
        '📥 1. 발주서 → 구글시트',
        '✍️ 2. 파렛트 직접 입력',
        '🗂️ 3. 상품 관리'
    ])

    product_map = build_product_map(st.session_state.products)

    # ==========================================
    # 탭 1: 쿠팡 발주서 엑셀(PO_*.xlsx) -> 구글 시트 자동 입력
    # ==========================================
    with tab_excel_sheet:
        st.subheader('쿠팡 발주서 엑셀(PO_*.xlsx) → 구글 시트 자동 등록')
        st.write('엑셀 발주서에서 상품코드와 수량만 읽고, 상품명과 중량(kg)은 3번 탭에 등록한 상품 정보와 매칭해 구글 시트를 완성합니다.')

        uploaded_excels = st.file_uploader(
            '쿠팡 발주서 엑셀 파일 선택 (여러 개 동시 선택 가능)',
            type=['xlsx'],
            accept_multiple_files=True,
            key='coupang_excel_upload'
        )

        if uploaded_excels:
            parsed_list = []
            seen_upload_nos = set()
            parse_errors = []
            for excel_file in uploaded_excels:
                try:
                    extracted_orders = parse_coupang_order_excel(excel_file.getvalue(), product_map)
                    for parsed in extracted_orders:
                        if parsed['order_no'] in seen_upload_nos:
                            st.warning(f"{excel_file.name}: 발주번호 {parsed['order_no']}가 중복 포함되어 1건만 반영합니다.")
                            continue
                        seen_upload_nos.add(parsed['order_no'])
                        parsed_list.append(parsed)
                except Exception as e:
                    parse_errors.append(f"{excel_file.name}: {e}")

            for err in parse_errors:
                st.error(err)

            if parsed_list:
                unregistered_codes = []
                for p_order in parsed_list:
                    d_str = p_order['delivery_date'].strftime('%Y-%m-%d')
                    tab_name = f"{p_order['delivery_date'].month}.{p_order['delivery_date'].day}"
                    for it in p_order['items']:
                        if not it['registered'] and it['sku_code'] not in unregistered_codes:
                            unregistered_codes.append(it['sku_code'])

                    with st.expander(f"발주번호 {p_order['order_no']} | 입고예정일: {d_str} (시트탭: {tab_name}) | 총 {len(p_order['items'])}개 품목", expanded=True):
                        preview_rows = [
                            {
                                '상품코드': it['sku_code'],
                                '매칭된 시트 상품명': it['sku_name'],
                                '개당무게(kg)': it['weight_kg'],
                                '업체납품가능수량': it['qty'],
                                '등록 상태': '등록됨' if it['registered'] else '미등록'
                            }
                            for it in p_order['items']
                        ]
                        st.dataframe(preview_rows, use_container_width=True, hide_index=True)

                if unregistered_codes:
                    st.warning(
                        f"3번 탭에 등록되지 않은 상품코드가 있습니다 ({', '.join(unregistered_codes)}). "
                        "그대로 반영하면 '[미등록]' 표시와 중량 0으로 들어갑니다. 먼저 3번 탭에서 등록하는 걸 권장해요."
                    )

                if st.button('🚀 구글 시트에 자동 반영하기', type='primary', use_container_width=True):
                    try:
                        with st.spinner('구글 시트에 시트 생성 및 데이터를 입력하고 있습니다...'):
                            summaries = sync_orders_to_google_sheet(parsed_list, product_map)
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
    # 탭 2: 직접 입력 (PPT 생성 시 기존과 동일하게 sku_name 사용)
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
                        manual_records.append({
                            '파렛트': str(pallet_no),
                            'SKU No': chosen['sku_no'],
                            'SKU NAME': chosen['sku_name'],
                            'box수량': box_qty,
                            '수량': qty,
                            '제조일자': dotted_date(delivery_date),
                        })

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
    # 탭 3: 상품 관리 (SKU No, 구글시트 상품명, SKU Name, 중량(kg))
    # ==========================================
    with tab_products:
        st.subheader('상품 목록 관리')
        st.caption('상품코드(SKU No)를 기준으로 구글시트 상품명·중량(kg)은 1번 탭에, SKU Name은 2번 탭 PPT에 사용됩니다.')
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
            c1, c2 = st.columns([1.2, 2.0])
            new_sku = c1.text_input('SKU No (상품코드)', placeholder='예: 27080242')
            new_sheet_name = c2.text_input('구글시트 상품명', placeholder='예: 태국 남독마이 망고 1.1kg(4입)(S)')
            c3, c4 = st.columns([2.0, 1.2])
            new_name = c3.text_input('SKU Name (PPT용 상품명)', placeholder='예: 태국 남독마이 망고 1.1kg(4입)(S)')
            new_weight = c4.number_input('중량(kg)', min_value=0.0, step=0.1, value=0.0, format='%.3f')
            add_clicked = st.form_submit_button('상품 등록', type='primary', use_container_width=True)
        if add_clicked:
            sku = new_sku.strip()
            sheet_n = new_sheet_name.strip()
            sku_n = new_name.strip()
            w_val = format_weight(new_weight)
            if not sku or not sheet_n or not sku_n:
                st.error('SKU No, 구글시트 상품명, SKU Name을 모두 입력해 주세요.')
            elif any(p['sku_no'] == sku for p in st.session_state.products):
                st.error('이미 등록된 SKU No입니다.')
            else:
                st.session_state.products.append({
                    'sku_no': sku,
                    'sheet_name': sheet_n,
                    'sku_name': sku_n,
                    'weight_kg': w_val,
                    'active': True,
                })
                st.success(f'{sku} 상품을 등록했습니다. GitHub에 반영하려면 아래 JSON을 다운로드해 저장소의 products.json을 교체해 주세요.')
                st.rerun()

        if st.session_state.products:
            st.markdown('**등록된 상품 (바로 수정 가능)**')
            for idx, product in enumerate(st.session_state.products):
                with st.container(border=True):
                    c1, c2, c3, c4, c5 = st.columns([1.0, 2.2, 2.2, 0.9, 1.0])
                    c1.write(f"**{product['sku_no']}**")
                    new_sn = c2.text_input(
                        '구글시트 상품명',
                        value=product.get('sheet_name', product['sku_name']),
                        key=f"product_sheet_name_{product['sku_no']}",
                        label_visibility='collapsed'
                    )
                    new_nm = c3.text_input(
                        'SKU Name',
                        value=product['sku_name'],
                        key=f"product_sku_name_{product['sku_no']}",
                        label_visibility='collapsed'
                    )
                    new_wt = c4.number_input(
                        '중량(kg)',
                        min_value=0.0,
                        step=0.1,
                        value=float(product.get('weight_kg', 0)),
                        format='%.3f',
                        key=f"product_weight_{product['sku_no']}",
                        label_visibility='collapsed'
                    )
                    status_options = ['사용 중', '중지']
                    selected = c5.selectbox(
                        '상태',
                        status_options,
                        index=0 if product['active'] else 1,
                        key=f"product_status_{product['sku_no']}",
                        label_visibility='collapsed'
                    )
                    new_active = selected == '사용 중'
                    new_wt_fmt = format_weight(new_wt)
                    if (
                        new_sn.strip() != product.get('sheet_name', product['sku_name'])
                        or new_nm.strip() != product['sku_name']
                        or new_wt_fmt != format_weight(product.get('weight_kg', 0))
                        or new_active != product['active']
                    ):
                        st.session_state.products[idx]['sheet_name'] = new_sn.strip()
                        st.session_state.products[idx]['sku_name'] = new_nm.strip()
                        st.session_state.products[idx]['weight_kg'] = new_wt_fmt
                        st.session_state.products[idx]['active'] = new_active
                        st.rerun()
        else:
            st.warning('등록된 상품이 없습니다. 위에서 상품을 먼저 추가해 주세요.')

        st.divider()
        st.markdown('**GitHub에 저장할 상품 목록 다운로드**')
        json_data = json.dumps({'products': st.session_state.products}, ensure_ascii=False, indent=2).encode('utf-8')
        st.download_button('⬇️ 현재 상품 목록 JSON 다운로드', data=json_data, file_name='products.json', mime='application/json', use_container_width=True)
        st.warning('상품을 추가·수정하거나 사용/중지 상태를 변경한 뒤 JSON을 다운로드하고, GitHub 저장소의 최상위 products.json 파일을 교체해 Commit changes를 눌러 주세요.')

st.divider()
st.caption('주의: 실제 납품 전에 생성된 PPT의 품목, 수량, 박스 합계와 표 넘침 여부를 확인해 주세요.')
