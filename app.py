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
TEMPLATE_SHEET_NAME = '예시시트'
WEEKDAYS_KR = ['월요일', '화요일', '수요일', '목요일', '금요일', '토요일', '일요일']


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
    """1-based 열 번호를 엑셀 열 문자(A, B, ..., AA)로 변환"""
    result = ''
    while idx > 0:
        idx, rem = divmod(idx - 1, 26)
        result = chr(65 + rem) + result
    return result


def clean_product_name(raw_name):
    """[로켓프레시][과일] 이웃마을 등 불필요한 태그 제거 및 깨진 괄호/줄바꿈 정리"""
    text = re.sub(r'\s+', ' ', str(raw_name or '')).strip()
    text = re.sub(r'\[?로켓프레시\]?', '', text)
    text = re.sub(r'\[(?:과일|광일|채소|신선)\]', '', text)
    text = re.sub(r'\[[^\]]*\]', '', text)
    text = text.replace('이웃마을', '')
    text = re.sub(r'^[\]\)\s,]+', '', text)
    text = re.sub(r'\s+', ' ', text).strip()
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
    """쿠팡 거래명세서 PDF에서 바코드(R...) 및 헤더 위치를 기준으로 상품명·중량·확정수량을 정밀 추출"""
    with pdfplumber.open(BytesIO(file_bytes)) as pdf:
        full_text = '\n'.join(page.extract_text() or '' for page in pdf.pages)

        order_no_m = re.search(r'발주번호\s+(\d+)', full_text)
        date_m = re.search(r'입고예정일\s+(\d{4}-\d{2}-\d{2})', full_text)
        fc_m = re.search(r'FC명\s+([^\s]+)', full_text)

        if not order_no_m or not date_m:
            raise ValueError('PDF에서 발주번호 또는 입고예정일을 찾지 못했습니다.')

        order_no = order_no_m.group(1).strip()
        delivery_date = parse_date(date_m.group(1).strip())
        fc_name = fc_m.group(1).strip() if fc_m else ''

        items = []
        seen_codes = set()

        # 1페이지 헤더에서 각 열의 실제 X좌표 범위를 먼저 측정 (2페이지에서도 동일하게 재사용)
        code_x_max = None
        barcode_x_min = None
        order_qty_x = None
        confirm_qty_x = None
        final_qty_x = None

        for page in pdf.pages:
            page_text = page.extract_text() or ''
            if '업체 보관용' in page_text:
                break
            words = page.extract_words(keep_blank_chars=False, use_text_flow=False)
            for w in words:
                txt = w['text'].strip()
                cx = (w['x0'] + w['x1']) / 2
                if txt == '상품코드' and code_x_max is None:
                    code_x_max = w['x1'] + 15
                elif txt in ('Barcode', 'BOX바코드') and barcode_x_min is None:
                    barcode_x_min = w['x0'] - 10
                elif txt == '발주수량' and order_qty_x is None:
                    order_qty_x = cx
                elif '확정수량' in txt and confirm_qty_x is None:
                    confirm_qty_x = cx
                elif '입고수량' in txt and final_qty_x is None:
                    final_qty_x = cx

        if code_x_max is None:
            code_x_max = 110.0
        if barcode_x_min is None:
            barcode_x_min = 320.0

        for page in pdf.pages:
            page_text = page.extract_text() or ''
            if '업체 보관용' in page_text:
                break

            words = page.extract_words(keep_blank_chars=False, use_text_flow=False)
            if not words:
                continue

            table_bottom_y = page.height
            for w in words:
                if w['text'].strip() == '합계' and w['x0'] <= code_x_max + 30:
                    table_bottom_y = min(table_bottom_y, w['top'] - 3)

            # 상품코드(7~10자리 숫자) 추출
            code_words = sorted(
                [
                    w for w in words
                    if w['top'] < table_bottom_y
                    and re.fullmatch(r'\d{7,10}', w['text'].strip())
                    and w['text'].strip() != order_no
                    and w['x0'] <= code_x_max
                ],
                key=lambda w: w['top']
            )

            if not code_words:
                continue

            for idx, cw in enumerate(code_words):
                sku_code = cw['text'].strip()
                if sku_code in seen_codes:
                    continue

                y_start = (code_words[idx - 1]['bottom'] + 2) if idx > 0 else (cw['top'] - 18)
                y_end = (code_words[idx + 1]['top'] - 10) if idx + 1 < len(code_words) else table_bottom_y
                row_words = [w for w in words if y_start <= w['top'] < y_end]

                # 1) 상품명 추출: 상품코드 오른쪽 ~ 바코드(Barcode) 왼쪽 사이 단어만 수집
                name_words = sorted(
                    [
                        w for w in row_words
                        if cw['x1'] + 2 <= w['x0']
                        and w['x1'] <= barcode_x_min
                        and not re.match(r'^[0-9]*R[0-9A-Z]{8,}$', w['text'].strip())
                    ],
                    key=lambda w: (round(w['top'] / 4), w['x0'])
                )
                raw_name = ' '.join(w['text'] for w in name_words)
                cleaned_name = clean_product_name(raw_name)
                weight_kg = extract_weight_kg(cleaned_name)

                # 2) 업체발주확정수량 추출: 바코드 오른쪽 숫자 중 확정수량 열에 가장 가까운 숫자 선택
                right_num_words = [
                    w for w in row_words
                    if w['x0'] >= barcode_x_min and w['text'].strip().isdigit()
                ]

                confirmed_qty = 0
                if right_num_words:
                    if confirm_qty_x is not None:
                        candidates = [
                            w for w in right_num_words
                            if (order_qty_x is None or (w['x0'] + w['x1']) / 2 > order_qty_x + 10)
                            and (final_qty_x is None or (w['x0'] + w['x1']) / 2 < final_qty_x - 5)
                        ]
                        if candidates:
                            best_w = min(candidates, key=lambda w: abs(((w['x0'] + w['x1']) / 2) - confirm_qty_x))
                            confirmed_qty = int(best_w['text'].strip())
                    else:
                        sorted_nums = sorted(right_num_words, key=lambda w: w['x0'])
                        if len(sorted_nums) >= 3:
                            confirmed_qty = int(sorted_nums[2]['text'].strip())
                        elif len(sorted_nums) == 2:
                            confirmed_qty = int(sorted_nums[1]['text'].strip())

                if cleaned_name:
                    seen_codes.add(sku_code)
                    items.append({
                        'sku_code': sku_code,
                        'sku_name': cleaned_name,
                        'weight_kg': weight_kg,
                        'qty': confirmed_qty,
                    })

        if not items:
            raise ValueError(f'발주번호 {order_no} PDF에서 상품 목록을 추출하지 못했습니다.')

        return {
            'order_no': order_no,
            'delivery_date': delivery_date,
            'fc_name': fc_name,
            'items': items,
        }


def get_gspread_client():
    if 'gcp_service_account' not in st.secrets:
        raise ValueError('Streamlit Secrets에 [gcp_service_account] 설정이 없습니다.')
    scopes = [
        'https://www.googleapis.com/auth/spreadsheets',
        'https://www.googleapis.com/auth/drive',
    ]
    creds = Credentials.from_service_account_info(dict(st.secrets['gcp_service_account']), scopes=scopes)
    return gspread.authorize(creds)


def sync_orders_to_google_sheet(parsed_orders):
    """파싱된 발주서 목록을 입고예정일 탭 좌측 표(A~I열)에 정리하고 우측 K/L열과 연동"""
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
        kr_date_str = f"{d.month}월 {d.day}일"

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

        existing_orders_map = {}  # order_label -> {sku_code: qty}
        product_catalog = {}      # sku_code -> {'sku_name': ..., 'weight_kg': ...}

        if not is_new_sheet and len(all_values) >= 4:
            header_row = all_values[2]  # 3행
            order_cols = []
            for c_idx in range(2, len(header_row)):
                h_val = str(header_row[c_idx]).strip()
                if h_val == '합계':
                    break
                if h_val:
                    order_cols.append((c_idx, h_val))
                    existing_orders_map[h_val] = {}

            for r_idx in range(3, len(all_values)):
                row = all_values[r_idx]
                p_name = str(row[0]).strip() if len(row) > 0 else ''
                if not p_name or p_name == '합계':
                    break
                w_val = str(row[1]).strip() if len(row) > 1 else '0'
                try:
                    w_num = float(w_val) if w_val else extract_weight_kg(p_name)
                except ValueError:
                    w_num = extract_weight_kg(p_name)

                pseudo_code = f"EXIST_{r_idx:04d}_{p_name}"
                product_catalog[pseudo_code] = {
                    'sku_name': p_name,
                    'weight_kg': int(w_num) if float(w_num).is_integer() else w_num,
                }
                for c_idx, h_val in order_cols:
                    raw_q = str(row[c_idx]).strip() if len(row) > c_idx else ''
                    q_num = int(float(raw_q)) if raw_q.replace('.', '', 1).isdigit() else 0
                    existing_orders_map[h_val][pseudo_code] = q_num

        # 이미 등록된 발주번호 확인 (중복 방지)
        existing_order_nos = set()
        for lbl in existing_orders_map:
            m = re.search(r'\((\d+)\)', lbl)
            if m:
                existing_order_nos.add(m.group(1))

        added_orders = []
        skipped_orders = []

        for order in orders:
            order_no = order['order_no']
            if order_no in existing_order_nos:
                skipped_orders.append(order_no)
                continue

            existing_order_nos.add(order_no)
            added_orders.append(order_no)
            next_num = len(existing_orders_map) + 1
            target_label = f"발주{next_num}({order_no})"
            existing_orders_map[target_label] = {}

            for item in order['items']:
                code = item['sku_code']
                matched_old = [
                    k for k, v in product_catalog.items()
                    if k.startswith('EXIST_') and norm(v['sku_name']) == norm(item['sku_name'])
                ]
                for old_k in matched_old:
                    for lbl in existing_orders_map:
                        if old_k in existing_orders_map[lbl]:
                            existing_orders_map[lbl][code] = existing_orders_map[lbl].pop(old_k)
                    del product_catalog[old_k]

                product_catalog[code] = {
                    'sku_name': item['sku_name'],
                    'weight_kg': item['weight_kg'],
                }
                existing_orders_map[target_label][code] = item['qty']

        if not is_new_sheet and not added_orders:
            results_summary.append({
                'sheet_title': sheet_title,
                'is_new': False,
                'added_orders': [],
                'skipped_orders': skipped_orders,
                'order_count': len(existing_orders_map),
                'product_count': len(product_catalog),
            })
            continue

        # 상품코드 기준 오름차순 정렬
        sorted_codes = sorted(
            product_catalog.keys(),
            key=lambda c: (0, int(c)) if str(c).isdigit() else (1, str(c))
        )

        order_labels = list(existing_orders_map.keys())
        num_orders = max(len(order_labels), 1)
        num_products = len(sorted_codes)

        # 좌측 표 열 위치 계산: A(1)=상품명, B(2)=단위무게, C(3)~=발주1..N, 다음=합계, 다음=무게
        first_order_col = 3
        last_order_col = first_order_col + num_orders - 1
        sum_col = last_order_col + 1
        weight_col = sum_col + 1

        first_order_letter = col_idx_to_letter(first_order_col)
        last_order_letter = col_idx_to_letter(last_order_col)
        sum_col_letter = col_idx_to_letter(sum_col)
        weight_col_letter = col_idx_to_letter(weight_col)

        # 좌측 A~I열 초기화 (우측 파렛트 표 K/L열은 기존 서식 유지)
        ws.batch_clear(["A3:I25"])

        updates = []

        # 상단 날짜 갱신 (우측 파렛트 표 위 J2:N2)
        updates.append({
            'range': 'J2:N2',
            'values': [[dotted_str, weekday_str, '쿠팡', kr_date_str, weekday_str]]
        })

        # 좌측 표 3행 헤더 작성
        left_headers = ['', ''] + order_labels + ['합계', '무게']
        updates.append({
            'range': f"A3:{weight_col_letter}3",
            'values': [left_headers]
        })

        # 4행부터 상품별 데이터 및 수식 작성 (우측 K4:L도 함께 연동)
        start_row = 4
        left_rows = []
        right_kl_rows = []

        for idx, code in enumerate(sorted_codes):
            r = start_row + idx
            info = product_catalog[code]
            qty_cells = []
            for lbl in order_labels:
                q = existing_orders_map[lbl].get(code, 0)
                qty_cells.append(q if q > 0 else '')

            sum_formula = f"=SUM({first_order_letter}{r}:{last_order_letter}{r})"
            weight_formula = f"=B{r}*{sum_col_letter}{r}"

            left_rows.append([info['sku_name'], info['weight_kg']] + qty_cells + [sum_formula, weight_formula])
            right_kl_rows.append([f"=A{r}", f"={sum_col_letter}{r}"])

        end_product_row = start_row + num_products - 1
        sum_row = end_product_row + 1

        order_sum_formulas = [
            f"=SUM({col_idx_to_letter(c)}{start_row}:{col_idx_to_letter(c)}{end_product_row})"
            for c in range(first_order_col, last_order_col + 1)
        ]
        total_qty_formula = f"=SUM({sum_col_letter}{start_row}:{sum_col_letter}{end_product_row})"
        total_weight_formula = f"=SUM({weight_col_letter}{start_row}:{weight_col_letter}{end_product_row})"

        left_rows.append(['합계', ''] + order_sum_formulas + [total_qty_formula, total_weight_formula])

        updates.append({
            'range': f"A{start_row}:{weight_col_letter}{sum_row}",
            'values': left_rows
        })
        # 우측 K4:L17 영역의 상품명(=A4..)과 총수량(=D4..) 연동
        updates.append({
            'range': f"K{start_row}:L{end_product_row}",
            'values': right_kl_rows
        })

        ws.batch_update(updates, value_input_option='USER_ENTERED')

        results_summary.append({
            'sheet_title': sheet_title,
            'is_new': is_new_sheet,
            'added_orders': added_orders,
            'skipped_orders': skipped_orders,
            'order_count': len(order_labels),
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
        st.write('발주서 PDF를 1개 이상 업로드하면 입고예정일 탭을 자동으로 생성하고, 새로운 발주번호만 상품코드 오름차순으로 추가합니다.')

        uploaded_pdfs = st.file_uploader(
            '쿠팡 발주서 PDF 선택 (여러 개 동시 선택 가능)',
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
                    parsed = parse_coupang_order_pdf(pdf_file.getvalue())
                    if parsed['order_no'] in seen_upload_nos:
                        st.warning(f"{pdf_file.name}: 발주번호 {parsed['order_no']}가 중복 선택되어 1건만 반영합니다.")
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
                                '단위무게(kg)': it['weight_kg'],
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
