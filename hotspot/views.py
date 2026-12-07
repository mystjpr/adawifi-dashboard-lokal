import csv
import json
import random
import re
import string
from datetime import datetime
from collections import Counter
from django.http import HttpResponse, JsonResponse
from django.shortcuts import render, redirect
from django.urls import reverse
from django.contrib import messages
from django.contrib.auth.decorators import login_required
from django.views.decorators.http import require_POST
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
import routeros_api

MIKROTIK_CONFIG = {
    'host': '192.168.138.1',
    'username': 'django-api',
    'password': 'satu2tiga',
    'port': 8728,
    'plaintext_login': True,
}

PAKET_VOUCHER = {
    '2 Jam Promo': {'prefix': 'P2D', 'length': 3, 'harga': 3000,   'durasi': '2 Jam',   'badge': 'info'},
    '3 Jam':       {'prefix': '3D',  'length': 4, 'harga': 5000,   'durasi': '3 Jam',   'badge': 'primary'},
    '8 Jam':       {'prefix': '8D',  'length': 4, 'harga': 10000,  'durasi': '8 Jam',   'badge': 'success'},
    '3 Hari':      {'prefix': '3HD', 'length': 4, 'harga': 25000,  'durasi': '3 Hari',  'badge': 'accent'},
    '7 Hari':      {'prefix': '7HD', 'length': 5, 'harga': 50000,  'durasi': '7 Hari',  'badge': 'secondary'},
    '720 Jam':     {'prefix': '1BD', 'length': 5, 'harga': 150000, 'durasi': '30 Hari', 'badge': 'warning'},
}

PREFIX_TO_PAKET = sorted(
    [(meta['prefix'], name) for name, meta in PAKET_VOUCHER.items()],
    key=lambda item: len(item[0]),
    reverse=True
)


def get_api_connection():
    pool = routeros_api.RouterOsApiPool(**MIKROTIK_CONFIG)
    return pool, pool.get_api()


def generate_unique_code(prefix, length, existing_codes, char_mode='alnum'):
    if char_mode == 'num':
        chars = string.digits
    elif char_mode == 'alpha':
        chars = string.ascii_uppercase
    else:
        chars = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789'

    while True:
        suffix = ''.join(random.choices(chars, k=length))
        code = f"{prefix}{suffix}"
        if code not in existing_codes:
            existing_codes.add(code)
            return code


def resolve_paket_by_prefix(username):
    for prefix, paket_name in PREFIX_TO_PAKET:
        if username.startswith(prefix):
            return paket_name
    return '-'


def parse_ros_duration(dur_str):
    if not dur_str or dur_str in ('-', 'none', '0s'):
        return None if dur_str in ('', '-', 'none') else 0

    matches = re.findall(r'(\d+)([wdhms])', str(dur_str).lower())
    if matches:
        multipliers = {
            'w': 7 * 86400,
            'd': 86400,
            'h': 3600,
            'm': 60,
            's': 1,
        }
        return sum(int(val) * multipliers[unit] for val, unit in matches)

    hms = re.match(r'^(\d+):(\d{2}):(\d{2})$', str(dur_str).strip())
    if hms:
        h, m, s = map(int, hms.groups())
        return h * 3600 + m * 60 + s

    return None


def fetch_voucher_records(api, filter_batch=''):
    users_raw = api.get_resource('/user-manager/user').get()
    profiles_raw = api.get_resource('/user-manager/user-profile').get()

    state_priority = {
        'running-active': 4,
        'running': 3,
        'used': 2,
        'expired': 2,
        'waiting': 1,
    }

    profile_map = {}
    for p in profiles_raw:
        uname = p.get('user')
        if not uname:
            continue
        raw_state = str(p.get('state', 'waiting')).strip().lower().replace(' ', '-')
        curr_prio = state_priority.get(raw_state, 0)
        prev = profile_map.get(uname)
        if not prev or curr_prio >= state_priority.get(prev['state'], 0):
            profile_map[uname] = {
                'profile': p.get('profile', '-'),
                'state': raw_state,
            }

    paket_by_lower = {
        k.strip().lower(): (k, v)
        for k, v in PAKET_VOUCHER.items()
    }

    records = []
    batches = set()
    paket_counts = Counter()
    paket_stock_counts = Counter()
    paket_used_counts = Counter()
    user_paket_map = {}
    total_stok_rp = 0
    total_terpakai_rp = 0

    for u in users_raw:
        uname = u.get('name', '')
        ubatch = u.get('comment', 'TANPA-BATCH') or 'TANPA-BATCH'
        p_info = profile_map.get(uname, {'profile': '-', 'state': 'waiting'})
        raw_pname = str(p_info['profile']).strip()
        pstate = p_info['state']

        matched = paket_by_lower.get(raw_pname.lower())
        if matched:
            pname, p_meta = matched
        else:
            pname = raw_pname
            p_meta = {'harga': 0, 'durasi': '-', 'badge': 'secondary'}

        user_paket_map[uname] = pname
        batches.add(ubatch)
        paket_counts[pname] += 1

        is_used = pstate in ('running-active', 'running', 'used', 'expired')
        if is_used:
            paket_used_counts[pname] += 1
            total_terpakai_rp += p_meta['harga']
        else:
            paket_stock_counts[pname] += 1
            total_stok_rp += p_meta['harga']

        if pstate == 'running-active':
            display_state = 'running-active'
            status_label = 'Aktif Dipakai'
        elif pstate == 'running':
            display_state = 'expired'
            status_label = 'Terpakai (Habis)'
        elif pstate in ('used', 'expired'):
            display_state = 'expired'
            status_label = 'Expired'
        else:
            display_state = 'waiting'
            status_label = 'Siap Pakai'

        if not filter_batch or filter_batch == ubatch:
            records.append({
                'id': u.get('id'),
                'code': uname,
                'paket': pname,
                'state': display_state,
                'status_label': status_label,
                'is_used': is_used,
                'is_sold': is_used,
                'batch': ubatch,
                'harga': p_meta['harga'],
                'durasi': p_meta['durasi'],
                'badge': p_meta['badge'],
            })

    return (
        records,
        batches,
        paket_counts,
        paket_stock_counts,
        paket_used_counts,
        user_paket_map,
        total_stok_rp,
        total_terpakai_rp,
    )


def fetch_active_users(api, user_paket_map=None):
    active_users = []
    for act in api.get_resource('/ip/hotspot/active').get():
        uname = act.get('user', '-')
        pname = (user_paket_map or {}).get(uname)
        if not pname or pname == '-':
            pname = resolve_paket_by_prefix(uname)

        p_meta = PAKET_VOUCHER.get(pname, {'badge': 'ghost'})
        time_left_raw = act.get('session-time-left', '') or '-'
        active_users.append({
            'id': act.get('id'),
            'user': uname,
            'paket': pname,
            'badge': p_meta['badge'],
            'address': act.get('address', '-'),
            'mac': act.get('mac-address', '-'),
            'uptime': act.get('uptime', '-'),
            'time_left': time_left_raw,
            'time_left_seconds': parse_ros_duration(time_left_raw),
        })
    return active_users


@login_required
def voucher_dashboard(request):
    selected_paket = request.GET.get('paket', '3 Jam')
    if selected_paket not in PAKET_VOUCHER:
        selected_paket = '3 Jam'
    filter_batch = request.GET.get('batch', '')

    if request.method == 'POST':
        selected_paket = request.POST.get('paket', '3 Jam')
        if selected_paket not in PAKET_VOUCHER:
            selected_paket = '3 Jam'
        qty = max(1, min(int(request.POST.get('qty', 12)), 200))
        char_mode = request.POST.get('char_mode', 'alnum')
        custom_tag = request.POST.get('batch_tag', '').strip().upper()

        info = PAKET_VOUCHER[selected_paket]
        batch_tag = custom_tag if custom_tag else f"{info['prefix']}_{datetime.now().strftime('%d%m%Y')}"

        try:
            pool, api = get_api_connection()
            um_user = api.get_resource('/user-manager/user')
            um_user_profile = api.get_resource('/user-manager/user-profile')

            existing_codes = {u.get('name') for u in um_user.get()}

            for _ in range(qty):
                code = generate_unique_code(info['prefix'], info['length'], existing_codes, char_mode)
                um_user.add(name=code, comment=batch_tag)
                um_user_profile.add(user=code, profile=selected_paket)

            pool.disconnect()
            messages.success(request, f"Berhasil membuat {qty} voucher paket '{selected_paket}' (Batch: {batch_tag}).")
            return redirect(f"{reverse('voucher_dashboard')}?batch={batch_tag}&paket={selected_paket}")
        except Exception as e:
            messages.error(request, f"Gagal terhubung ke MikroTik CHR: {e}")

    router_online = False
    sys_info = {'cpu': '0', 'uptime': '-', 'board': 'CHR', 'version': 'v7'}
    all_vouchers = []
    active_users = []
    batches = set()
    paket_counts = Counter()
    paket_stock_counts = Counter()
    paket_used_counts = Counter()
    total_stok_rp = 0
    total_terpakai_rp = 0

    try:
        pool, api = get_api_connection()
        router_online = True

        res = api.get_resource('/system/resource').get()
        if res:
            sys_info = {
                'cpu': res[0].get('cpu-load', '0'),
                'uptime': res[0].get('uptime', '-'),
                'board': res[0].get('board-name', 'CHR'),
                'version': res[0].get('version', 'v7'),
            }

        (
            all_vouchers,
            batches,
            paket_counts,
            paket_stock_counts,
            paket_used_counts,
            user_paket_map,
            total_stok_rp,
            total_terpakai_rp,
        ) = fetch_voucher_records(api, filter_batch)

        active_users = fetch_active_users(api, user_paket_map)
        pool.disconnect()
    except Exception as e:
        if request.method == 'GET':
            messages.warning(request, f"Mode Offline: Router CHR ({MIKROTIK_CONFIG['host']}) belum merespons ({e}).")

    total_vouchers = sum(paket_counts.values())
    total_stock_count = sum(paket_stock_counts.values())
    total_used_count = sum(paket_used_counts.values())
    usage_percent = round((total_used_count / total_vouchers) * 100, 1) if total_vouchers > 0 else 0

    paket_cards = []
    for name, meta in PAKET_VOUCHER.items():
        total_p = paket_counts.get(name, 0)
        stock_p = paket_stock_counts.get(name, 0)
        used_p = paket_used_counts.get(name, 0)
        pct_p = round((used_p / total_p) * 100, 1) if total_p > 0 else 0
        paket_cards.append({
            'name': name,
            'prefix': meta['prefix'],
            'harga': meta['harga'],
            'durasi': meta['durasi'],
            'badge': meta['badge'],
            'total_count': total_p,
            'stock_count': stock_p,
            'used_count': used_p,
            'used_rp': used_p * meta['harga'],
            'stock_rp': stock_p * meta['harga'],
            'usage_percent': pct_p,
        })

    chart_payload = {
        'labels': [p['name'] for p in paket_cards],
        'stock_counts': [p['stock_count'] for p in paket_cards],
        'used_counts': [p['used_count'] for p in paket_cards],
    }

    return render(request, 'hotspot/dashboard.html', {
        'router_online': router_online,
        'sys_info': sys_info,
        'paket_list': PAKET_VOUCHER,
        'paket_cards': paket_cards,
        'vouchers': list(reversed(all_vouchers)),
        'active_users': active_users,
        'batches': sorted(batches, reverse=True),
        'filter_batch': filter_batch,
        'selected_paket': selected_paket,
        'total_vouchers': total_vouchers,
        'total_stock_count': total_stock_count,
        'total_used_count': total_used_count,
        'usage_percent': usage_percent,
        'total_estimasi': total_stok_rp,
        'total_terpakai': total_terpakai_rp,
        'chart_payload': chart_payload,
        'last_updated': datetime.now().strftime('%H:%M:%S'),
    })


@login_required
@require_POST
def generate_voucher_chunk(request):
    try:
        if request.content_type and 'application/json' in request.content_type:
            payload = json.loads(request.body.decode('utf-8'))
        else:
            payload = request.POST
    except Exception:
        return JsonResponse({'ok': False, 'error': 'Payload request tidak valid.'}, status=400)

    selected_paket = payload.get('paket', '3 Jam')
    if selected_paket not in PAKET_VOUCHER:
        return JsonResponse({'ok': False, 'error': 'Paket voucher tidak ditemukan.'}, status=400)

    try:
        qty = max(1, min(int(payload.get('qty', 12)), 200))
    except (TypeError, ValueError):
        return JsonResponse({'ok': False, 'error': 'Jumlah voucher tidak valid.'}, status=400)

    char_mode = payload.get('char_mode', 'alnum')
    if char_mode not in ('alnum', 'num', 'alpha'):
        char_mode = 'alnum'

    custom_tag = str(payload.get('batch_tag', '')).strip().upper()
    info = PAKET_VOUCHER[selected_paket]
    batch_tag = custom_tag if custom_tag else f"{info['prefix']}_{datetime.now().strftime('%d%m%Y')}"

    try:
        pool, api = get_api_connection()
        um_user = api.get_resource('/user-manager/user')
        um_user_profile = api.get_resource('/user-manager/user-profile')

        existing_codes = {u.get('name') for u in um_user.get()}

        for _ in range(qty):
            code = generate_unique_code(info['prefix'], info['length'], existing_codes, char_mode)
            um_user.add(name=code, comment=batch_tag)
            um_user_profile.add(user=code, profile=selected_paket)

        pool.disconnect()
        return JsonResponse({
            'ok': True,
            'created': qty,
            'batch_tag': batch_tag,
            'paket': selected_paket,
        })
    except Exception as e:
        return JsonResponse({'ok': False, 'error': f"Gagal terhubung ke MikroTik CHR: {e}"}, status=500)


@login_required
def active_users_api(request):
    try:
        pool, api = get_api_connection()
        res = api.get_resource('/system/resource').get()
        sys_info = {
            'cpu': res[0].get('cpu-load', '0') if res else '0',
            'uptime': res[0].get('uptime', '-') if res else '-',
            'board': res[0].get('board-name', 'CHR') if res else 'CHR',
            'version': res[0].get('version', 'v7') if res else 'v7',
        }
        active_users = fetch_active_users(api)
        pool.disconnect()

        return JsonResponse({
            'ok': True,
            'router_online': True,
            'sys_info': sys_info,
            'active_users': active_users,
            'active_count': len(active_users),
            'updated_at': datetime.now().strftime('%H:%M:%S'),
        })
    except Exception as e:
        return JsonResponse({
            'ok': False,
            'router_online': False,
            'error': str(e),
            'updated_at': datetime.now().strftime('%H:%M:%S'),
        })


@login_required
def export_vouchers(request):
    fmt = request.GET.get('format', 'xlsx')
    filter_batch = request.GET.get('batch', '')
    timestamp = datetime.now().strftime('%Y%m%d_%H%M')
    batch_suffix = f"_{filter_batch}" if filter_batch else "_SEMUA"

    try:
        pool, api = get_api_connection()
        records, _, _, _, _, _, _, _ = fetch_voucher_records(api, filter_batch)
        pool.disconnect()
    except Exception as e:
        messages.error(request, f"Gagal mengambil data laporan dari CHR: {e}")
        return redirect(reverse('voucher_dashboard'))

    if fmt == 'csv':
        response = HttpResponse(content_type='text/csv; charset=utf-8-sig')
        response['Content-Disposition'] = f'attachment; filename="Laporan_AdaWiFi{batch_suffix}_{timestamp}.csv"'
        writer = csv.writer(response)
        writer.writerow(['No', 'Kode Voucher', 'Paket', 'Durasi', 'Harga (Rp)', 'Status', 'Kategori Pemakaian', 'Batch'])
        for idx, r in enumerate(records, start=1):
            writer.writerow([
                idx, r['code'], r['paket'], r['durasi'], r['harga'],
                r['status_label'], 'Terpakai' if r['is_used'] else 'Stok Siap Pakai', r['batch']
            ])
        return response

    wb = openpyxl.Workbook()

    ws_sum = wb.active
    ws_sum.title = "Ringkasan Pemakaian"
    header_fill = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)

    ws_sum.append(["LAPORAN PEMAKAIAN & STOK VOUCHER ADAWIFI"])
    ws_sum["A1"].font = Font(size=13, bold=True)
    ws_sum.append([f"Filter Batch: {filter_batch or 'Semua Batch'} | Dicetak: {datetime.now().strftime('%d-%m-%Y %H:%M')}"])
    ws_sum.append([])

    sum_headers = ["Paket", "Harga Satuan (Rp)", "Total Kode", "Stok Siap Pakai", "Sudah Terpakai", "Estimasi Terpakai (Rp)", "Nilai Sisa Stok (Rp)"]
    ws_sum.append(sum_headers)
    for col_idx in range(1, len(sum_headers) + 1):
        cell = ws_sum.cell(row=4, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")

    row_num = 5
    for paket_name, meta in PAKET_VOUCHER.items():
        p_items = [r for r in records if r['paket'] == paket_name]
        total_qty = len(p_items)
        used_qty = sum(1 for r in p_items if r['is_used'])
        stock_qty = total_qty - used_qty
        used_rp = used_qty * meta['harga']
        stock_rp = stock_qty * meta['harga']

        ws_sum.append([paket_name, meta['harga'], total_qty, stock_qty, used_qty, used_rp, stock_rp])
        for c in (2, 6, 7):
            ws_sum.cell(row=row_num, column=c).number_format = '#,##0'
        row_num += 1

    ws_sum.append([
        "TOTAL KESELURUHAN", "",
        f"=SUM(C5:C{row_num-1})",
        f"=SUM(D5:D{row_num-1})",
        f"=SUM(E5:E{row_num-1})",
        f"=SUM(F5:F{row_num-1})",
        f"=SUM(G5:G{row_num-1})",
    ])
    for col_idx in range(1, 8):
        cell = ws_sum.cell(row=row_num, column=col_idx)
        cell.font = Font(bold=True)
        if col_idx in (6, 7):
            cell.number_format = '#,##0'

    ws_det = wb.create_sheet(title="Detail Voucher")
    det_headers = ["No", "Kode Voucher", "Paket", "Durasi", "Harga (Rp)", "Status", "Keterangan", "Batch"]
    ws_det.append(det_headers)
    for col_idx in range(1, len(det_headers) + 1):
        cell = ws_det.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font

    for idx, r in enumerate(records, start=1):
        ws_det.append([
            idx, r['code'], r['paket'], r['durasi'], r['harga'],
            r['status_label'], 'Terpakai' if r['is_used'] else 'Stok Siap Pakai', r['batch']
        ])
        ws_det.cell(row=idx + 1, column=5).number_format = '#,##0'

    for sheet in (ws_sum, ws_det):
        for col in sheet.columns:
            max_len = max((len(str(cell.value or '')) for cell in col), default=10)
            sheet.column_dimensions[col[0].column_letter].width = min(max_len + 4, 32)

    response = HttpResponse(content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    response['Content-Disposition'] = f'attachment; filename="Laporan_AdaWiFi{batch_suffix}_{timestamp}.xlsx"'
    wb.save(response)
    return response


@login_required
def delete_batch(request):
    if request.method == 'POST':
        target_batch = request.POST.get('batch_name', '')
        try:
            pool, api = get_api_connection()
            um_user = api.get_resource('/user-manager/user')
            deleted = 0
            for u in um_user.get():
                if (u.get('comment') or 'TANPA-BATCH') == target_batch:
                    um_user.remove(id=u.get('id'))
                    deleted += 1
            pool.disconnect()
            messages.success(request, f"Berhasil menghapus {deleted} voucher pada batch '{target_batch}'.")
        except Exception as e:
            messages.error(request, f"Gagal menghapus batch: {e}")
    return redirect(reverse('voucher_dashboard'))
