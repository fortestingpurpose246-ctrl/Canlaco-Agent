"""
TẠO FILE GỐC
=============
Nhiệm vụ: Từ N file Word, xác định nội dung gốc bằng majority vote
và tạo ra 1 file Word sạch chứa nội dung gốc.

Rule:
  - File có track change → đọc ngược → ứng viên gốc
  - File không có track change → text hiện tại → ứng viên gốc
  - Nhiều nhất = gốc → lấy đoạn đó (text + format)
  - Hòa/không xác định → file cũ nhất + comment cảnh báo
  - Cấu trúc file (header, footer, layout) = file mới nhất

Input : folder chứa các file .docx
Output: file_goc_output.docx

Chạy: python tao_file_goc.py
"""

import os, sys, zipfile, shutil, tempfile, re, copy, random
from datetime import datetime, timezone
from lxml import etree
from collections import Counter

NS_W   = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
NS_W14 = 'http://schemas.microsoft.com/office/word/2010/wordml'
W      = f'{{{NS_W}}}'
W14    = f'{{{NS_W14}}}'
XML_SPACE = '{http://www.w3.org/XML/1998/namespace}space'
CT_COMMENTS  = 'application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml'
REL_COMMENTS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments'


# ════════════════════════════════════════════════════════════════
# PHẦN 1 — TÌM FILE & ĐỌC METADATA
# ════════════════════════════════════════════════════════════════

def la_file_word(path):
    try:
        with zipfile.ZipFile(path) as z:
            return 'word/document.xml' in z.namelist()
    except:
        return False

def doc_xml_bytes(zip_path, name):
    with tempfile.TemporaryDirectory() as tmp:
        with zipfile.ZipFile(zip_path) as z:
            z.extractall(tmp)
        full = os.path.join(tmp, *name.split('/'))
        return open(full, 'rb').read() if os.path.exists(full) else None

def lay_metadata(zip_path):
    fallback_author = os.path.splitext(os.path.basename(zip_path))[0]
    fallback_ts     = datetime.now(timezone.utc)
    core_bytes = doc_xml_bytes(zip_path, 'docProps/core.xml')
    if not core_bytes:
        return fallback_author, fallback_ts
    try:
        root  = etree.fromstring(core_bytes)
        ns_cp = 'http://schemas.openxmlformats.org/package/2006/metadata/core-properties'
        ns_dc = 'http://purl.org/dc/elements/1.1/'
        ns_dt = 'http://purl.org/dc/terms/'
        author = None
        for tag in [f'{{{ns_cp}}}lastModifiedBy', f'{{{ns_dc}}}creator']:
            el = root.find(tag)
            if el is not None and el is not None and el.text and el.text.strip():
                author = el.text.strip(); break
        author = author or fallback_author
        ts = fallback_ts
        mod = root.find(f'{{{ns_dt}}}modified')
        if mod is not None and mod.text:
            for fmt in ('%Y-%m-%dT%H:%M:%SZ', '%Y-%m-%dT%H:%M:%S'):
                try:
                    ts = datetime.strptime(mod.text, fmt).replace(tzinfo=timezone.utc); break
                except ValueError:
                    continue
        return author, ts
    except:
        return fallback_author, fallback_ts

def tim_file():
    """Tìm tất cả file Word, sort cũ → mới theo metadata."""
    files = sorted([
        f for f in os.listdir('.')
        if os.path.isfile(f)
        and not f.endswith('.py')
        and 'file_goc_output' not in f.lower()
        and la_file_word(f)
    ])
    if len(files) < 2:
        print(f"❌ Cần ≥2 file Word, tìm thấy: {files}")
        sys.exit(1)

    all_info = sorted(
        [(f, *lay_metadata(f)) for f in files],
        key=lambda x: x[2]
    )
    print(f"\n✓ Tìm thấy {len(files)} file (sort cũ → mới):")
    for f, author, ts in all_info:
        print(f"   📄 {f}  👤 {author}  🕐 {ts.strftime('%d/%m/%Y %H:%M')}")
    return all_info


# ════════════════════════════════════════════════════════════════
# PHẦN 2 — ĐỌC TEXT VÀ PHÂN TÍCH TRACK CHANGE
# ════════════════════════════════════════════════════════════════

def text_accepted(node):
    """Text sau khi accept changes (giữ ins, bỏ del)"""
    parts = []
    for n in node.iter():
        if n.tag == f'{W}t' and n.text:
            if not any(a.tag == f'{W}del' for a in n.iterancestors()):
                parts.append(n.text)
    return re.sub(r' +', ' ', ''.join(parts)).strip()

def text_rejected(node):
    """Text trước khi sửa (bỏ ins, giữ del) — đọc ngược track change"""
    parts = []
    for n in node.iter():
        if n.tag == f'{W}t' and n.text:
            if not any(a.tag == f'{W}ins' for a in n.iterancestors()):
                parts.append(n.text)
        elif n.tag == f'{W}delText' and n.text:
            parts.append(n.text)
    return re.sub(r' +', ' ', ''.join(parts)).strip()

def co_track_change(node):
    return (node.find(f'.//{W}del') is not None or
            node.find(f'.//{W}ins') is not None)

def lay_tables(body): return [c for c in body if c.tag == f'{W}tbl']
def lay_rows(tbl):    return [r for r in tbl  if r.tag == f'{W}tr']
def lay_cells(row):   return [c for c in row  if c.tag == f'{W}tc']

def parse_root(path):
    doc_bytes = doc_xml_bytes(path, 'word/document.xml')
    if not doc_bytes: return None
    return etree.fromstring(doc_bytes)


# ════════════════════════════════════════════════════════════════
# PHẦN 3 — MAJORITY VOTE
# ════════════════════════════════════════════════════════════════

def chon_goc(candidates):
    """
    candidates = [(text, co_marks, para_elem, file_idx), ...]
    Rule:
      1. Gom TẤT CẢ ứng viên (cả marked lẫn unmarked) vào đếm
         vì unmarked có thể là bằng chứng gốc (file không sửa)
      2. Bản xuất hiện nhiều nhất = gốc
      3. Hòa → None (cảnh báo)
    Trả về: (goc_text, goc_para_elem) hoặc (None, None) nếu hòa
    """
    if not candidates:
        return None, None

    all_cands = [(t, p, i) for t, m, p, i in candidates if t]
    if not all_cands:
        return None, None

    cnt     = Counter(t for t, p, i in all_cands)
    max_cnt = max(cnt.values())
    top     = {t for t, c in cnt.items() if c == max_cnt}

    if len(top) == 1:
        goc_txt = top.pop()
        # Lấy para_elem của bản được chọn (file cũ nhất trong top)
        for t, p, i in sorted(all_cands, key=lambda x: x[2]):
            if t == goc_txt:
                return goc_txt, p
    # Hòa → trả về None
    return None, None


def xac_dinh_goc(all_info):
    """
    Xác định nội dung gốc cho từng đoạn và ô bảng.
    Trả về:
      para_goc  = {idx: (goc_text, goc_para_elem)} cho đoạn ngoài bảng
      cell_goc  = {(tbl,row,col,p): (goc_text, goc_para_elem)} cho ô bảng
      para_warn = {idx: [(author, filename, text), ...]} đoạn cần cảnh báo
      cell_warn = {(tbl,row,col,p): [...]} ô cần cảnh báo
    """
    roots = [(parse_root(path), author, path, i)
             for i, (path, author, ts) in enumerate(all_info)]

    bodies = [(r.find(f'{W}body') if r is not None else None, author, path, i)
              for r, author, path, i in roots]

    # ── Đoạn văn ngoài bảng ──
    para_goc  = {}
    para_warn = {}

    ref_body = bodies[0][0]
    if ref_body is None:
        return {}, {}, {}, {}

    ref_paras = [p for p in ref_body if p.tag == f'{W}p']

    for idx, ref_p in enumerate(ref_paras):
        # Bước 1: Thu thập tất cả text_rejected từ file có track change
        rejected_set = {}  # {text_rejected: para_elem}
        for body, author, path, file_idx in bodies:
            if body is None: continue
            paras = [p for p in body if p.tag == f'{W}p']
            if idx >= len(paras): continue
            p = paras[idx]
            if co_track_change(p):
                rej = text_rejected(p)
                if rej and rej not in rejected_set:
                    rejected_set[rej] = (p, file_idx)

        # Bước 2: Build candidates
        # - File có track change → text_rejected = ứng viên gốc
        # - File sạch → chỉ là ứng viên nếu text_accepted trùng 100% với 1 text_rejected
        # - File sạch không trùng → bỏ qua (có thể sửa chay)
        candidates = []
        for body, author, path, file_idx in bodies:
            if body is None: continue
            paras = [p for p in body if p.tag == f'{W}p']
            if idx >= len(paras): continue
            p   = paras[idx]
            has = co_track_change(p)
            if has:
                rej = text_rejected(p)
                if rej:
                    candidates.append((rej, True, p, file_idx))
            else:
                acc = text_accepted(p)
                if acc and acc in rejected_set:
                    candidates.append((acc, False, p, file_idx))

        if not candidates:
            continue

        goc_txt, goc_para = chon_goc(candidates)
        if goc_txt is not None:
            para_goc[idx] = (goc_txt, goc_para)
        else:
            # Hòa → cảnh báo
            warn_list = []
            for body, author, path, file_idx in bodies:
                if body is None: continue
                paras = [p for p in body if p.tag == f'{W}p']
                if idx >= len(paras): continue
                p   = paras[idx]
                acc = text_accepted(p)
                rej = text_rejected(p)
                has = co_track_change(p)
                txt = rej if has else acc
                if txt:
                    warn_list.append((author, os.path.basename(path), txt))
            if warn_list:
                para_warn[idx] = warn_list
                # Fallback: dùng file cũ nhất
                paras_0 = [p for p in ref_body if p.tag == f'{W}p']
                if idx < len(paras_0):
                    para_goc[idx] = (text_accepted(paras_0[idx]), paras_0[idx])

    # ── Ô bảng ──
    cell_goc  = {}
    cell_warn = {}
    ref_tables = lay_tables(ref_body)

    for tbl_idx, ref_tbl in enumerate(ref_tables):
        for row_idx, ref_r in enumerate(lay_rows(ref_tbl)):
            for col_idx, ref_tc in enumerate(lay_cells(ref_r)):
                ref_ps = list(ref_tc.iter(f'{W}p'))
                for p_idx, ref_p in enumerate(ref_ps):
                    key = (tbl_idx, row_idx, col_idx, p_idx)

                    def lay_cell_para(body_item, ti, ri, ci, pi):
                        b = body_item[0]
                        if b is None: return None
                        tbls = lay_tables(b)
                        if ti >= len(tbls): return None
                        rows = lay_rows(tbls[ti])
                        if ri >= len(rows): return None
                        cells = lay_cells(rows[ri])
                        if ci >= len(cells): return None
                        ps = list(cells[ci].iter(f'{W}p'))
                        return ps[pi] if pi < len(ps) else None

                    # Bước 1: Thu thập text_rejected từ file có track change
                    rejected_set_cell = {}
                    for body_item in bodies:
                        p = lay_cell_para(body_item, tbl_idx, row_idx, col_idx, p_idx)
                        if p is None: continue
                        if co_track_change(p):
                            rej = text_rejected(p)
                            if rej and rej not in rejected_set_cell:
                                rejected_set_cell[rej] = p

                    # Bước 2: Build candidates
                    # - File có track change → text_rejected = ứng viên
                    # - File sạch → chỉ là ứng viên nếu trùng 100% với 1 text_rejected
                    candidates = []
                    for body_item in bodies:
                        _, author_i, path_i, file_idx_i = body_item
                        p = lay_cell_para(body_item, tbl_idx, row_idx, col_idx, p_idx)
                        if p is None: continue
                        has = co_track_change(p)
                        if has:
                            rej = text_rejected(p)
                            if rej:
                                candidates.append((rej, True, p, file_idx_i))
                        else:
                            acc = text_accepted(p)
                            if acc and acc in rejected_set_cell:
                                candidates.append((acc, False, p, file_idx_i))

                    if not candidates: continue
                    goc_txt, goc_para = chon_goc(candidates)
                    if goc_txt is not None:
                        cell_goc[key] = (goc_txt, goc_para)
                    else:
                        warn_list = []
                        for body, author, path, file_idx in bodies:
                            if body is None: continue
                            tbls = lay_tables(body)
                            if tbl_idx >= len(tbls): continue
                            rows = lay_rows(tbls[tbl_idx])
                            if row_idx >= len(rows): continue
                            cells = lay_cells(rows[row_idx])
                            if col_idx >= len(cells): continue
                            ps = list(cells[col_idx].iter(f'{W}p'))
                            if p_idx >= len(ps): continue
                            p   = ps[p_idx]
                            acc = text_accepted(p)
                            rej = text_rejected(p)
                            has = co_track_change(p)
                            txt = rej if has else acc
                            if txt:
                                warn_list.append((author, os.path.basename(path), txt))
                        if warn_list:
                            cell_warn[key] = warn_list
                            # Fallback: file cũ nhất
                            tbls_0 = lay_tables(ref_body)
                            if tbl_idx < len(tbls_0):
                                rows_0 = lay_rows(tbls_0[tbl_idx])
                                if row_idx < len(rows_0):
                                    cells_0 = lay_cells(rows_0[row_idx])
                                    if col_idx < len(cells_0):
                                        ps_0 = list(cells_0[col_idx].iter(f'{W}p'))
                                        if p_idx < len(ps_0):
                                            p0 = ps_0[p_idx]
                                            cell_goc[key] = (text_accepted(p0), p0)

    return para_goc, cell_goc, para_warn, cell_warn


# ════════════════════════════════════════════════════════════════
# PHẦN 4 — TẠO FILE OUTPUT
# ════════════════════════════════════════════════════════════════

def rand_para_id():
    return f"{random.randint(1, 0xFFFFFFFE):08X}"

def get_max_id(root):
    mx = 0
    for el in root.iter():
        v = el.get(f'{W}id')
        if v and v.isdigit():
            mx = max(mx, int(v))
    return mx

def copy_para_content(src_p, dst_p):
    """
    Copy nội dung (text + format) từ src_p sang dst_p, giữ pPr của dst.
    Xử lý track change:
      - w:del → bỏ qua (nội dung đã bị xóa, không phải gốc)
      - w:ins → bỏ qua (nội dung được thêm mới, không phải gốc)
      - run thường → copy nguyên
    Kết quả: chỉ giữ lại phần text gốc (không bị sửa)
    """
    # Xóa nội dung cũ của dst (giữ pPr)
    for c in list(dst_p):
        if c.tag != f'{W}pPr':
            dst_p.remove(c)
    # Copy từng element từ src — chỉ lấy run thường, bỏ del và ins
    for child in src_p:
        if child.tag == f'{W}pPr':
            continue
        if child.tag in (f'{W}del', f'{W}ins'):
            continue  # bỏ qua tất cả track change
        dst_p.append(copy.deepcopy(child))


def tao_comment_canh_bao(cmt_root, para_ref, cmt_id, warn_list):
    """
    Tạo comment cảnh báo khi không xác định được gốc.
    Format:
      ⚠ Không xác định được nội dung gốc:
      • Chi Ngô Thị Kim (File1_Chi.docx): "nội dung của Chi"
      • Nghi. Trần Ái (File2_Nghi.docx): "nội dung của Nghi"
    """
    ts          = datetime.now(timezone.utc)
    para_id_val = rand_para_id()

    cmt_elem = etree.SubElement(cmt_root, f'{W}comment')
    cmt_elem.set(f'{W}id',     str(cmt_id))
    cmt_elem.set(f'{W}author', 'Cảnh báo')
    cmt_elem.set(f'{W}date',   ts.isoformat())

    cmt_p = etree.SubElement(cmt_elem, f'{W}p')
    cmt_p.set(f'{W14}paraId', para_id_val)
    cmt_p.set(f'{W14}textId', para_id_val)

    lines = ["⚠ Không xác định được nội dung gốc:"]
    for author, filename, text in warn_list:
        lines.append(f"• {author} ({filename}): \"{text}\"")

    for i, line in enumerate(lines):
        r = etree.SubElement(cmt_p, f'{W}r')
        t = etree.SubElement(r, f'{W}t')
        t.set(XML_SPACE, 'preserve')
        t.text = line
        if i < len(lines) - 1:
            etree.SubElement(cmt_p, f'{W}br')

    # Gắn màu đỏ nhạt
    for p in cmt_elem.iter(f'{W}p'):
        pPr = p.find(f'{W}pPr')
        if pPr is None:
            pPr = etree.Element(f'{W}pPr')
            p.insert(0, pPr)
        shd = etree.SubElement(pPr, f'{W}shd')
        shd.set(f'{W}val', 'clear'); shd.set(f'{W}color', 'auto')
        shd.set(f'{W}fill', 'FFC7CE')

    # Anchor
    sid = str(cmt_id)
    rs = etree.Element(f'{W}commentRangeStart'); rs.set(f'{W}id', sid)
    para_ref.insert(0, rs)
    re_e = etree.Element(f'{W}commentRangeEnd'); re_e.set(f'{W}id', sid)
    para_ref.append(re_e)
    rr = etree.Element(f'{W}r')
    rp = etree.SubElement(rr, f'{W}rPr')
    sty = etree.SubElement(rp, f'{W}rStyle'); sty.set(f'{W}val', 'CommentReference')
    cr = etree.SubElement(rr, f'{W}commentReference'); cr.set(f'{W}id', sid)
    para_ref.append(rr)


def cap_nhat_ct(tmp):
    path = os.path.join(tmp, '[Content_Types].xml')
    tree = etree.parse(path); root = tree.getroot()
    ns   = 'http://schemas.openxmlformats.org/package/2006/content-types'
    if not any(e.get('PartName') == '/word/comments.xml'
               for e in root.iter(f'{{{ns}}}Override')):
        ov = etree.SubElement(root, f'{{{ns}}}Override')
        ov.set('PartName', '/word/comments.xml')
        ov.set('ContentType', CT_COMMENTS)
    tree.write(path, xml_declaration=True, encoding='UTF-8', standalone=True)

def cap_nhat_rels(tmp):
    path = os.path.join(tmp, 'word', '_rels', 'document.xml.rels')
    tree = etree.parse(path); root = tree.getroot()
    ns_r = 'http://schemas.openxmlformats.org/package/2006/relationships'
    if not any(e.get('Type') == REL_COMMENTS for e in root):
        used = {e.get('Id') for e in root}
        rid  = next(f'rId{i}' for i in range(100, 999) if f'rId{i}' not in used)
        rel  = etree.SubElement(root, f'{{{ns_r}}}Relationship')
        rel.set('Id', rid); rel.set('Type', REL_COMMENTS); rel.set('Target', 'comments.xml')
    tree.write(path, xml_declaration=True, encoding='UTF-8', standalone=True)


def tao_file_goc(all_info, output_path):
    """
    Tạo file gốc sạch:
    - Cấu trúc (header, footer, layout) = file mới nhất
    - Từng đoạn/ô = bản được bầu là gốc (text + format)
    - Đoạn hòa = file cũ nhất + comment cảnh báo
    """
    # Cấu trúc = file mới nhất
    newest_path = all_info[-1][0]
    oldest_path = all_info[0][0]

    shutil.copy(newest_path, output_path)

    print('\n   🔍 Xác định nội dung gốc...')
    para_goc, cell_goc, para_warn, cell_warn = xac_dinh_goc(all_info)
    print(f"   ✓ {len(para_goc)} đoạn văn | {len(cell_goc)} ô bảng")
    print(f"   ⚠ {len(para_warn)} đoạn cảnh báo | {len(cell_warn)} ô cảnh báo")

    with tempfile.TemporaryDirectory() as tmp:
        with zipfile.ZipFile(output_path) as z:
            z.extractall(tmp)

        doc_path = os.path.join(tmp, 'word', 'document.xml')
        cmt_path = os.path.join(tmp, 'word', 'comments.xml')

        base_doc = etree.parse(doc_path).getroot()
        body     = base_doc.find(f'{W}body')

        cmt_root = (etree.parse(cmt_path).getroot()
                    if os.path.exists(cmt_path)
                    else etree.fromstring(
                        f'<w:comments xmlns:w="{NS_W}" xmlns:w14="{NS_W14}"/>'.encode()))

        next_cmt_id = get_max_id(base_doc) + 1

        # ── Cập nhật đoạn văn ngoài bảng ──
        paras = [p for p in body if p.tag == f'{W}p']
        for idx, p in enumerate(paras):
            if idx in para_goc:
                goc_txt, _ = para_goc[idx]
                # Xóa sạch nội dung cũ (giữ pPr), thêm text gốc
                rPr = None
                for r in p.findall(f'{W}r'):
                    rPr_elem = r.find(f'{W}rPr')
                    if rPr_elem is not None:
                        import copy as _copy
                        rPr = _copy.deepcopy(rPr_elem)
                        break
                for c in list(p):
                    if c.tag != f'{W}pPr':
                        p.remove(c)
                r = etree.SubElement(p, f'{W}r')
                if rPr is not None: r.append(rPr)
                t = etree.SubElement(r, f'{W}t')
                t.set(XML_SPACE, 'preserve'); t.text = goc_txt
            # Comment cảnh báo nếu hòa
            if idx in para_warn:
                tao_comment_canh_bao(cmt_root, p, next_cmt_id, para_warn[idx])
                next_cmt_id += 1

        # ── Cập nhật ô bảng ──
        for tbl_idx, tbl in enumerate(lay_tables(body)):
            for row_idx, row in enumerate(lay_rows(tbl)):
                for col_idx, tc in enumerate(lay_cells(row)):
                    ps = list(tc.iter(f'{W}p'))
                    for p_idx, p in enumerate(ps):
                        key = (tbl_idx, row_idx, col_idx, p_idx)
                        if key in cell_goc:
                            goc_txt, goc_para = cell_goc[key]
                            copy_para_content(goc_para, p)
                        if key in cell_warn:
                            tao_comment_canh_bao(
                                cmt_root, p, next_cmt_id, cell_warn[key])
                            next_cmt_id += 1

        # Ghi lại
        with open(doc_path, 'wb') as f:
            f.write(etree.tostring(base_doc, xml_declaration=True,
                                   encoding='UTF-8', standalone=True))
        with open(cmt_path, 'wb') as f:
            f.write(etree.tostring(cmt_root, xml_declaration=True,
                                   encoding='UTF-8', standalone=True))

        cap_nhat_ct(tmp)
        cap_nhat_rels(tmp)

        with zipfile.ZipFile(output_path, 'w', zipfile.ZIP_DEFLATED) as z:
            for dp, _, files in os.walk(tmp):
                for fn in files:
                    fp = os.path.join(dp, fn)
                    z.write(fp, os.path.relpath(fp, tmp))

    n_warn = len(para_warn) + len(cell_warn)
    print(f"\n✅ Hoàn thành!")
    if n_warn:
        print(f"   ⚠ {n_warn} chỗ không xác định được gốc → xem comment trong file")
    return n_warn


# ── MAIN ─────────────────────────────────────────────────────
if __name__ == '__main__':
    print("=" * 55)
    print("  TẠO FILE GỐC TỪ MAJORITY VOTE")
    print("=" * 55)

    all_info = tim_file()

    output = 'file_goc_output.docx'
    if os.path.exists(output):
        os.remove(output)

    tao_file_goc(all_info, output)
    print(f"\n→ File output: {output}")
    print("→ Mở Word để kiểm tra nội dung gốc")
