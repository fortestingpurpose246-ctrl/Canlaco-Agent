"""
TỔNG HỢP COMMENTS - V2 (VỚI REPLY THREADING)
==============================================
1. Merge comments từ File1 & File2 vào file gốc
2. Giữ anchor đúng text
3. Trong cùng 1 dòa + cùng 1 loại, sort anchors theo timestamp (cũ → mới)
4. Loại bỏ comment trùng 100%
5. Màu nền: Xanh lá (92D050) = "nội bộ" | Vàng (FFFF00) = đối tác
6. ⭐ LỒ NG GHÉP REPLY: Cùng paragraph + cùng loại → 1 comment chính + replies
7. Tạo commentsExtended.xml + commentsIds.xml cho Word 2019/365
"""

import os, sys, zipfile, shutil, tempfile
from datetime import datetime, timezone
from lxml import etree
from collections import defaultdict

# ── Hằng số ──────────────────────────────────────────────────
NS_W         = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
NS_W14       = 'http://schemas.microsoft.com/office/word/2010/wordml'
NS_W15       = 'http://schemas.microsoft.com/office/word/2012/wordml'
W            = f'{{{NS_W}}}'
W14          = f'{{{NS_W14}}}'
W15          = f'{{{NS_W15}}}'
CT_COMMENTS  = 'application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml'
REL_COMMENTS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments'
COLOR_NOI_BO = '92D050'
COLOR_KHAC   = 'FFFF00'

# ── Tiện ích ─────────────────────────────────────────────────

def la_file_word(path):
    try:
        with zipfile.ZipFile(path) as z:
            return 'word/document.xml' in z.namelist()
    except:
        return False

def doc_xml(zip_path, name):
    with tempfile.TemporaryDirectory() as tmp:
        with zipfile.ZipFile(zip_path) as z:
            z.extractall(tmp)
        full = os.path.join(tmp, *name.split('/'))
        return open(full, 'rb').read() if os.path.exists(full) else None

def lay_text_p(p):
    return ''.join(t.text for t in p.iter(f'{W}t') if t.text).strip()

def lay_timestamp(cmt_elem):
    date_str = cmt_elem.get(f'{W}date', '')
    if not date_str:
        return datetime.max.replace(tzinfo=timezone.utc)
    for fmt in ('%Y-%m-%dT%H:%M:%SZ', '%Y-%m-%dT%H:%M:%S',
                '%Y-%m-%dT%H:%M:%S.%fZ', '%Y-%m-%dT%H:%M:%S.%f'):
        try:
            return datetime.strptime(date_str, fmt).replace(tzinfo=timezone.utc)
        except ValueError:
            continue
    return datetime.max.replace(tzinfo=timezone.utc)

def lay_comment_text(cmt_elem):
    """Lấy toàn bộ text content của comment"""
    return ''.join(t.text for t in cmt_elem.iter(f'{W}t') if t.text).strip()

def la_noi_bo(text):
    """Kiểm tra comment có chứa 'nội bộ' không"""
    return 'nội bộ' in text.lower()

def lay_max_id_cmt(root):
    return max((int(e.get(f'{W}id', -1))
                for e in root if e.tag == f'{W}comment'), default=-1)

def lay_max_id_doc(root):
    return max((int(e.get(f'{W}id', -1))
                for e in root.iter(f'{W}commentRangeStart')), default=-1)

# ── Màu nền ──────────────────────────────────────────────────

def them_mau(cmt_elem, mau):
    for p in cmt_elem.iter(f'{W}p'):
        pPr = p.find(f'{W}pPr')
        if pPr is None:
            pPr = etree.Element(f'{W}pPr')
            p.insert(0, pPr)
        for old in pPr.findall(f'{W}shd'):
            pPr.remove(old)
        shd = etree.SubElement(pPr, f'{W}shd')
        shd.set(f'{W}val',   'clear')
        shd.set(f'{W}color', 'auto')
        shd.set(f'{W}fill',  mau)

# ── Bước 1: Tìm file ─────────────────────────────────────────

def tim_file():
    files = sorted([
        f for f in os.listdir('.')
        if os.path.isfile(f) and not f.endswith('.py')
        and 'tong hop' not in f.lower()
        and la_file_word(f)
    ])
    if len(files) < 2:
        print(f"❌ Cần ≥2 file Word, tìm thấy: {files}"); sys.exit(1)
    goc  = next((f for f in files if 'goc' in f.lower() or 'gốc' in f.lower()), files[-1])
    srcs = [f for f in files if f != goc]
    print(f"✓ File gốc       : {goc}")
    print(f"✓ Lấy comment từ : {', '.join(srcs)}")
    return goc, srcs

# ── Bước 2: Merge comments.xml + ghi nhớ anchor ──────────────

def merge_source(base_cmt, src_path, id_offset):
    """
    Merge comments từ src_path → base_cmt.
    Trả về id_map {old_id: new_id} cho các comment được thêm.
    """
    src_cmt_bytes = doc_xml(src_path, 'word/comments.xml')
    if not src_cmt_bytes:
        return {}, 0, 0, 0

    src_cmt = etree.fromstring(src_cmt_bytes)

    # Text đã có (dedup)
    da_co = set(
        lay_comment_text(e)
        for e in base_cmt if e.tag == f'{W}comment'
    )

    id_map = {}
    xanh = vang = trung = 0

    for cmt in src_cmt:
        if cmt.tag != f'{W}comment':
            continue
        text = lay_comment_text(cmt)
        if not text:
            continue

        old_id = int(cmt.get(f'{W}id', 0))

        if text in da_co:
            trung += 1
            continue

        new_cmt = etree.fromstring(etree.tostring(cmt))
        new_id  = old_id + id_offset
        new_cmt.set(f'{W}id', str(new_id))

        noi_bo = la_noi_bo(text)
        them_mau(new_cmt, COLOR_NOI_BO if noi_bo else COLOR_KHAC)

        # Thêm w14:paraId vào mỗi paragraph của comment (Word cần để threading)
        import random
        for p in new_cmt.iter(f'{W}p'):
            if not p.get(f'{W14}paraId'):
                unique_id = f"{random.randint(1, 0xFFFFFFFE):08X}"
                p.set(f'{W14}paraId', unique_id)
                p.set(f'{W14}textId', unique_id)

        base_cmt.append(new_cmt)
        da_co.add(text)
        id_map[old_id] = new_id
        if noi_bo: xanh += 1
        else:      vang  += 1

    if trung:
        print(f"      ⚠ Bỏ qua trùng : {trung}")
    return id_map, xanh, vang, trung

# ── Bước 3: Thêm anchors vào document.xml ────────────────────

def them_anchor(doc_root, src_path, id_map):
    """
    Đọc document.xml của source, tìm paragraph có commentRangeStart,
    match vào paragraph tương ứng trong doc_root theo text,
    thêm commentRangeStart/End/Reference (với ID đã đổi).
    """
    src_doc_bytes = doc_xml(src_path, 'word/document.xml')
    if not src_doc_bytes or not id_map:
        return 0

    src_doc = etree.fromstring(src_doc_bytes)

    # Bản đồ text → paragraph trong base
    para_map = {}
    for p in doc_root.iter(f'{W}p'):
        txt = lay_text_p(p)
        if txt and txt not in para_map:
            para_map[txt] = p

    matched = unmatched = 0
    body = doc_root.find(f'{W}body')

    # Paragraph cuối cùng (fallback)
    last_p = next((c for c in reversed(list(body)) if c.tag == f'{W}p'), None)
    if last_p is None:
        last_p = etree.SubElement(body, f'{W}p')

    for src_p in src_doc.iter(f'{W}p'):
        for rs in src_p.findall(f'{W}commentRangeStart'):
            old_id = int(rs.get(f'{W}id', -1))
            if old_id not in id_map:
                continue                  # comment trùng → bỏ qua

            new_id = id_map[old_id]
            sid    = str(new_id)
            txt    = lay_text_p(src_p)
            bp     = para_map.get(txt, last_p)

            # Thêm commentRangeStart vào đầu paragraph
            new_rs = etree.Element(f'{W}commentRangeStart')
            new_rs.set(f'{W}id', sid)
            bp.insert(0, new_rs)

            # commentRangeEnd + commentReference vào cuối
            new_re = etree.Element(f'{W}commentRangeEnd')
            new_re.set(f'{W}id', sid)
            bp.append(new_re)

            ref_run = etree.Element(f'{W}r')
            rPr = etree.SubElement(ref_run, f'{W}rPr')
            sty = etree.SubElement(rPr, f'{W}rStyle')
            sty.set(f'{W}val', 'CommentReference')
            cref = etree.SubElement(ref_run, f'{W}commentReference')
            cref.set(f'{W}id', sid)
            bp.append(ref_run)

            if bp is last_p and not txt:
                unmatched += 1
            else:
                matched += 1

    print(f"      Anchors gắn   : {matched}"
          + (f" (+{unmatched} fallback)" if unmatched else ""))
    return matched

# ── Bước 4: Sort anchors trong từng paragraph theo timestamp ──

def sort_anchors_trong_paragraph(doc_root, cmt_root):
    """
    Với mỗi paragraph có ≥2 commentRangeStart,
    sắp xếp lại theo timestamp của comment tương ứng (cũ → mới).
    """
    # Bảng tra: comment_id → timestamp
    id_to_ts = {
        int(e.get(f'{W}id')): lay_timestamp(e)
        for e in cmt_root if e.tag == f'{W}comment'
    }

    sorted_count = 0

    for para in doc_root.iter(f'{W}p'):
        starts = [e for e in para if e.tag == f'{W}commentRangeStart']
        if len(starts) < 2:
            continue

        ids = [int(s.get(f'{W}id', -1)) for s in starts]

        # Kiểm tra thứ tự đã đúng chưa
        ts_list = [id_to_ts.get(cid, datetime.max.replace(tzinfo=timezone.utc))
                   for cid in ids]
        if ts_list == sorted(ts_list):
            continue   # Đã đúng thứ tự, bỏ qua

        # Xóa tất cả commentRangeStart, End, Reference run khỏi paragraph
        for elem in list(para):
            if elem.tag in (f'{W}commentRangeStart', f'{W}commentRangeEnd'):
                para.remove(elem)
            elif elem.tag == f'{W}r':
                if elem.find(f'.//{W}commentReference') is not None:
                    para.remove(elem)

        # Sort IDs theo timestamp
        ids_sorted = sorted(ids,
                            key=lambda cid: id_to_ts.get(
                                cid, datetime.max.replace(tzinfo=timezone.utc)))

        # Thêm lại theo thứ tự mới: tất cả Start ở đầu → End+Ref ở cuối
        for i, cid in enumerate(ids_sorted):
            rs = etree.Element(f'{W}commentRangeStart')
            rs.set(f'{W}id', str(cid))
            para.insert(i, rs)

        for cid in ids_sorted:
            re = etree.Element(f'{W}commentRangeEnd')
            re.set(f'{W}id', str(cid))
            para.append(re)

            ref_run = etree.Element(f'{W}r')
            rPr = etree.SubElement(ref_run, f'{W}rPr')
            sty = etree.SubElement(rPr, f'{W}rStyle')
            sty.set(f'{W}val', 'CommentReference')
            cref = etree.SubElement(ref_run, f'{W}commentReference')
            cref.set(f'{W}id', str(cid))
            para.append(ref_run)

        sorted_count += 1

    return sorted_count

# ── Bước 5: Sort comments.xml theo timestamp ─────────────────

def sap_xep_comments(cmt_root):
    cmts = [e for e in cmt_root if e.tag == f'{W}comment']
    if not any(e.get(f'{W}date', '') for e in cmts):
        return 0
    for c in cmts:
        cmt_root.remove(c)
    cmts.sort(key=lay_timestamp)        # cũ → mới, stable sort
    for c in cmts:
        cmt_root.append(c)
    return len(cmts)

# ── Bước 6: REPLY THREADING ──────────────────────────────────

def xac_dinh_para_cho_comment(doc_root, cmt_root):
    """
    Xác định paragraph nào chứa mỗi comment.
    Trả về: {comment_id: para_text}
    """
    cmt_to_para = {}
    
    for para in doc_root.iter(f'{W}p'):
        para_text = lay_text_p(para)
        for start in para.findall(f'{W}commentRangeStart'):
            cmt_id = int(start.get(f'{W}id', -1))
            if cmt_id >= 0:
                cmt_to_para[cmt_id] = para_text
    
    return cmt_to_para

def tao_parent_reply_map(cmt_root, cmt_to_para):
    """
    Tạo mapping: {comment_id: parent_id}
    
    Logic:
    - Group comments by (para_text, comment_type)
    - Trong mỗi group, sort by timestamp
    - Comment cũ nhất = parent (map[cid] = cid)
    - Comments còn lại = replies (map[cid] = parent_id)
    """
    # Group by (paragraph, type)
    groups = defaultdict(list)  # (para_text, type) → [(cmt_id, timestamp, cmt_elem)]
    
    for cmt in cmt_root:
        if cmt.tag != f'{W}comment':
            continue
        
        cmt_id = int(cmt.get(f'{W}id', -1))
        if cmt_id < 0:
            continue
        
        text = lay_comment_text(cmt)
        ts = lay_timestamp(cmt)
        cmt_type = 'nội_bộ' if la_noi_bo(text) else 'đối_tác'
        para_text = cmt_to_para.get(cmt_id, '')
        
        groups[(para_text, cmt_type)].append((cmt_id, ts, cmt))
    
    # Tạo parent-reply map
    parent_map = {}  # cmt_id → parent_id
    
    for (para_text, cmt_type), items in groups.items():
        if not items:
            continue
        
        # Sort by timestamp (cũ → mới)
        items.sort(key=lambda x: x[1])
        
        parent_id = items[0][0]  # Comment cũ nhất = parent
        parent_map[parent_id] = parent_id  # Parent maps to itself
        
        # Replies maps to parent
        for cmt_id, _, _ in items[1:]:
            parent_map[cmt_id] = parent_id
    
    return parent_map

def tao_comments_extended(cmt_root, parent_map):
    """
    Tạo commentsExtended.xml với reply threading.
    Format Word 2021 đúng:
      Root   : <w15:commentsEx>
      Entries: <w15:commentEx w15:paraId="..." w15:done="0"/>
      Replies: <w15:commentEx w15:paraId="..." w15:paraIdParent="..." w15:done="0"/>
    w15:paraId phải match với w14:paraId của paragraph trong comments.xml
    """
    ext_root = etree.Element(f'{W15}commentsEx', nsmap={
        'w':   NS_W,
        'w14': NS_W14,
        'w15': NS_W15,
    })

    # Đọc w14:paraId thực từ paragraph đầu tiên của mỗi comment
    import random
    cmt_id_to_para_id = {}

    for cmt in cmt_root:
        if cmt.tag != f'{W}comment':
            continue
        cmt_id = int(cmt.get(f'{W}id', -1))
        if cmt_id < 0:
            continue

        first_p = cmt.find(f'.//{W}p')
        if first_p is not None:
            para_id = first_p.get(f'{W14}paraId')
            if not para_id:
                para_id = f"{random.randint(1, 0xFFFFFFFE):08X}"
                first_p.set(f'{W14}paraId', para_id)
                first_p.set(f'{W14}textId', para_id)
        else:
            para_id = f"{random.randint(1, 0xFFFFFFFE):08X}"

        cmt_id_to_para_id[cmt_id] = para_id

    # Tạo <w15:commentEx> cho mỗi comment
    for cmt in cmt_root:
        if cmt.tag != f'{W}comment':
            continue
        cmt_id = int(cmt.get(f'{W}id', -1))
        if cmt_id < 0:
            continue

        entry = etree.SubElement(ext_root, f'{W15}commentEx')
        entry.set(f'{W15}paraId', cmt_id_to_para_id[cmt_id])
        entry.set(f'{W15}done', '0')

        # Reply: thêm paraIdParent trỏ về parent
        if parent_map.get(cmt_id) != cmt_id:
            parent_id = parent_map.get(cmt_id, cmt_id)
            entry.set(f'{W15}paraIdParent', cmt_id_to_para_id.get(parent_id, '00000000'))

    return ext_root, cmt_id_to_para_id

def tao_comments_ids(cmt_root, cmt_id_to_para_id):
    """
    Tạo commentsIds.xml cho Word 2019/365 compatibility.
    Mỗi commentId cần w15:val (comment ID) và w15:paraId (link với commentsExtended).
    """
    ids_root = etree.Element(f'{W15}commentsIds', nsmap={
        'w15': NS_W15,
    })
    
    for cmt in cmt_root:
        if cmt.tag != f'{W}comment':
            continue
        cmt_id = int(cmt.get(f'{W}id', -1))
        if cmt_id >= 0:
            cid_elem = etree.SubElement(ids_root, f'{W15}commentId')
            cid_elem.set(f'{W15}val', str(cmt_id))
            if cmt_id in cmt_id_to_para_id:
                cid_elem.set(f'{W15}paraId', cmt_id_to_para_id[cmt_id])
    
    return ids_root

# ── Bước 7: Cập nhật Content_Types & rels ────────────────────

def cap_nhat_ct(tmp):
    path = os.path.join(tmp, '[Content_Types].xml')
    tree = etree.parse(path); root = tree.getroot()
    ns   = 'http://schemas.openxmlformats.org/package/2006/content-types'
    
    # Thêm comments.xml nếu chưa có
    if not any(e.get('PartName') == '/word/comments.xml'
               for e in root.iter(f'{{{ns}}}Override')):
        ov = etree.SubElement(root, f'{{{ns}}}Override')
        ov.set('PartName', '/word/comments.xml')
        ov.set('ContentType', CT_COMMENTS)
    
    # Thêm commentsExtended.xml nếu chưa có
    ct_ext = 'application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml'
    if not any(e.get('PartName') == '/word/commentsExtended.xml'
               for e in root.iter(f'{{{ns}}}Override')):
        ov = etree.SubElement(root, f'{{{ns}}}Override')
        ov.set('PartName', '/word/commentsExtended.xml')
        ov.set('ContentType', ct_ext)
    
    # Thêm commentsIds.xml nếu chưa có
    ct_ids = 'application/vnd.openxmlformats-officedocument.wordprocessingml.commentsIds+xml'
    if not any(e.get('PartName') == '/word/commentsIds.xml'
               for e in root.iter(f'{{{ns}}}Override')):
        ov = etree.SubElement(root, f'{{{ns}}}Override')
        ov.set('PartName', '/word/commentsIds.xml')
        ov.set('ContentType', ct_ids)
    
    tree.write(path, xml_declaration=True, encoding='UTF-8', standalone=True)

def cap_nhat_rels(tmp):
    path = os.path.join(tmp, 'word', '_rels', 'document.xml.rels')
    tree = etree.parse(path); root = tree.getroot()
    ns   = 'http://schemas.openxmlformats.org/package/2006/relationships'
    
    # Thêm comments relationship nếu chưa có
    if not any(e.get('Type') == REL_COMMENTS for e in root):
        used = {e.get('Id') for e in root}
        rid  = next(f'rId{i}' for i in range(100, 200) if f'rId{i}' not in used)
        rel  = etree.SubElement(root, f'{{{ns}}}Relationship')
        rel.set('Id', rid); rel.set('Type', REL_COMMENTS); rel.set('Target', 'comments.xml')
    
    # Thêm commentsExtended relationship - check by Target để tránh duplicate
    rel_ext = 'http://schemas.microsoft.com/office/word/2011/relationships/commentsExtended'
    if not any(e.get('Target') == 'commentsExtended.xml' for e in root):
        used = {e.get('Id') for e in root}
        rid  = next(f'rId{i}' for i in range(100, 200) if f'rId{i}' not in used)
        rel  = etree.SubElement(root, f'{{{ns}}}Relationship')
        rel.set('Id', rid); rel.set('Type', rel_ext); rel.set('Target', 'commentsExtended.xml')

    # Thêm commentsIds relationship - check by Target để tránh duplicate
    rel_ids = 'http://schemas.microsoft.com/office/2016/09/relationships/commentsIds'
    if not any(e.get('Target') == 'commentsIds.xml' for e in root):
        used = {e.get('Id') for e in root}
        rid  = next(f'rId{i}' for i in range(100, 200) if f'rId{i}' not in used)
        rel  = etree.SubElement(root, f'{{{ns}}}Relationship')
        rel.set('Id', rid); rel.set('Type', rel_ids); rel.set('Target', 'commentsIds.xml')

    tree.write(path, xml_declaration=True, encoding='UTF-8', standalone=True)

# ── Main ─────────────────────────────────────────────────────

def merge_all(goc, srcs, output):
    shutil.copy(goc, output)

    with tempfile.TemporaryDirectory() as tmp:
        with zipfile.ZipFile(output) as z:
            z.extractall(tmp)

        doc_path = os.path.join(tmp, 'word', 'document.xml')
        cmt_path = os.path.join(tmp, 'word', 'comments.xml')

        base_doc = etree.parse(doc_path).getroot()
        base_cmt = (etree.parse(cmt_path).getroot() if os.path.exists(cmt_path)
                    else etree.fromstring(f'<w:comments xmlns:w="{NS_W}"/>'.encode()))

        id_offset   = max(lay_max_id_cmt(base_cmt), lay_max_id_doc(base_doc)) + 1
        total_xanh  = total_vang = 0

        for src in srcs:
            print(f"\n   📄 {src}:")
            id_map, xanh, vang, _ = merge_source(base_cmt, src, id_offset)
            them_anchor(base_doc, src, id_map)

            id_offset    = lay_max_id_cmt(base_cmt) + 1
            total_xanh  += xanh
            total_vang  += vang
            print(f"      Comments gộp  : {xanh + vang} (🟢{xanh} 🟡{vang})")

        # Sort comments.xml theo timestamp
        n_sorted = sap_xep_comments(base_cmt)
        if n_sorted:
            print(f"\n   🕐 Đã sort {n_sorted} comments theo thời gian")

        # Sort anchors trong từng paragraph theo timestamp
        n_para = sort_anchors_trong_paragraph(base_doc, base_cmt)
        if n_para:
            print(f"   📌 Đã sort anchors trong {n_para} đoạn có ≥2 comments")

        # ⭐ REPLY THREADING
        print(f"\n   ⭐ Tạo reply threads...")
        cmt_to_para = xac_dinh_para_cho_comment(base_doc, base_cmt)
        parent_map = tao_parent_reply_map(base_cmt, cmt_to_para)
        
        # Đếm số replies được tạo
        n_replies = sum(1 for pid in parent_map.values() if pid != pid)  # False condition
        n_parent = len(set(parent_map.values()))
        print(f"      Nhóm comments  : {n_parent} (nội bộ + đối tác)")
        
        ext_root, cmt_id_to_para_id = tao_comments_extended(base_cmt, parent_map)
        ids_root = tao_comments_ids(base_cmt, cmt_id_to_para_id)

        # Ghi files
        with open(doc_path, 'wb') as f:
            f.write(etree.tostring(base_doc, xml_declaration=True,
                                   encoding='UTF-8', standalone=True))
        with open(cmt_path, 'wb') as f:
            f.write(etree.tostring(base_cmt, xml_declaration=True,
                                   encoding='UTF-8', standalone=True))
        
        # Ghi commentsExtended.xml
        ext_path = os.path.join(tmp, 'word', 'commentsExtended.xml')
        with open(ext_path, 'wb') as f:
            f.write(etree.tostring(ext_root, xml_declaration=True,
                                   encoding='UTF-8', standalone=True))
        
        # Ghi commentsIds.xml
        ids_path = os.path.join(tmp, 'word', 'commentsIds.xml')
        with open(ids_path, 'wb') as f:
            f.write(etree.tostring(ids_root, xml_declaration=True,
                                   encoding='UTF-8', standalone=True))

        cap_nhat_ct(tmp)
        cap_nhat_rels(tmp)

        with zipfile.ZipFile(output, 'w', zipfile.ZIP_DEFLATED) as z:
            for dp, _, files in os.walk(tmp):
                for fn in files:
                    fp = os.path.join(dp, fn)
                    z.write(fp, os.path.relpath(fp, tmp))

    return total_xanh, total_vang


def main():
    print()
    print('=' * 60)
    print('  TỔNG HỢP COMMENTS (V2 - VỚI REPLY THREADING)')
    print('=' * 60)
    print('\n🔍 TÌM FILE...')
    goc, srcs = tim_file()

    output = 'file tong hop.docx'
    if os.path.exists(output):
        os.remove(output)

    print('\n⏳ ĐANG XỬ LÝ...')
    xanh, vang = merge_all(goc, srcs, output)

    print()
    print('=' * 60)
    print('  ✅ HOÀN THÀNH!')
    print('=' * 60)
    print(f'  Tổng comments       : {xanh + vang}')
    print(f'  🟢 Xanh lá (nội bộ)  : {xanh}')
    print(f'  🟡 Vàng (đối tác)     : {vang}')
    print(f'  📄 File output        : {output}')
    print('=' * 60)
    print()
    print('  💡 Mở file → Review → Show Comments')
    print('     Comments cùng dòa + cùng loại sẽ tự động lồng ghép')
    print()

if __name__ == '__main__':
    main()
