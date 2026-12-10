"""
หน้า 🔗 จับคู่บิล (separate from the other pages). Logic lives in bill_match.py; nothing is saved.

1. One upload box for every picture: transfer slips (Electronic bill) and handwritten bills, pictures or .zip.
   A second, optional box takes order files (PDF, e.g. 16-11.pdf): one output PDF per file, receipts in its order.
2. Each picture is read once (OCR): slip or bill, the slip amount, the numbers on the bill. The bill total is the
   number that equals a slip amount. Kinds and amounts can be corrected.
3. ① รอยืนยัน: suggested pairs (same amount), ✅ confirm or ✖ reject; a shared amount shows its slips to pick from.
   ② ยังไม่มีคู่: bills/slips without a pair; fix the amount, pick any slip / bill by hand (also one that was
      rejected or is already paired: it moves), or switch the kind.
   ➕ group builder: any number of handwritten bills with any number of slips, when one shop wrote several bills
      but was paid once, or one bill was paid with several transfers (or both). Both sides are picked by hand, every
      amount can be edited under its picture, and the group is saved only when both totals are equal. Sets of 2-3
      bills that add up to one slip, or of 2-3 slips that add up to one bill, are offered.
      From ②, a bill can join a paired slip (➕ รวมกลุ่มกับบิลเขียนมือเดิม) and a slip can join a paired bill
      (➕ รวมกลุ่มกับบิลโอนเดิม).
   ③ จับคู่แล้ว: confirmed pairs and groups; a pair's slip can be changed (to any slip) or the pair undone; a group
      is opened in the ➕ box with ✏️ แก้กลุ่ม, or undone.
4. ④ Preview และดาวน์โหลด PDF (A4 portrait): pairs show the bill top-left and the slip bottom-right, as large as fits
   without covering; a group shows its bills in a grid with its slips below (one slip bottom-right, several side by
   side). Without order files: one PDF, unpaired slips first, then the pairs. With order files: one PDF per file, in
   the file's line order; an amount found in several files is put where the user chooses; file names are editable.
   The Preview (a fragment with the bill_match_preview editor) shows every page of the chosen file: pictures can be
   moved and resized (paired ones not removed), pages inserted, and extra pictures / PDF pages (one picture per page)
   placed by hand. The downloads use what the preview shows (bill_match.compose + render_pdf).

Every picture can be clicked to see it large (a CSS-only lightbox; the pictures are served as Streamlit media files).
"""
from __future__ import annotations

import hashlib
import io
import json
import re
import zipfile

import pandas as pd
import streamlit as st
from PIL import Image

import bill_match as bm
import bill_match_preview as bmp

UP_TYPES = ["jpg", "jpeg", "png", "webp", "zip"]
LETTERS = "กขคงจฉชซฌญฎฏฐฑฒณดตถทธนบปผฝพฟภม"
NONE = ""            # file choice: in no order file
ALL = "__all__"      # the output with every receipt in one file (not by order file)

_CSS = """<style>
.bmlb{position:relative}
.bmlb input{display:none}
.bmlb .th{display:flex;align-items:center;justify-content:center;cursor:zoom-in;border-radius:6px;overflow:hidden;
  background:rgba(128,128,128,.10);margin:0;width:100%;aspect-ratio:2/3}
.bmlb .th img{width:100%;height:100%;object-fit:contain}
.bmlb .ov{display:none;position:fixed;inset:0;background:rgba(0,0,0,.88);z-index:1000000;cursor:zoom-out;
  align-items:center;justify-content:center;margin:0}
.bmlb input:checked ~ .ov{display:flex}
.bmlb .ov img{max-width:96vw;max-height:94vh;object-fit:contain;box-shadow:0 0 24px rgba(0,0,0,.6)}
.bmlb .ov span{position:absolute;top:10px;right:18px;color:#fff;font-size:28px;line-height:1}
.bmlb .tag{position:absolute;left:4px;top:4px;background:rgba(0,0,0,.6);color:#fff;font-size:12px;padding:1px 6px;
  border-radius:4px;pointer-events:none}
</style>"""


# --------------------------------------------------------------------------- #
# Pictures
# --------------------------------------------------------------------------- #
def _state(name: str, default):
    if name not in st.session_state:
        st.session_state[name] = default
    return st.session_state[name]


def _jpeg(im: Image.Image, longest: int, quality: int) -> bytes:
    im = im.copy()
    im.thumbnail((longest, longest), Image.LANCZOS)
    buf = io.BytesIO()
    im.save(buf, "JPEG", quality=quality)
    return buf.getvalue()


def _media_url(data: bytes, key: str) -> str:
    """Serve bytes as a Streamlit media file (cached by the browser, kept while the page shows it)."""
    from streamlit.runtime import Runtime
    url = Runtime.instance().media_file_mgr.add(data, "image/jpeg", f"bm-{key}")
    return url.lstrip("/")      # relative: also right when the app runs under a sub-path (Streamlit Cloud)


def _pictures(img: dict) -> tuple[bytes, bytes]:
    cache = _state("bm_pics", {})
    if img["id"] not in cache:
        im = bm.open_image(img["data"])
        cache[img["id"]] = (_jpeg(im, 760, 78), _jpeg(im, 1700, 85))
    return cache[img["id"]]


def pic(img: dict, where: str, tag: str = "") -> None:
    """The picture at the column's full width (a 2:3 card); a click opens it large (click again to close)."""
    small, big = _pictures(img)
    s_url = _media_url(small, f"{img['id']}-s")
    b_url = _media_url(big, f"{img['id']}-b")
    n = st.session_state["bm_pic_n"] = st.session_state.get("bm_pic_n", 0) + 1
    cid = f"bm-{where}-{img['id']}-{n}"
    label = f'<span class="tag">{tag}</span>' if tag else ""
    st.html(f'<div class="bmlb"><input type="checkbox" id="{cid}">'
            f'<label class="th" for="{cid}">{label}<img src="{s_url}" alt=""></label>'
            f'<label class="ov" for="{cid}"><span>✕</span><img loading="lazy" src="{b_url}" alt=""></label></div>')


def _collect(ups) -> list[dict]:
    files = [(u.name, u.getvalue()) for u in ups or []]
    sig = tuple((n, len(d)) for n, d in files)
    cache = _state("bm_set", {})
    if cache.get("sig") != sig:
        images, notes = bm.collect_images(files)
        cache.update(sig=sig, images=images, notes=notes)
    for n in cache["notes"]:
        st.warning(n)
    return cache["images"]


def _orders(ups) -> list[dict]:
    """Order files: [{'key', 'name' (file name without .pdf), 'data', 'lines', 'total', 'note'}], in upload order."""
    cache = _state("bm_order_set", {})
    out, seen = [], set()
    for u in ups or []:
        data = u.getvalue()
        key = hashlib.sha1(data).hexdigest()[:12]
        if key in seen:
            continue
        seen.add(key)
        if key not in cache:
            cache[key] = bm.parse_order_pdf(data)
        out.append({"key": key, "name": re.sub(r"\.pdf$", "", u.name, flags=re.I), "data": data, **cache[key]})
    return out


def _analyze(images: list[dict]) -> dict[str, dict]:
    done = _state("bm_read", {})
    todo = [i for i in images if i["id"] not in done]
    if todo:
        how = bm.reader_name()
        if not how:
            st.warning("เครื่องที่รันแอปไม่มีตัวอ่านตัวเลขจากรูป (OCR) — ทุกรูปจะเป็นบิลเขียนมือ "
                       "ให้สลับประเภทและพิมพ์ยอดเองในข้อ ②")
        bar = st.progress(0.0, text=f"กำลังอ่านรูป 0/{len(todo)}... (ครั้งแรกใช้เวลาราว 1-2 วินาทีต่อรูป)")

        def step(n, total):
            bar.progress(n / total, text=f"กำลังอ่านรูป {n}/{total}...")

        for img, r in zip(todo, bm.analyze_all([i["data"] for i in todo], step)):
            done[img["id"]] = r
        bar.empty()
    return {i["id"]: done[i["id"]] for i in images}


def _amount(i: str) -> tuple[float | None, bool]:
    """(value, ok) of a picture's amount text (kept in bm_amt: widget keys vanish while their box is hidden)."""
    try:
        return bm.parse_price(st.session_state.bm_amt.get(i)), True
    except ValueError:
        return None, False


def _save_amount(i: str, wkey: str) -> None:
    st.session_state.bm_amt[i] = st.session_state.get(wkey, "")


def amount_box(i: str, label: str, where: str = "in", **kw) -> None:
    wkey = f"bm_{where}_{i}"
    st.session_state[wkey] = st.session_state.bm_amt.get(i, "")
    st.text_input(label, key=wkey, on_change=_save_amount, args=(i, wkey), **kw)


def _grid(items: list, draw, cols: int, wide=None) -> None:
    """items in rows of cols; an item for which wide(item) is true gets a whole row of its own."""
    row: list = []

    def flush():
        if row:
            for col, item in zip(st.columns(cols), row):
                with col:
                    draw(item)
            row.clear()
    for item in items:
        if wide and wide(item):
            flush()
            draw(item)
        else:
            row.append(item)
            if len(row) == cols:
                flush()
    flush()


def _file_name(name: str, fallback: str) -> str:
    name = re.sub(r'[\\/:*?"<>|]+', " ", (name or "").strip()).strip() or fallback
    return name if name.lower().endswith(".pdf") else name + ".pdf"


# --------------------------------------------------------------------------- #
# Actions (button callbacks: they run before the page is drawn again)
# --------------------------------------------------------------------------- #
def _more() -> dict[str, list[str]]:
    """A group's other slips, by its lead slip (the slip its bills point to in bm_confirmed)."""
    return st.session_state.setdefault("bm_more", {})


def _taken() -> set[str]:
    return set(st.session_state.bm_confirmed.values()) | {x for ex in _more().values() for x in ex}


def _lead_of(s: str) -> str:
    for lead, ex in _more().items():
        if s in ex:
            return lead
    return s


def _detach_slip(s: str) -> None:
    """Take slip s out of its pair / group. The group's bills stay with its other slips, if it has any."""
    confirmed, more = st.session_state.bm_confirmed, _more()
    for ex in more.values():
        if s in ex:
            ex.remove(s)
    rest = more.pop(s, [])
    for b in [k for k, v in confirmed.items() if v == s]:
        if rest:
            confirmed[b] = rest[0]
        else:
            confirmed.pop(b)
    if len(rest) > 1:
        more[rest[0]] = rest[1:]


def _confirm(pairs: list[tuple[str, str]]) -> None:
    confirmed, taken = st.session_state.bm_confirmed, _taken()
    for b, s in pairs:
        if s not in taken and b not in confirmed:
            confirmed[b] = s
            taken.add(s)


def _pair(b: str, s: str) -> None:
    """Pair by hand, whatever happened before: the slip leaves its pair / group (if any), the bill leaves its own,
    and an earlier ✖ ไม่ใช่ between the two is forgotten."""
    _detach_slip(s)
    st.session_state.bm_confirmed[b] = s
    st.session_state.bm_rejected.discard((b, s))


def _reject(b: str, s: str) -> None:
    st.session_state.bm_rejected.add((b, s))


def _clear_rejects() -> None:
    st.session_state.bm_rejected.clear()


def _add_to_group(b: str, s: str) -> None:
    """Several handwritten bills paid with one transfer: b joins the group slip s is in."""
    st.session_state.bm_confirmed[b] = _lead_of(s)
    st.session_state.bm_rejected.discard((b, s))


def _add_slip_to_group(s: str, b: str) -> None:
    """One handwritten bill paid with several transfers: slip s joins the group bill b is in."""
    lead = st.session_state.bm_confirmed.get(b)
    if not lead or lead == s:
        return
    _detach_slip(s)
    _more().setdefault(lead, []).append(s)


def _undo_slip(lead: str) -> None:
    """Undo a pair or a whole group: all its bills and slips go back to ②."""
    confirmed = st.session_state.bm_confirmed
    for b in [k for k, v in confirmed.items() if v == lead]:
        confirmed.pop(b)
    _more().pop(lead, None)


def _change_slip(s_old: str) -> None:
    """A one-slip pair / group moves to another slip (that slip leaves its own pair / group)."""
    s = st.session_state.get(f"bm_chg_{s_old}")
    confirmed = st.session_state.bm_confirmed
    if not s or s == s_old:
        return
    group = [k for k, v in confirmed.items() if v == s_old]
    _detach_slip(s)
    for k in group:
        confirmed[k] = s


def _edit_group(lead: str) -> None:
    """Load a pair / group into the ➕ box to change it."""
    st.session_state.bm_g_slips = [lead] + list(_more().get(lead, []))
    st.session_state.bm_g_bills = [k for k, v in st.session_state.bm_confirmed.items() if v == lead]
    st.toast("เปิดกลุ่มนี้ในช่อง ➕ (ใต้ข้อ ②) แล้ว แก้ได้เลย", icon="✏️")


def _use_combo(combo: list[tuple[str, float]]) -> None:
    st.session_state.bm_g_bills = [b for b, _ in combo]
    for b, v in combo:                       # the amounts that add up become the bills' amounts
        st.session_state.bm_amt[f"{b}-b"] = bm.money(v)


def _use_slip_set(slip_ids: list[str], bill: str, total: float) -> None:
    st.session_state.bm_g_slips = list(slip_ids)
    st.session_state.bm_amt[f"{bill}-b"] = bm.money(total)     # the total they add up to is the bill's amount


def _make_group() -> None:
    """➕ box: the chosen slips and bills become one pair / group; each leaves the pair / group it was in."""
    pos = st.session_state.get("bm_pos", {})
    ss = sorted(st.session_state.get("bm_g_slips") or [], key=lambda x: pos.get(x, 0))
    bs = list(st.session_state.get("bm_g_bills") or [])
    if not ss or not bs:
        return
    confirmed = st.session_state.bm_confirmed
    for x in ss:
        _detach_slip(x)
    for b in bs:
        confirmed.pop(b, None)
    for b in bs:
        confirmed[b] = ss[0]
        for x in ss:
            st.session_state.bm_rejected.discard((b, x))
    if len(ss) > 1:
        _more()[ss[0]] = ss[1:]
    st.session_state.bm_g_slips = []
    st.session_state.bm_g_bills = []


def _clear_builder() -> None:
    st.session_state.bm_g_slips = []
    st.session_state.bm_g_bills = []


def _switch_kind(i: str, kind: str) -> None:
    st.session_state.bm_kind[i] = kind
    _detach_slip(i)
    st.session_state.bm_confirmed.pop(i, None)


def _save_choice(uid: str) -> None:
    v = st.session_state.get(f"bm_fc_{uid}")
    if v is None:
        st.session_state.bm_file_choice.pop(uid, None)
    else:
        st.session_state.bm_file_choice[uid] = v


def _save_name(key: str) -> None:
    st.session_state.bm_names[key] = st.session_state.get(f"bm_nm_{key}", "")


# --------------------------------------------------------------------------- #
# Page
# --------------------------------------------------------------------------- #
def render(show_flash=None) -> None:
    st.title("🔗 จับคู่บิลโอนกับบิลเขียนมือ")
    if show_flash:
        show_flash()
    st.caption("อัปโหลดรูปทั้งหมดในช่องเดียว → แอปแยกบิลโอนกับบิลเขียนมือ อ่านยอดเงิน แล้วจับคู่ให้ → ตรวจแล้วกดยืนยัน "
               "→ ดาวน์โหลด PDF (A4) • กดที่รูปเพื่อดูรูปใหญ่ • ไม่มีการบันทึกข้อมูลใดๆ")
    u1, u2 = st.columns([3, 2])
    ups = u1.file_uploader("รูปบิลทั้งหมด (บิลโอน + บิลเขียนมือ ปนกันได้) — รูป หรือ .zip", type=UP_TYPES,
                           accept_multiple_files=True, key="bm_up",
                           help="เลือกได้หลายไฟล์ ไฟล์ .zip จะใช้ทุกรูปที่อยู่ข้างใน")
    order_ups = u2.file_uploader("ไฟล์ลำดับ (PDF) — ไม่บังคับ", type=["pdf"], accept_multiple_files=True,
                                 key="bm_order",
                                 help="เช่น 16-11.pdf, 16-11.1.pdf: แต่ละไฟล์จะได้ PDF ของตัวเอง 1 ไฟล์ "
                                      "เรียงใบเสร็จตามรายการในไฟล์ (จับจากยอดเงิน)")
    images = _collect(ups)
    orders = _orders(order_ups)
    for o in orders:
        if o["note"]:
            st.warning(f"{o['name']}.pdf: {o['note']}")
    if not images:
        st.info("อัปโหลดรูปบิลโอนกับรูปบิลเขียนมือ (ทั้งหมดรวมกันในช่องเดียวได้เลย) • "
                "ถ้าต้องการเรียงตามไฟล์ เช่น 16-11.pdf ให้อัป PDF นั้นในช่องขวา")
        return
    st.html(_CSS)
    st.session_state["bm_pic_n"] = 0
    read = _analyze(images)
    by_id = {i["id"]: i for i in images}
    order = {i["id"]: n for n, i in enumerate(images, 1)}
    kind_over = _state("bm_kind", {})
    kind = {i: kind_over.get(i, read[i]["kind"]) for i in by_id}
    slips = [i for i in by_id if kind[i] == "slip"]
    bills = [i for i in by_id if kind[i] == "bill"]

    # amounts: slips from the picture; bills = the number on the bill that equals a slip amount.
    # Kept per picture and kind ("<id>" for a slip, "<id>-b" for a bill) so switching the kind starts fresh.
    amt = _state("bm_amt", {})
    for s in slips:
        if s not in amt:
            amt[s] = bm.money(read[s]["amount"]) if read[s]["amount"] is not None else ""
    slip_amt = {s: _amount(s)[0] for s in slips}
    guessed = _state("bm_guess", {})
    for b in bills:
        if f"{b}-b" not in amt:
            g, how = bm.guess_bill_amount(read[b]["numbers"], list(slip_amt.values()))
            guessed[b] = how
            amt[f"{b}-b"] = bm.money(g) if g is not None else ""
    bill_amt = {b: _amount(f"{b}-b")[0] for b in bills}

    confirmed = _state("bm_confirmed", {})          # {bill: lead slip}
    more = _state("bm_more", {})                     # {lead slip: [the group's other slips]}
    rejected = _state("bm_rejected", set())
    st.session_state.bm_pos = order
    for b, s in list(confirmed.items()):
        if b not in bill_amt or s not in slip_amt:
            confirmed.pop(b)
    seen = set(confirmed.values())
    for lead in list(more):
        if lead not in seen:
            more.pop(lead)
    for lead in more:
        more[lead] = [x for x in sorted(set(more[lead]), key=order.get) if x in slip_amt and x not in seen]
        seen.update(more[lead])
    extra_slips = {x for ex in more.values() for x in ex}
    sug = bm.suggest(slip_amt, bill_amt, confirmed, rejected, also_taken=extra_slips)
    pairs = bm.pairs_of(confirmed, slips, bills, more)    # [((bill, ...), (slip, ...))] in slip upload order
    bills_of = {x: list(bs) for bs, ss in pairs for x in ss}
    lead_of = {x: ss_lead for bs, ss in pairs for ss_lead in [confirmed[bs[0]]] for x in ss}

    def nums(ids) -> str:
        return " + ".join(str(order[i]) for i in ids)

    def slip_label(s: str, mine: str | None = None) -> str:
        a = slip_amt.get(s)
        text = f"{bm.money(a) if a is not None else '?'} บาท (รูปที่ {order[s]})"
        if s in bills_of and s != mine:
            text += f" • จับคู่อยู่แล้วกับรูปที่ {nums(bills_of[s])}"
        return text

    def bill_label(b: str) -> str:
        a = bill_amt.get(b)
        text = f"{bm.money(a) if a is not None else '?'} บาท (รูปที่ {order[b]})"
        return text + (" • จับคู่อยู่แล้ว (จะย้ายมา)" if b in confirmed else "")

    m = st.columns(5)
    m[0].metric("บิลโอน", len(slips))
    m[1].metric("บิลเขียนมือ", len(bills))
    m[2].metric("รอยืนยัน", len(sug["pairs"]) + len(sug["choices"]))
    m[3].metric("ยังไม่มีคู่", len(sug["free_bills"]) + len(sug["free_slips"]))
    m[4].metric("จับคู่แล้ว", len(pairs))

    def amt_line(b: str, s: str) -> str:
        warn = " • ⚠️ ยอดบิลอ่านแบบเดา" if guessed.get(b) == "near" else ""
        return f"ยอด **{bm.money(slip_amt[s])}** • รูปที่ {order[b]} + {order[s]}{warn}"

    # ---------------- 1. suggested pairs ---------------- #
    st.subheader(f"① รอยืนยัน ({len(sug['pairs']) + len(sug['choices'])})")
    if rejected:
        st.button(f"↩️ ยกเลิก ✖ ไม่ใช่ ที่กดไปทั้งหมด ({len(rejected)})", key="bm_unrej", on_click=_clear_rejects,
                  type="tertiary", help="คู่ที่เคยกด ✖ จะกลับมาให้ยืนยันอีกครั้ง (เลือกจับคู่เองในข้อ ② ได้เสมออยู่แล้ว)")
    if not sug["pairs"] and not sug["choices"]:
        st.caption("ไม่มีคู่ที่รอยืนยัน")
    if sug["pairs"]:
        st.caption("บิลเขียนมือ (ซ้าย) กับบิลโอน (ขวา) ที่ยอดตรงกัน • ✅ ยืนยัน = ย้ายไปจับคู่แล้ว • "
                   "✖ ไม่ใช่ = ไม่เสนอคู่นี้อีก (ยังเลือกจับคู่เองในข้อ ② ได้)")
        st.button(f"✅ ยืนยันทั้งหมด ({len(sug['pairs'])} คู่)", type="primary", on_click=_confirm,
                  args=(sug["pairs"],), key="bm_all")

        def draw_pair(p):
            b, s = p
            with st.container(border=True):
                c1, c2 = st.columns(2, gap="small")
                with c1:
                    pic(by_id[b], "sp", "เขียนมือ")
                with c2:
                    pic(by_id[s], "sp", "บิลโอน")
                st.markdown(amt_line(b, s))
                k1, k2 = st.columns(2, gap="small")
                k1.button("✅ ยืนยัน", key=f"bm_ok_{b}_{s}", on_click=_confirm, args=([(b, s)],), width="stretch")
                k2.button("✖ ไม่ใช่", key=f"bm_no_{b}_{s}", on_click=_reject, args=(b, s), width="stretch")
        _grid(sug["pairs"], draw_pair, 2)

    if sug["choices"]:
        st.markdown("**ยอดซ้ำ — เลือกบิลโอนที่ถูก**")

        def draw_choice(c):
            b, ss = c
            with st.container(border=True):
                cols = st.columns(max(4, 1 + len(ss)), gap="small")
                with cols[0]:
                    pic(by_id[b], "ch", "เขียนมือ")
                    st.caption(f"ยอด {bm.money(bill_amt[b])} • รูปที่ {order[b]}")
                for n, (col, s) in enumerate(zip(cols[1:], ss)):
                    with col:
                        pic(by_id[s], "ch", f"บิลโอน {LETTERS[n % len(LETTERS)]}")
                        st.button(f"เลือก {LETTERS[n % len(LETTERS)]}", key=f"bm_pick_{b}_{s}", on_click=_confirm,
                                  args=([(b, s)],), width="stretch")
        _grid(sug["choices"], draw_choice, 1)

    # ---------------- 2. not paired ---------------- #
    free_b, free_s = sug["free_bills"], sug["free_slips"]
    st.subheader(f"② ยังไม่มีคู่ ({len(free_b) + len(free_s)})")
    st.caption("แก้ยอดให้ตรงกับบิลโอน แล้วคู่จะขึ้นในข้อ ① เอง • หรือเลือกจับคู่เอง (เลือกได้ทุกใบ "
               "รวมถึงใบที่เคยกด ✖ หรือจับคู่ไปแล้ว) • ถ้าแอปแยกประเภทผิด กด ↔ เพื่อสลับ")
    open_slips = [s for s in slips if s not in bills_of]
    all_slips = open_slips + [s for s in slips if s in bills_of]
    open_bills = [b for b in bills if b not in confirmed]
    all_bills = open_bills + [b for b in bills if b in confirmed]
    # The counts change after every pairing, and a tab whose label changes jumps back to the first
    # tab, so the open tab is remembered by position and passed back as the default.
    tab_labels = [f"บิลเขียนมือ ({len(free_b)})", f"บิลโอนที่ไม่มีบิลเขียนมือ ({len(free_s)})"]
    tab_mem = _state("bm_tab_mem", {"i": 0, "labels": []})
    tab_mem["labels"] = tab_labels

    def _keep_tab():
        v = st.session_state.get("bm_free_tab")
        tab_mem["i"] = tab_mem["labels"].index(v) if v in tab_mem["labels"] else 0

    t_bill, t_slip = st.tabs(tab_labels, key="bm_free_tab", default=tab_labels[tab_mem["i"]], on_change=_keep_tab)
    with t_bill:
        if not free_b:
            st.caption("ไม่มี")

        def draw_free_bill(b):
            with st.container(border=True):
                pic(by_id[b], "fb", f"รูปที่ {order[b]}")
                v, ok = _amount(f"{b}-b")
                amount_box(f"{b}-b", "ยอด (บาท)" + ("" if v is not None or not ok else " ⚠️ ใส่เอง"),
                           placeholder="เช่น 2,220")
                if not ok:
                    st.caption("⚠️ ใส่ยอดเป็นตัวเลข")
                elif v is not None:
                    if any((b, s) in rejected and bm.same_amount(v, slip_amt[s]) for s in slips):
                        st.caption("เคยกด ✖ ไม่ใช่ กับบิลโอนยอดนี้ — ถ้ากดผิด เลือกจับคู่เองด้านล่างได้")
                    else:
                        st.caption("ไม่มีบิลโอนยอดนี้ที่ยังว่าง")
                pick = st.selectbox("เลือกบิลโอนเอง", all_slips, index=None, key=f"bm_man_{b}",
                                    format_func=slip_label, placeholder="เลือกบิลโอน...")
                if pick:
                    pic(by_id[pick], "man", "บิลโอน")
                    if pick in bills_of:
                        st.button("➕ รวมกลุ่มกับบิลเขียนมือเดิม", key=f"bm_madd_{b}", on_click=_add_to_group,
                                  args=(b, pick), width="stretch", type="primary",
                                  help="บิลเขียนมือหลายใบ รวมกันเท่ากับบิลโอนใบนี้ (จะอยู่หน้าเดียวกันใน PDF)")
                        st.button("✅ จับคู่แทนใบเดิม", key=f"bm_mok_{b}", on_click=_pair, args=(b, pick),
                                  width="stretch")
                    else:
                        st.button("✅ จับคู่", key=f"bm_mok_{b}", on_click=_pair, args=(b, pick), width="stretch")
                st.button("↔ นี่คือบิลโอน", key=f"bm_kb_{b}", on_click=_switch_kind, args=(b, "slip"), type="tertiary")
        _grid(free_b, draw_free_bill, 4)
    with t_slip:
        if not free_s:
            st.caption("ไม่มี")
        else:
            st.caption("บิลโอนเหล่านี้จะได้หน้าละใบใน PDF")

        def draw_free_slip(s):
            with st.container(border=True):
                pic(by_id[s], "fs", f"รูปที่ {order[s]}")
                v, ok = _amount(s)
                amount_box(s, "ยอดโอน" + (" ⚠️ ตรวจดู" if not read[s]["sure"] or v is None else ""))
                if not ok:
                    st.caption("⚠️ ใส่ยอดเป็นตัวเลข")
                if all_bills:
                    pick = st.selectbox("เลือกบิลเขียนมือเอง", all_bills, index=None, key=f"bm_mans_{s}",
                                        format_func=bill_label, placeholder="เลือกบิลเขียนมือ...")
                    if pick:
                        pic(by_id[pick], "mans", "เขียนมือ")
                        if pick in confirmed:
                            st.button("➕ รวมกลุ่มกับบิลโอนเดิม", key=f"bm_msadd_{s}", on_click=_add_slip_to_group,
                                      args=(s, pick), width="stretch", type="primary",
                                      help="บิลโอนหลายใบ รวมกันเท่ากับบิลเขียนมือใบนี้ (จะอยู่หน้าเดียวกันใน PDF)")
                            st.button("✅ จับคู่แทนใบเดิม", key=f"bm_msok_{s}", on_click=_pair, args=(pick, s),
                                      width="stretch")
                        else:
                            st.button("✅ จับคู่", key=f"bm_msok_{s}", on_click=_pair, args=(pick, s), width="stretch")
                st.button("↔ นี่คือบิลเขียนมือ", key=f"bm_ks_{s}", on_click=_switch_kind, args=(s, "bill"),
                          type="tertiary")
        _grid(free_s, draw_free_slip, 4)

    _group_builder(slips, bills, all_slips, all_bills, open_slips, open_bills, slip_amt, bill_amt, read, by_id,
                   order, slip_label, bill_label)

    # ---------------- 3. confirmed ---------------- #
    st.subheader(f"③ จับคู่แล้ว ({len(pairs)})")
    if not pairs:
        st.caption("ยังไม่มี — กด ✅ ยืนยัน ในข้อ ①")
    else:
        st.caption("จับคู่ผิด: เปลี่ยนบิลโอนในช่องด้านล่างรูป (เลือกได้ทุกใบ) หรือกด ↩️ ยกเลิกคู่ "
                   "(กลับไปข้อ ② ทั้งหมด) • กลุ่มหลายใบ: กด ✏️ แก้กลุ่ม เพื่อแก้ในช่อง ➕")

    def draw_done(p):
        bs, ss = p
        lead = lead_of[ss[0]]
        group = len(bs) > 1 or len(ss) > 1
        with st.container(border=True):
            n = len(bs) + len(ss)
            cols = st.columns(2 if not group else max(4, n), gap="small")
            for col, (i, tag) in zip(cols, [(b, "เขียนมือ") for b in bs] + [(x, "บิลโอน") for x in ss]):
                with col:
                    pic(by_id[i], "dn", tag)
            b_amts, s_amts = [bill_amt.get(b) for b in bs], [slip_amt.get(x) for x in ss]
            b_total = sum(b_amts) if None not in b_amts else None
            s_total = sum(s_amts) if None not in s_amts else None
            if group and b_total is None:
                same = " • ⚠️ บิลเขียนมือบางใบยังไม่มียอด"
            else:
                same = "" if bm.same_amount(b_total, s_total) else " • ⚠️ ยอดไม่ตรงกัน"
            if group:
                head = (f"กลุ่ม: บิลเขียนมือ {len(bs)} ใบ รวม {bm.money(b_total) if b_total is not None else '?'} • "
                        f"บิลโอน {len(ss)} ใบ รวม ")
            else:
                head = "ยอดโอน "
            st.markdown(f"{head}**{bm.money(s_total) if s_total is not None else '?'}** • "
                        f"รูปที่ {nums(bs)} + {nums(ss)}{same}")
            if group:
                k1, k2 = st.columns(2, gap="small")
                k1.button("✏️ แก้กลุ่ม", key=f"bm_edit_{lead}", on_click=_edit_group, args=(lead,), width="stretch")
                k2.button("↩️ ยกเลิกกลุ่ม", key=f"bm_undo_{lead}", on_click=_undo_slip, args=(lead,),
                          width="stretch")
            else:
                s = ss[0]
                options = [s] + [x for x in all_slips if x != s]
                st.session_state[f"bm_chg_{s}"] = s
                st.selectbox("บิลโอน", options, key=f"bm_chg_{s}", on_change=_change_slip, args=(s,),
                             format_func=lambda x: slip_label(x, mine=s), label_visibility="collapsed")
                st.button("↩️ ยกเลิกคู่", key=f"bm_undo_{s}", on_click=_undo_slip, args=(s,), width="stretch")
    _grid(pairs, draw_done, 2, wide=lambda p: len(p[0]) + len(p[1]) > 2)

    # ---------------- 4. PDF ---------------- #
    st.subheader("④ Preview และดาวน์โหลด PDF")
    waiting = len(sug["pairs"]) + len(sug["choices"])
    if waiting:
        st.warning(f"ยังมี {waiting} คู่รอยืนยันในข้อ ① — PDF จะมีเฉพาะคู่ที่ยืนยันแล้ว")
    outs = []
    if orders:
        plan = _by_files(orders, slip_amt, bill_amt, pairs, by_id, order)
        outs = [{"key": o["key"], "base": o["name"], "pages": plan["pages"][o["key"]], "cover": o["data"],
                 "missing": len(plan["missing"][o["key"]])} for o in orders]
    else:
        st.caption("อยากเรียงใบเสร็จตามไฟล์ (เช่น 16-11.pdf) และได้ PDF แยกตามไฟล์: อัปไฟล์นั้นในช่อง "
                   "\"ไฟล์ลำดับ (PDF)\" ด้านบน")
    outs.append({"key": ALL, "base": "จับคู่บิล", "pages": [], "cover": None, "missing": 0})
    paired_bills = {b for bs, _ in pairs for b in bs}
    _preview(outs, slips, [b for b in bills if b not in paired_bills], pairs, by_id, order, slip_amt)


def _group_builder(slips, bills, all_slips, all_bills, open_slips, open_bills, slip_amt, bill_amt, read, by_id,
                   order, slip_label, bill_label) -> None:
    """Pair by hand any number of slips with any number of bills: several handwritten bills of one shop paid with one
    transfer, one bill paid with several transfers, or both. Every amount can be fixed here; the two totals must match."""
    st.session_state.bm_g_slips = [x for x in st.session_state.get("bm_g_slips") or [] if x in slips]
    st.session_state.bm_g_bills = [b for b in st.session_state.get("bm_g_bills") or [] if b in bills]
    busy = bool(st.session_state.bm_g_slips or st.session_state.bm_g_bills)
    with st.expander("➕ จับคู่เองแบบหลายใบ — บิลเขียนมือหลายใบ / บิลโอนหลายใบ (ยอดรวมต้องเท่ากัน)", expanded=busy):
        st.caption("ใช้เมื่อร้านเดียวมีบิลเขียนมือหลายใบแต่โอนครั้งเดียว หรือบิลเขียนมือใบเดียวแต่โอนหลายครั้ง (หรือทั้งสองอย่าง): "
                   "เลือกบิลโอนกับบิลเขียนมือให้ครบ แก้ยอดใต้รูปได้ทุกใบ แล้วกดยืนยันได้เมื่อยอดรวมสองฝั่งเท่ากัน "
                   "• ใน PDF บิลเขียนมือเรียงเป็นตารางด้านบน บิลโอนอยู่ด้านล่าง (คู่ 1 ต่อ 1 ใช้แบบเดิม)")
        g1, g2 = st.columns(2)
        gss = g1.multiselect("บิลโอน (เลือกได้หลายใบ)", all_slips, key="bm_g_slips", format_func=slip_label,
                             placeholder="เลือกบิลโอน...")
        gb = g2.multiselect("บิลเขียนมือ (เลือกได้หลายใบ)", all_bills, key="bm_g_bills", format_func=bill_label,
                            placeholder="เลือกบิลเขียนมือ...")
        if len(gss) == 1 and not gb:            # one slip: which unpaired bills add up to it?
            target = slip_amt.get(gss[0])
            cands = {b: bm.bill_candidates(bill_amt.get(b), read[b]["numbers"], below=target) for b in open_bills}
            combos = bm.find_groups(target, cands)
            if combos:
                st.caption("บิลเขียนมือที่ยังไม่มีคู่ ซึ่งยอดรวมกันเท่ากับบิลโอนนี้ (กดเพื่อเลือก แล้วตรวจรูปก่อนยืนยัน):")
                for n, combo in enumerate(combos):
                    text = " + ".join(f"รูปที่ {order[b]} ({bm.money(v)})" for b, v in combo)
                    st.button(f"ใช้ชุดนี้: {text} = {bm.money(target)}", key=f"bm_combo_{n}", on_click=_use_combo,
                              args=(combo,), type="tertiary")
        if len(gb) == 1 and not gss:            # one bill: which unpaired slips add up to it?
            b = gb[0]
            sets = bm.find_slip_sets(bm.bill_candidates(bill_amt.get(b), read[b]["numbers"]),
                                     {x: slip_amt.get(x) for x in open_slips})
            if sets:
                st.caption("บิลโอนที่ยังไม่มีคู่ ซึ่งยอดรวมกันเท่ากับบิลเขียนมือนี้ (กดเพื่อเลือก แล้วตรวจรูปก่อนยืนยัน):")
                for n, (ids, total) in enumerate(sets):
                    text = " + ".join(f"รูปที่ {order[x]} ({bm.money(slip_amt[x])})" for x in ids)
                    st.button(f"ใช้ชุดนี้: {text} = {bm.money(total)}", key=f"bm_sset_{n}", on_click=_use_slip_set,
                              args=(ids, b, total), type="tertiary")
        if not (gss or gb):
            return
        items = [(b, "เขียนมือ") for b in gb] + [(x, "บิลโอน") for x in sorted(gss, key=order.get)]

        def draw_item(it):
            i, tag = it
            pic(by_id[i], "grp", f"{tag} • รูปที่ {order[i]}")
            if tag == "เขียนมือ":
                amount_box(f"{i}-b", "ยอดบิลนี้ (บาท)", where="gin", placeholder="เช่น 500")
            else:
                amount_box(i, "ยอดโอน (บาท)", where="gin", placeholder="เช่น 500")
        _grid(items, draw_item, max(4, min(len(items), 6)))
        b_amts, s_amts = [bill_amt.get(b) for b in gb], [slip_amt.get(x) for x in gss]
        b_total = sum(a for a in b_amts if a is not None)
        s_total = sum(a for a in s_amts if a is not None)
        missing = b_amts.count(None) + s_amts.count(None)

        def total_text(amts, total):
            if None not in amts:
                return bm.money(total)
            return "?" if all(a is None for a in amts) else f"{bm.money(total)} + ?"

        line = (f"บิลเขียนมือ {len(gb)} ใบ รวม **{total_text(b_amts, b_total)}** • "
                f"บิลโอน {len(gss)} ใบ รวม **{total_text(s_amts, s_total)}**")
        ok = False
        if not gss or not gb:
            line += " • เลือกให้ครบทั้งสองฝั่ง"
        elif missing:
            line += f" • ⚠️ ยังไม่มียอด {missing} ใบ (ใส่ใต้รูปได้)"
        elif bm.same_amount(b_total, s_total):
            line += " • ✅ เท่ากัน"
            ok = True
        else:
            line += f" • ⚠️ ต่างกัน {bm.money(abs(b_total - s_total))} — แก้ยอดใต้รูปให้ตรงก่อน"
        st.markdown(line)
        k1, k2 = st.columns([3, 1])
        k1.button(f"✅ จับคู่เป็นกลุ่ม (บิลเขียนมือ {len(gb)} ใบ + บิลโอน {len(gss)} ใบ)", key="bm_g_ok", type="primary",
                  on_click=_make_group, disabled=not ok)
        k2.button("ล้างที่เลือก", key="bm_g_clear", on_click=_clear_builder, type="tertiary")


def _by_files(orders: list[dict], slip_amt: dict, bill_amt: dict, pairs: list[tuple], by_id: dict,
              order: dict) -> dict:
    """One PDF per order file, the receipts in the file's line order: what goes in which file (the user answers the
    doubtful ones). Returns bill_match.plan_by_files()."""
    choice = _state("bm_file_choice", {})
    names = _state("bm_names", {})
    units = bm.order_units(slip_amt, bill_amt, pairs)
    unit_by_id = {u["id"]: u for u in units}
    plan = bm.plan_by_files(units, [{"key": o["key"], "lines": o["lines"]} for o in orders], choice)
    title = {o["key"]: o["name"] for o in orders}
    for o in orders:
        if o["key"] not in names:
            names[o["key"]] = o["name"]

    def unit_text(uid: str) -> str:
        u = unit_by_id[uid]
        a = bm.money(u["amount"]) if u["amount"] is not None else "?"
        if u["page"][0] == "pair":
            bs, ss = u["page"][1], u["page"][2]
            what = "คู่บิล" if len(bs) == 1 and len(ss) == 1 else f"กลุ่ม {len(bs)}+{len(ss)} ใบ"
            return f"{a} • {what} (รูปที่ {' + '.join(str(order[i]) for i in bs + ss)})"
        what = "บิลโอนอย่างเดียว" if u["page"][0] == "slip" else "บิลเขียนมืออย่างเดียว"
        return f"{a} • {what} (รูปที่ {order[u['page'][1]]})"

    def draw_unit(uid: str, options: list[str], where: str) -> None:
        u = unit_by_id[uid]
        with st.container(border=True):
            if u["page"][0] == "pair":
                bs, ss = u["page"][1], u["page"][2]
                cols = st.columns(len(bs) + len(ss), gap="small")
                for col, (i, tag) in zip(cols, [(b, "เขียนมือ") for b in bs] + [(x, "บิลโอน") for x in ss]):
                    with col:
                        pic(by_id[i], where, tag)
            else:
                c1, _ = st.columns(2, gap="small")
                with c1:
                    pic(by_id[u["page"][1]], where, "บิลโอน" if u["page"][0] == "slip" else "เขียนมือ")
            st.markdown(unit_text(uid))
            key = f"bm_fc_{uid}"
            st.session_state[key] = choice.get(uid) if choice.get(uid) in options else None
            st.selectbox("อยู่ไฟล์ไหน", options, key=key, on_change=_save_choice, args=(uid,),
                         format_func=lambda k: f"📄 {names.get(k) or title[k]}" if k else "ไม่ใส่ไฟล์ไหน",
                         placeholder="⚠️ เลือกไฟล์...")

    # --- the lines of each file and what was found for them
    st.markdown("**เรียงตามไฟล์ลำดับ** — แต่ละไฟล์จะได้ PDF 1 ไฟล์ เรียงใบเสร็จตามรายการในไฟล์ (จับจากยอดเงิน)")
    for o in orders:
        rows = plan["rows"][o["key"]]
        found = sum(1 for r in rows if r["unit"] and r["name"] is not None)
        total = f" • รวม {bm.money(o['total'])}" if o["total"] is not None else ""
        with st.expander(f"📄 {o['name']} — {len(o['lines'])} รายการ{total} • มีใบเสร็จ {found}/{len(o['lines'])}"):
            if not rows:
                st.caption("ไม่มีรายการ")
            else:
                st.table(pd.DataFrame([
                    {"ลำดับ": n, "รายการ": r["name"] if r["name"] is not None else "(เลือกใส่เอง ท้ายไฟล์)",
                     "ยอด": bm.money(r["amount"]) if r["amount"] is not None else "",
                     "ใบเสร็จ": unit_text(r["unit"]) if r["unit"] else "❌ ไม่มี"}
                    for n, r in enumerate(rows, 1)]).set_index("ลำดับ"))
    miss = [f"{title[k]}: {ln['name']} {bm.money(ln['amount'])}" for k in title for ln in plan["missing"][k]]
    if len(miss) > 6:
        miss = [f"{title[k]} ขาด {len(plan['missing'][k])} รายการ" for k in title if plan["missing"][k]]
    if miss:
        st.warning("ไม่มีใบเสร็จของรายการเหล่านี้ (ไม่มีบิลโอน/บิลเขียนมือที่ยอดเท่านี้ หรือยังไม่ได้ยืนยันคู่ — "
                   "ดูรายการที่ขึ้น ❌ ในตารางด้านบน): " + " • ".join(miss))

    # --- amounts found in several files (or more receipts than lines): the user chooses
    asked = list(plan["options"])
    if asked:
        todo = len(plan["ask"])
        st.markdown(f"**ยอดซ้ำ — เลือกว่าใบเสร็จนี้อยู่ไฟล์ไหน ({len(asked)})**"
                    + (f" • ⚠️ ยังไม่ได้เลือก {todo} ใบ" if todo else " • เลือกครบแล้ว ✅"))
        _grid(asked, lambda uid: draw_unit(uid, plan["options"][uid] + [NONE], "ask"), 2)

    # --- receipts in no file (their amount is in no file); they can be put in a file by hand
    loose = [u["id"] for u in units if u["id"] in plan["unused"] and u["id"] not in plan["options"]]
    loose += [uid for uid, k in choice.items() if k and uid in unit_by_id and uid not in plan["options"]
              and uid not in loose]
    if loose:
        with st.expander(f"ใบเสร็จที่ยอดไม่ตรงกับรายการในไฟล์ไหนเลย ({len(loose)}) — จะไม่อยู่ในไฟล์ไหน "
                         "เว้นแต่เลือกใส่เอง (ใส่ไว้ท้ายไฟล์)"):
            _grid(loose, lambda uid: draw_unit(uid, [NONE] + list(title), "loose"), 2)

    return plan


# --------------------------------------------------------------------------- #
# ④ Preview: every page as it will print, editable (bill_match_preview), then the downloads
# --------------------------------------------------------------------------- #
def _extras(ups) -> list[dict]:
    """Extra pictures for the preview: an uploaded picture as it is, a PDF one picture per page.
    -> [{'id', 'name', 'data', 'kind' ('img' / 'pdf'), 'small', 'size'}], in upload order."""
    cache = _state("bm_extra_pics", {})
    out, seen = [], set()
    for u in ups or []:
        data = u.getvalue()
        h = hashlib.sha1(data).hexdigest()[:10]
        if h not in cache:
            items = []
            try:
                for n, (label, pdata, kind) in enumerate(bm.split_upload(u.name, data), 1):
                    im = bm.open_image(pdata)
                    items.append({"id": f"x-{h}-{n}", "name": label, "data": pdata, "kind": kind,
                                  "small": _jpeg(im, 760, 80), "size": im.size})
            except Exception:       # not a picture / a broken PDF
                items = []
            cache[h] = items
        if not cache[h]:
            st.warning(f"เปิดไฟล์ {u.name} ไม่ได้ (ใช้ได้เฉพาะรูป jpg / png / webp หรือ PDF)")
        for x in cache[h]:
            if x["id"] not in seen:
                seen.add(x["id"])
                out.append(x)
    return out


def _size(img: dict) -> tuple[int, int]:
    sizes = _state("bm_sizes", {})
    if img["id"] not in sizes:
        sizes[img["id"]] = bm.image_size(img["data"])
    return sizes[img["id"]]


def _doc_changed() -> None:
    """The preview sent the document after a change: keep it (by output file) for the preview and the PDF."""
    v = st.session_state.get("bm_prev_ed")
    doc = v.get("doc") if hasattr(v, "get") else getattr(v, "doc", None)
    if not isinstance(doc, dict) or not isinstance(doc.get("out"), str) or not isinstance(doc.get("pages"), list):
        return
    edits = _state("bm_edit", {})
    try:
        ver = int(doc.get("ver") or 0)
    except (TypeError, ValueError):
        return
    if ver > edits.get(doc["out"], {}).get("ver", 0):
        edits[doc["out"]] = {"ver": ver, "pages": doc["pages"]}


def _reset_doc(out: str) -> None:
    _state("bm_edit", {}).pop(out, None)
    rid = _state("bm_rid", {})
    rid[out] = rid.get(out, 0) + 1


def _save_opt(name: str, wkey: str) -> None:
    _state("bm_opts", {})[name] = st.session_state.get(wkey)


def _opt(name: str, wkey: str, default):
    """A widget value kept in a plain dict (a widget's own key is dropped while the widget is not drawn)."""
    opts = _state("bm_opts", {})
    st.session_state[wkey] = opts.get(name, default)
    return wkey


@st.fragment
def _preview(outs: list[dict], slips: list[str], lone_bills: list[str], pairs: list[tuple], by_id: dict,
             order: dict, slip_amt: dict) -> None:
    """Pick the file, check / change its pages in the editor, download. Runs as a fragment: a change in the editor
    only redraws this part of the page."""
    edits = _state("bm_edit", {})
    rid = _state("bm_rid", {})
    names = _state("bm_names", {})
    opts = _state("bm_opts", {})
    slip_set = set(slips)
    by_files = len(outs) > 1

    st.markdown("**Preview** — ทุกหน้าของ PDF เรียงลงมาตามที่จะพิมพ์ • ลากรูปเพื่อย้าย ลากมุมเพื่อย่อ/ขยาย "
                "(รูปที่จับคู่แล้วย่อขยายได้แต่ลบไม่ได้) • กด ＋ ระหว่างหน้าเพื่อแทรกหน้า • "
                "รูปหรือ PDF ที่อัปเพิ่มจะอยู่ด้านซ้าย ลากไปวางในหน้าไหนก็ได้")
    ups = st.file_uploader("เพิ่มรูปหรือ PDF สำหรับวางเอง (PDF จะแยกออกมาเป็นรูปทีละหน้า)",
                           type=["jpg", "jpeg", "png", "webp", "pdf"], accept_multiple_files=True, key="bm_extra_up")
    extras = _extras(ups)

    # which file
    labels = {o["key"]: (f"📄 {names.get(o['key']) or o['base']}" if o["key"] != ALL else
                         ("📄 รวมทุกใบในไฟล์เดียว (ไม่เรียงตามไฟล์ลำดับ)" if by_files else "📄 จับคู่บิล.pdf"))
              for o in outs}
    keys = [o["key"] for o in outs]
    cur_key = opts.get("out") if opts.get("out") in keys else keys[0]
    if by_files:
        st.session_state["bm_prev_out"] = cur_key
        st.selectbox("ไฟล์ที่ดู / แก้", keys, key="bm_prev_out", format_func=labels.get,
                     on_change=_save_opt, args=("out", "bm_prev_out"))
        cur_key = opts.get("out") if opts.get("out") in keys else keys[0]
    cur = next(o for o in outs if o["key"] == cur_key)

    # the one-file output: unpaired slips first, then the pairs (and the unpaired bills when asked)
    all_out = outs[-1]
    if lone_bills and (cur_key == ALL):
        st.checkbox(f"ใส่บิลเขียนมือที่ยังไม่มีคู่ ({len(lone_bills)} รูป) ไว้ท้ายไฟล์ด้วย",
                    key=_opt("lone", "bm_lone", False), on_change=_save_opt, args=("lone", "bm_lone"))
    all_out["pages"] = bm.page_plan(slips, pairs, lone_bills if opts.get("lone") else [])

    # pictures: the uploaded ones and the extras
    sizes = {i: _size(by_id[i]) for i in by_id}
    sizes.update({x["id"]: x["size"] for x in extras})
    images = {i: by_id[i]["data"] for i in by_id}
    images.update({x["id"]: x["data"] for x in extras})
    pdf_pages = frozenset(x["id"] for x in extras if x["kind"] == "pdf")
    known = frozenset(images)
    framed = frozenset(slip_set) | pdf_pages
    size_of = sizes.__getitem__

    def compose(o: dict) -> list[dict]:
        return bm.compose(o["pages"], (edits.get(o["key"]) or {}).get("pages"), size_of, known, framed)

    doc = compose(cur)
    in_files = {i for o in outs if o["key"] != ALL for p in o["pages"] for i in bm.page_images(p)}
    in_cur = {i for p in cur["pages"] for i in bm.page_images(p)}
    tray_main = [i for i in by_id if i not in in_files and i not in in_cur]
    tray = [{"title": "รูป / PDF ที่อัปเพิ่ม", "ids": [x["id"] for x in extras]},
            {"title": "รูปที่ยังไม่อยู่ใน PDF", "ids": tray_main}]

    ex_by_id = {x["id"]: x for x in extras}
    want = {it["img"] for p in doc for it in p["items"]} | set(tray_main) | set(ex_by_id)
    imgs = {}
    for i in want:
        if i in by_id:
            imgs[i] = {"u": _media_url(_pictures(by_id[i])[0], f"{i}-s"), "w": sizes[i][0], "h": sizes[i][1],
                       "n": f"รูปที่ {order[i]} • " + ("บิลโอน" if i in slip_set else "เขียนมือ"), "f": i in slip_set}
        elif i in ex_by_id:
            x = ex_by_id[i]
            imgs[i] = {"u": _media_url(x["small"], f"{i}-s"), "w": x["size"][0], "h": x["size"][1], "n": x["name"],
                       "f": x["kind"] == "pdf"}

    def label(page: tuple) -> str:
        if page[0] == "pair":
            bs, ss = page[1], page[2]
            what = "คู่บิล" if len(bs) == 1 and len(ss) == 1 else f"กลุ่ม {len(bs)}+{len(ss)} ใบ"
            amts = [slip_amt.get(x) for x in ss]
            total = f" • {bm.money(sum(amts))}" if None not in amts else ""
            return f"{what} • รูปที่ {' + '.join(str(order[i]) for i in bs + ss)}{total}"
        a = slip_amt.get(page[1])
        what = "บิลโอนอย่างเดียว" if page[0] == "slip" else "บิลเขียนมืออย่างเดียว"
        return f"{what} • รูปที่ {order[page[1]]}" + (f" • {bm.money(a)}" if a is not None else "")

    def item(it: dict) -> dict:
        return {k: (round(it[k], 2) if k in "xywh" else it[k]) for k in ("img", "x", "y", "w", "h", "fixed", "frame")}

    pages = [{"key": p["key"], "auto": p["auto"], "label": label(p["page"]) if p["auto"] else "",
              "items": [item(it) for it in p["items"]],
              "dflt": [item(it) for it in p["default"]] if p["auto"] else None} for p in doc]
    sig = hashlib.sha1(json.dumps([cur_key, [p["key"] for p in doc if p["auto"]], tray, sorted(imgs),
                                   rid.get(cur_key, 0)], ensure_ascii=False).encode()).hexdigest()[:16]
    data = {"out": cur_key, "sig": sig, "ver": (edits.get(cur_key) or {}).get("ver", 0), "pw": bm.PAGE_W,
            "ph": bm.PAGE_H, "pages": pages, "imgs": imgs, "tray": tray}
    if cur_key != ALL and opts.get("cover"):
        st.caption("📎 หน้าของไฟล์ลำดับ (ใบรับรองฯ) จะอยู่หน้าแรกของไฟล์นี้ด้วย (ไม่แสดงใน Preview)")
    bmp.editor(data, key="bm_prev_ed", on_change=_doc_changed)
    c1, c2 = st.columns([3, 1], vertical_alignment="center")
    if cur_key in edits:
        manual = sum(1 for p in doc if not p["auto"])
        c1.caption(f"✏️ ไฟล์นี้แก้ใน Preview แล้ว ({len(doc)} หน้า"
                   + (f" รวมหน้าที่เพิ่มเอง {manual} หน้า" if manual else "") + ") — ดาวน์โหลดจะได้ตามที่เห็น")
        c2.button("↺ ล้างที่แก้ในไฟล์นี้", key="bm_prev_reset", on_click=_reset_doc, args=(cur_key,),
                  type="tertiary", help="กลับไปเป็นหน้าแบบอัตโนมัติทั้งไฟล์ (หน้าที่เพิ่มเองจะหายไป)")
    else:
        c1.caption(f"{len(doc)} หน้า (A4 แนวตั้ง) • ยังไม่ได้แก้")

    # ---- downloads (every file uses what was set in the preview)
    def make_pdf(o: dict, cover: bool):
        def make():
            body = bm.render_pdf([p["items"] for p in compose(o)], images, sharp=pdf_pages)
            return bm.with_cover(o["cover"], body) if cover and o["cover"] else body
        return make

    if not by_files:
        st.download_button("📥 ดาวน์โหลด PDF", data=make_pdf(all_out, False), file_name="จับคู่บิล.pdf",
                           mime="application/pdf", type="primary", on_click="ignore", key="bm_dl_all",
                           disabled=not doc)
        return
    st.markdown("**ดาวน์โหลด** — แก้ชื่อไฟล์ได้ในช่องชื่อ • ทุกไฟล์ได้ตามที่จัดใน Preview")
    cover = st.checkbox("ใส่หน้าของไฟล์ลำดับ (ใบรับรองฯ ที่อัปโหลด) ไว้หน้าแรกของแต่ละไฟล์",
                        key=_opt("cover", "bm_cover", False), on_change=_save_opt, args=("cover", "bm_cover"))
    files = [o for o in outs if o["key"] != ALL]
    made = []
    for o in files:
        if o["key"] not in names:
            names[o["key"]] = o["base"]
        n_pages = len(compose(o))
        c1, c2, c3 = st.columns([3, 2, 2], vertical_alignment="bottom")
        nk = f"bm_nm_{o['key']}"
        st.session_state[nk] = names[o["key"]]
        c1.text_input(f"ชื่อไฟล์ (จาก {o['base']}.pdf)", key=nk, on_change=_save_name, args=(o["key"],))
        fname = _file_name(names[o["key"]], o["base"])
        c2.caption(f"{n_pages} หน้า" + (" • แก้แล้ว" if o["key"] in edits else "")
                   + (f" • ขาด {o['missing']} รายการ" if o["missing"] else ""))
        make = make_pdf(o, cover)
        c3.download_button(f"📥 {fname}", data=make, file_name=fname, mime="application/pdf", type="primary",
                           on_click="ignore", key=f"bm_dl_{o['key']}", disabled=not n_pages, width="stretch")
        if n_pages:
            made.append((fname, make))
    if len(made) > 1:
        def make_zip(made=made):
            buf, used = io.BytesIO(), set()
            with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
                for fname, make in made:
                    n, stem = 1, fname[:-4]
                    while fname in used:
                        n += 1
                        fname = f"{stem} ({n}).pdf"
                    used.add(fname)
                    z.writestr(fname, make())
            return buf.getvalue()
        st.download_button(f"📦 ดาวน์โหลดทั้ง {len(made)} ไฟล์ (.zip)", data=make_zip, file_name="จับคู่บิล.zip",
                           mime="application/zip", on_click="ignore", key="bm_dl_zip")
    n_all = len(compose(all_out))
    st.download_button(f"📥 รวมทุกใบในไฟล์เดียว ({n_all} หน้า)", data=make_pdf(all_out, False),
                       file_name="จับคู่บิล.pdf", mime="application/pdf", on_click="ignore", key="bm_dl_all",
                       disabled=not n_all)
