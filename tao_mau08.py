"""Đọc input.xlsx (sheet settings + data) -> mỗi dòng data = 1 file PDF Mẫu số 08 (1 vụ = 1 trang A4 ngang).

Tên file: yyyy.mm.dd.stt-so-tiep-nhan.pdf  (yyyy.mm.dd = ngày nhận tin, stt = 01, 02... theo thứ tự dòng trong ngày)
Dòng nào cột `created` = x (đã tạo rồi) thì bỏ qua; stt vẫn đếm cả dòng đó nên các file mới nối tiếp số cũ.

Ca trực tự tính từ ngày/giờ nhận tin và `shift_start_time` ở sheet settings (mặc định 07:00 -> 07:00 hôm sau).
Ngoài ra tạo thêm (nếu chưa có) bìa sổ `00-bia-so-08-nam-YYYY.pdf` và trang ghi chú `99-ghi-chu-so-08.pdf`.
"""
import re, shutil, subprocess, sys, tempfile
from datetime import date, datetime, time, timedelta
from pathlib import Path

from docx import Document
from docx.enum.section import WD_ORIENT
from docx.shared import Cm
from openpyxl import load_workbook

from incident_page import build_cover_page, build_incident_page, build_notes_page
from docx_utils import append_block, fill_placeholders, glue_last_words, highlight_unfilled_placeholders

HERE = Path(__file__).resolve().parent
INPUT = HERE / "input.xlsx"
OUTPUT = HERE / "ket_qua"

DEFAULT_SHIFT_START = time(7, 0)
REPORT_YEAR_START = (12, 15)      # năm báo cáo Y chạy từ 15/12/(Y-1) đến 14/12/Y


def text(v, col=""):
    if v is None:
        return ""
    if isinstance(v, (datetime, date)) and not isinstance(v, time):
        return f"{v:%H:%M}" if col.endswith("_time") else f"{v:%d/%m/%Y}"
    if isinstance(v, time):
        return f"{v:%H:%M}"
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def rows(ws):
    it = ws.iter_rows(values_only=True)
    head = [str(h).strip() if h else "" for h in next(it)]
    for n, cells in enumerate(it, start=2):
        r = {h: text(v, h) for h, v in zip(head, cells) if h}
        if any(r.values()):
            r["_row"] = n
            yield r


def split(values, prefix):
    """<prefix>_date (dd/mm/yyyy) + <prefix>_time (hh:mm) -> _day _month _year _hour _minute."""
    d, t = values.get(f"{prefix}_date", ""), values.get(f"{prefix}_time", "")
    if d:
        day, month, year = (int(x) for x in re.split(r"[/.-]", d))
        values.update({f"{prefix}_day": f"{day:02d}", f"{prefix}_month": f"{month:02d}", f"{prefix}_year": str(year)})
    if t:
        h, m = (re.split(r"[:hH.]", t) + ["0"])[:2]
        values.update({f"{prefix}_hour": f"{int(h):02d}", f"{prefix}_minute": f"{int(m or 0):02d}"})


def moment(values, prefix):
    """Các trường _day _month _year _hour _minute -> datetime (None nếu thiếu/sai)."""
    try:
        return datetime(*(int(values[f"{prefix}_{k}"]) for k in ("year", "month", "day", "hour", "minute")))
    except (KeyError, ValueError):
        return None


def put_moment(values, prefix, dt):
    values.update({f"{prefix}_day": f"{dt.day:02d}", f"{prefix}_month": f"{dt.month:02d}", f"{prefix}_year": str(dt.year),
                   f"{prefix}_hour": f"{dt.hour:02d}", f"{prefix}_minute": f"{dt.minute:02d}"})


def shift_start_time(settings):
    t = settings.get("shift_start_time", "")
    if not t:
        return DEFAULT_SHIFT_START
    try:
        h, m = (re.split(r"[:hH.]", t) + ["0"])[:2]
        return time(int(h), int(m or 0))
    except ValueError:
        print(f"⚠️  settings: shift_start_time '{t}' sai định dạng -> dùng 07:00")
        return DEFAULT_SHIFT_START


def fill_shift(values, start_time):
    """Ca trực chứa thời điểm nhận tin: bắt đầu start_time, kéo dài 24 giờ."""
    got = moment(values, "received")
    if not got:
        return False
    start = datetime.combine(got.date(), start_time)
    if got < start:
        start -= timedelta(days=1)
    put_moment(values, "shift_start", start)
    put_moment(values, "shift_end", start + timedelta(days=1))
    return True


def reporting_year(d):
    return d.year + 1 if (d.month, d.day) >= REPORT_YEAR_START else d.year


def upper_title(title: str) -> str:
    """'Đội trưởng' -> ĐỘI TRƯỞNG (viết hoa)."""
    return " ".join(title.split()).upper()


def to_pdf(docx_path: Path, out_dir: Path):
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if soffice:
        subprocess.run([soffice, "--headless", "--convert-to", "pdf", "--outdir", str(out_dir), str(docx_path)],
                       capture_output=True, timeout=180)
    else:
        from docx2pdf import convert          # cần Microsoft Word: pip install docx2pdf
        convert(str(docx_path), str(out_dir / (docx_path.stem + ".pdf")))


def new_document():
    doc = Document()
    s = doc.sections[0]
    s.orientation = WD_ORIENT.LANDSCAPE
    s.page_width, s.page_height = Cm(29.7), Cm(21)
    s.left_margin, s.right_margin = Cm(2), Cm(1)      # lề trái rộng hơn 1 cm để đóng sổ
    s.top_margin = s.bottom_margin = Cm(1)
    return doc


def render(builder, v, name, out_dir, tmp):
    """Dựng 1 trang -> điền {tên} -> PDF. Trả về danh sách {tên} còn thiếu."""
    doc = new_document()
    els = append_block(doc, lambda d: builder(d, v))
    miss = fill_placeholders(doc, els, v)
    glue_last_words(doc, els)
    highlight_unfilled_placeholders(doc)        # ô trống -> {tên} tô đỏ
    docx_path = Path(tmp) / f"{name}.docx"
    doc.save(docx_path)
    to_pdf(docx_path, out_dir)
    return miss


def main():
    wb = load_workbook(INPUT, data_only=True)
    settings = {r["field"]: r["value"] for r in rows(wb["settings"]) if r.get("field") and r.get("value")}
    start_time = shift_start_time(settings)
    OUTPUT.mkdir(exist_ok=True)
    count, skipped, seq, years = 0, 0, {}, []
    with tempfile.TemporaryDirectory() as tmp:
        for r in rows(wb["data"]):
            v = {**settings, **{k: x for k, x in r.items() if x != ""}}
            try:
                split(v, "received")
            except ValueError:
                print(f"⚠️  Dòng {r['_row']}: ngày/giờ 'received' sai định dạng")

            # stt đếm cho MỌI dòng (kể cả dòng đã tạo) để số thứ tự các dòng mới nối tiếp, không trùng tên file cũ
            y, m, d = v.get("received_year"), v.get("received_month"), v.get("received_day")
            stt = ""
            if y:
                day_key = (y, m, d)
                seq[day_key] = seq.get(day_key, 0) + 1                 # stt: 01, 02... theo thứ tự dòng trong ngày
                stt = f"{seq[day_key]:02d}"
                years.append(reporting_year(date(int(y), int(m), int(d))))

            if r.get("created", "").strip().lower() == "x":             # đã tạo rồi -> bỏ qua
                skipped += 1
                print(f"⏭️  Dòng {r['_row']}: created = x -> bỏ qua")
                continue

            if not fill_shift(v, start_time):
                print(f"⚠️  Dòng {r['_row']}: thiếu ngày/giờ nhận tin -> không tính được ca trực")
            if v.get("duty_commander_title"):
                v["duty_commander_title"] = upper_title(v["duty_commander_title"])

            if y:
                name = f"{y}.{m}.{d}.{stt}-so-tiep-nhan"
            else:
                name = f"dong-{r['_row']}-so-tiep-nhan"
                print(f"⚠️  Dòng {r['_row']}: thiếu ngày nhận tin (received_date) -> đặt tên {name}")
            miss = render(build_incident_page, v, name, OUTPUT, tmp)
            print(f"✅ {name}.pdf" + (f"   ⚠️ thiếu: {', '.join(miss)}" if miss else ""))
            count += 1

        # bìa sổ + ghi chú: chỉ tạo khi chưa có (không ghi đè bản đã chỉnh)
        log_year = settings.get("log_year") or (str(max(years)) if years else "")
        base = {**settings, **({"log_year": log_year} if log_year else {})}
        cover = f"00-bia-so-08-nam-{log_year}" if log_year else "00-bia-so-08"
        for name, builder in ((cover, build_cover_page), ("99-ghi-chu-so-08", build_notes_page)):
            if not (OUTPUT / f"{name}.pdf").exists():
                miss = render(builder, base, name, OUTPUT, tmp)
                print(f"✅ {name}.pdf" + (f"   ⚠️ thiếu: {', '.join(miss)}" if miss else ""))
    if not count and not skipped:
        sys.exit("Sheet 'data' chưa có dòng nào.")
    print(f"Xong: tạo {count} file, bỏ qua {skipped} dòng đã tạo (created = x).")


if __name__ == "__main__":
    main()
