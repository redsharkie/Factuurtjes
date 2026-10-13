import argparse
import json
import os
import re
import zlib
from typing import Dict, List
import pprint
import io
from reportlab.pdfgen import canvas
from pdfrw import PageMerge
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont

import pandas as pd
from pdfrw import PdfReader, PdfWriter, PdfDict, PdfObject, PdfName

ANNOT_KEY = PdfName('Annots')
ANNOT_FIELD_KEY = PdfName('T')
ANNOT_VAL_KEY = PdfName('V')
SUBTYPE_KEY = PdfName('Subtype')
WIDGET_SUBTYPE = PdfName('Widget')

# match the template's labels ("Seizoen:", "Factuurnummer:"): Calibri regular 12pt
# (fallback only; the field's own DA font size from the template takes precedence)
DEFAULT_FONT_SIZE = 12
CALIBRI_PATH = os.path.join(os.environ.get('WINDIR', r'C:\Windows'), 'Fonts', 'calibri.ttf')


def _register_field_font() -> str:
    """Register Calibri with reportlab; fall back to Helvetica if it is not available."""
    try:
        pdfmetrics.registerFont(TTFont('Calibri', CALIBRI_PATH))
        return 'Calibri'
    except Exception:
        print(f"Warning: could not load Calibri from {CALIBRI_PATH}, falling back to Helvetica.")
        return 'Helvetica'


FIELD_FONT = _register_field_font()

# baseline (y) of the template label next to a field, so the value sits on the same line as the label
LABEL_BASELINES = {
    "Factuurdatum": 718.97,  # "Factuurdatum:" label (Calibri 10pt)
    "Seizoen": 631.55,  # "Seizoen:" label
    "Factuur nummer": 613.75,  # "Factuurnummer:" label
    "BTW": 266.88,  # "BTW 0%" label; the BTW field rect sits lower than its table row
}

# footnote marker after an amount; it hangs past the right edge so the amounts stay aligned
FOOTNOTE_SUFFIX = " *"
# the template prints "€ 0,00 *" as static, left-aligned text in the BTW cell; we remove it and draw it ourselves
BTW_FIELD = "BTW"
BTW_DEFAULT_TEXT = "€ 0,00" + FOOTNOTE_SUFFIX


def _clean_pdf_name(raw):
    s = str(raw)
    # remove surrounding parentheses if present
    if s.startswith('(') and s.endswith(')'):
        s = s[1:-1]
    return s


def list_pdf_fields(template_path: str) -> List[str]:
    pdf = PdfReader(template_path)
    fields = []
    for page in pdf.pages:
        annotations = page.get(ANNOT_KEY)
        if annotations:
            for annot in annotations:
                if annot.get(SUBTYPE_KEY) == WIDGET_SUBTYPE:
                    name_obj = annot.get(ANNOT_FIELD_KEY)
                    if name_obj:
                        fields.append(_clean_pdf_name(name_obj))
    # unique, preserve order
    seen = set()
    out = []
    for f in fields:
        if f not in seen:
            seen.add(f)
            out.append(f)
    return out


def _escape_pdf_string(s: str) -> str:
    # escape backslash and parentheses for PDF string literal
    return s.replace('\\', '\\\\').replace('(', '\\(').replace(')', '\\)')


def _template_font_size(annot):
    """Return the font size from the field's default appearance (DA) in the template, or None."""
    da = annot.get(PdfName('DA'))
    if da is None:
        parent = annot.get(PdfName('Parent'))
        da = parent.get(PdfName('DA')) if parent else None
    m = re.search(r'/\S+\s+([\d.]+)\s+Tf', str(da or ''))
    if m and float(m.group(1)) > 0:
        return float(m.group(1))
    return None


def _remove_static_text_in_rect(page, rect) -> None:
    """Remove template text blocks (BT..ET) positioned with a single absolute Td inside rect."""
    minx, miny, maxx, maxy = rect
    contents = page.Contents
    streams = contents if isinstance(contents, list) else [contents]

    def drop_if_inside(m):
        block = m.group(0)
        tds = re.findall(r'(-?[\d.]+)\s+(-?[\d.]+)\s+Td\b', block)
        if len(tds) != 1 or re.search(r'\b(Tm|TD|T\*)\b', block):
            return block
        x, y = float(tds[0][0]), float(tds[0][1])
        return '' if minx <= x <= maxx and miny <= y <= maxy else block

    for s in streams:
        raw = s.stream.encode('latin-1')
        if s.Filter is not None:
            if str(s.Filter) not in ('/FlateDecode', "['/FlateDecode']"):
                continue  # unsupported filter, leave untouched
            raw = zlib.decompress(raw)
        data = raw.decode('latin-1')
        new_data = re.sub(r'\bBT\b.*?\bET\b', drop_if_inside, data, flags=re.S)
        if new_data != data:
            s.Filter = None
            s.DecodeParms = None
            s.stream = new_data


def fill_pdf(template_path: str, data: Dict[str, str], out_path: str, override_font_size: int = None) -> None:
    """Fill fields and flatten so resulting PDF is not editable and values are visible.
    If override_font_size is provided, that font size (points) will be used for all field text.
    """
    pdf = PdfReader(template_path)

    # Ask viewers to regenerate appearances as fallback
    try:
        if getattr(pdf.Root, "AcroForm", None):
            # set DA to include a sensible font size when override provided
            if override_font_size:
                pdf.Root.AcroForm.update(PdfDict(NeedAppearances=PdfObject("true"),
                                                 DA=PdfObject(f"/Helv {override_font_size} Tf 0 g")))
            else:
                pdf.Root.AcroForm.update(PdfDict(NeedAppearances=PdfObject("true")))
            # ensure a default appearance exists (helps some viewers)
            if not getattr(pdf.Root.AcroForm, "DA", None) and not override_font_size:
                pdf.Root.AcroForm.update(PdfDict(DA=PdfObject("/Helv 0 Tf 0 g")))
        else:
            if override_font_size:
                pdf.Root.AcroForm = PdfDict(NeedAppearances=PdfObject("true"),
                                            DA=PdfObject(f"/Helv {override_font_size} Tf 0 g"))
            else:
                pdf.Root.AcroForm = PdfDict(NeedAppearances=PdfObject("true"), DA=PdfObject("/Helv 0 Tf 0 g"))
    except Exception:
        if override_font_size:
            pdf.Root.AcroForm = PdfDict(NeedAppearances=PdfObject("true"),
                                        DA=PdfObject(f"/Helv {override_font_size} Tf 0 g"))
        else:
            pdf.Root.AcroForm = PdfDict(NeedAppearances=PdfObject("true"), DA=PdfObject("/Helv 0 Tf 0 g"))

    # collect text drawing instructions per page: page_index -> [(x,y,text,size), ...]
    texts_by_page = {}

    for pindex, page in enumerate(pdf.pages):
        annotations = page.get(ANNOT_KEY)
        if not annotations:
            continue
        for annot in annotations:
            if annot.get(SUBTYPE_KEY) != WIDGET_SUBTYPE:
                continue
            name_obj = annot.get(ANNOT_FIELD_KEY)
            if not name_obj:
                continue
            field_name = _clean_pdf_name(name_obj)
            if field_name in data and pd.notna(data[field_name]):
                raw_value = str(data[field_name]).strip()
                # remove surrounding brackets etc.
                cleaned = re.sub(r'^[\[\(\{]+|[\]\)\}]+$', '', raw_value).strip()

                # font size as defined for this field in the template (read before DA is overwritten below)
                template_font_size = _template_font_size(annot)

                # If the PDF field name contains 'bedrag' or 'subtotaal', format as euro: "€ <value>,00"
                display_text = cleaned
                if field_name == BTW_FIELD:
                    # replace the template's static, misaligned BTW text with our own right-aligned text
                    try:
                        _remove_static_text_in_rect(page, [float(v) for v in annot.get(PdfName('Rect'))])
                    except Exception:
                        pass
                    numtext = re.sub(r'[^\d\-,.]', '', cleaned).replace(',', '.')
                    try:
                        val = float(numtext) if numtext else 0.0
                    except Exception:
                        val = 0.0
                    if abs(val) < 0.0001:
                        display_text = BTW_DEFAULT_TEXT
                    else:
                        display_text = f"€ {int(round(val))},00"
                elif any(k in field_name.lower() for k in ("bedrag", "subtotaal")):
                    # strip non-numeric except comma/dot and minus
                    numtext = re.sub(r'[^\d\-,.]', '', cleaned)
                    # normalize comma decimal to dot for parsing
                    numtext_norm = numtext.replace(',', '.') if numtext else ""
                    try:
                        val = float(numtext_norm) if numtext_norm != "" else 0.0
                    except Exception:
                        val = 0.0
                    # skip zero amounts entirely (do not set field or draw)
                    if abs(val) < 0.0001:
                        continue
                    # use integer euros, round if necessary
                    euros = int(round(val))
                    display_text = f"€ {euros},00"

                escaped = _escape_pdf_string(display_text)

                # set the field value (so it's present in PDF structure)
                annot.update(PdfDict(V=PdfObject(f'({escaped})')))

                # remove appearance stream so viewers will regenerate (or we will draw)
                try:
                    if PdfName('AP') in annot:
                        del annot[PdfName('AP')]
                except Exception:
                    # best-effort: ignore if unable to delete
                    pass

                # ensure default appearance on the widget (helps some viewers)
                try:
                    if override_font_size:
                        annot.update(PdfDict(DA=PdfObject(f"/Helv {override_font_size} Tf 0 g")))
                    else:
                        annot.update(PdfDict(DA=PdfObject("/Helv 0 g")))
                except Exception:
                    pass

                # compute rect and drawing position and font size (use override if provided)
                try:
                    rect = annot.get(PdfName('Rect'))
                    coords = [float(v) for v in rect]
                    x1, y1, x2, y2 = coords
                    minx, miny, maxx, maxy = min(x1, x2), min(y1, y2), max(x1, x2), max(y1, y2)
                    width = maxx - minx
                    height = maxy - miny
                    computed_font = max(6, min(14, int(height * 1.2)))
                except Exception:
                    minx, miny, width, height, computed_font = 10, 10, 100, 12, 10

                # choose font size: CLI override, else the template's own size, else default (never larger than the field)
                if override_font_size is not None:
                    font_size = override_font_size
                elif template_font_size is not None:
                    font_size = template_font_size
                else:
                    font_size = min(DEFAULT_FONT_SIZE, computed_font)

                # Determine font metrics to vertically center the text
                font_name = FIELD_FONT
                try:
                    ascent = pdfmetrics.getAscent(font_name) / 1000.0 * font_size
                    descent = pdfmetrics.getDescent(font_name) / 1000.0 * font_size
                except Exception:
                    ascent = font_size * 0.8
                    descent = -font_size * 0.2
                text_height = ascent - descent

                # horizontal padding and compute text width
                pad_x = 0
                # a trailing footnote marker is not counted, so it hangs past the aligned edge
                aligned_text = display_text[:-len(FOOTNOTE_SUFFIX)] if display_text.endswith(FOOTNOTE_SUFFIX) else display_text
                text_width = pdfmetrics.stringWidth(aligned_text, font_name, font_size)

                # decide justification (Q): 0=left,1=center,2=right
                q = None
                try:
                    if PdfName('Q') in annot:
                        q = int(annot[PdfName('Q')])
                    else:
                        parent = annot.get(PdfName('Parent'))
                        if parent and PdfName('Q') in parent:
                            q = int(parent[PdfName('Q')])
                except Exception:
                    q = None

                if q == 1:
                    x = minx + max(0, (width - text_width) / 2)
                elif q == 2:
                    x = maxx - text_width - pad_x
                else:
                    x = minx + pad_x

                # compute baseline y so text is vertically centered inside the rect
                y = miny + (height - text_height) / 2 #+ ascent
                # put the value on the label's baseline where the template has one
                y = LABEL_BASELINES.get(field_name, y)

                # use the formatted/display text for drawing
                texts_by_page.setdefault(pindex, []).append((x, y, display_text, font_size))

    # remove widget annotations from pages (makes PDF non-editable)
    for page in pdf.pages:
        if ANNOT_KEY in page:
            try:
                del page[ANNOT_KEY]
            except Exception:
                # ignore deletion errors
                pass

    # remove AcroForm so viewers don't treat this as a form anymore
    if getattr(pdf.Root, "AcroForm", None):
        try:
            del pdf.Root.AcroForm
        except Exception:
            pdf.Root.AcroForm = None

    # write intermediate PDF without annotations
    PdfWriter().write(out_path, pdf)

    # overlay the collected texts using reportlab so values are visible (flatten)
    if texts_by_page:
        pdf_out = PdfReader(out_path)
        for pindex, texts in texts_by_page.items():
            if pindex >= len(pdf_out.pages):
                continue
            page = pdf_out.pages[pindex]
            # page size from MediaBox
            try:
                mb = page.MediaBox
                pw = float(mb[2]) - float(mb[0])
                ph = float(mb[3]) - float(mb[1])
            except Exception:
                pw, ph = 595.276, 841.89  # fallback A4

            packet = io.BytesIO()
            c = canvas.Canvas(packet, pagesize=(pw, ph))
            c.setFillColorRGB(0, 0, 0)
            for x, y, text, size in texts:
                c.setFont(FIELD_FONT, size)
                try:
                    c.drawString(x, y, text)
                except Exception:
                    c.drawString(x, y, text.encode('latin-1', errors='replace').decode('latin-1'))
            c.save()
            packet.seek(0)

            overlay_pdf = PdfReader(packet)
            overlay_page = overlay_pdf.pages[0]
            merger = PageMerge(page)
            merger.add(overlay_page).render()

            # ensure annotations are gone on merged page
            if ANNOT_KEY in page:
                try:
                    del page[ANNOT_KEY]
                except Exception:
                    pass

        # overwrite with flattened result
        PdfWriter().write(out_path, pdf_out)


def prepare_mapping(auto_columns: List[str], pdf_fields: List[str]) -> Dict[str, str]:
    # create mapping pdf_field <- excel_column by exact match
    mapping = {}
    excel_set = set(auto_columns)
    for f in pdf_fields:
        if f in excel_set:
            mapping[f] = f
    return mapping


def sanitize_filename(s: str) -> str:
    s = re.sub(r'[<>:"/\\|?*]', '_', s)
    s = s.strip()
    if not s:
        s = "output"
    return s


def dump_field_info(template_path: str, field_name: str) -> None:
    """Print detailed annotation info for all annotations matching field_name."""
    pdf = PdfReader(template_path)
    found = False
    for pindex, page in enumerate(pdf.pages):
        annotations = page.get(ANNOT_KEY)
        if not annotations:
            continue
        for annot in annotations:
            if annot.get(SUBTYPE_KEY) != WIDGET_SUBTYPE:
                continue
            name_obj = annot.get(ANNOT_FIELD_KEY)
            if not name_obj:
                continue
            fname = _clean_pdf_name(name_obj)
            if fname == field_name:
                found = True
                print(f"--- Page {pindex} annotation for field '{field_name}' ---")
                # Print top-level keys and common entries
                keys_to_show = ['/T', '/V', '/FT', '/AP', '/DA', '/Rect', '/F', '/Ff', '/TU', '/TM']
                for k in keys_to_show:
                    val = annot.get(k)
                    if val is not None:
                        print(f"{k}: {val!r}")
                # full annot dict (pretty)
                try:
                    # Convert keys to strings for nicer output
                    d = {str(k): str(v) for k, v in annot.items()}
                    pprint.pprint(d, compact=True, width=120)
                except Exception:
                    print(repr(annot))
    if not found:
        print(f"No annotation found for field '{field_name}' in template {template_path}")


def main():
    parser = argparse.ArgumentParser(
        description="Fill a fillable PDF from Excel rows (one output PDF per row)."
    )
    parser.add_argument("--template", "-t", required=True, help="Path to fillable PDF template")
    parser.add_argument("--excel", "-x", required=True, help="Path to Excel file (.xlsx)")
    parser.add_argument("--sheet", "-s", default=0, help="Sheet name or index (default 0)")
    parser.add_argument("--outdir", "-o", default="output_pdfs", help="Directory to write PDFs")
    parser.add_argument("--mapping", "-m", help="Optional JSON file mapping ExcelColumn->PdfFieldName")
    parser.add_argument("--list", action="store_true", help="List form fields in the template and exit")
    parser.add_argument("--name-column", help="Excel column to use for output filename (optional)")
    parser.add_argument("--debug-field", help="Print annotation info for this PDF field and exit")
    parser.add_argument("--font-size", "-f", type=int, help="Override font size (points) for field text")

    args = parser.parse_args()

    template = args.template
    excel = args.excel

    if args.debug_field:
        dump_field_info(template, args.debug_field)
        return

    outdir = args.outdir
    os.makedirs(outdir, exist_ok=True)

    pdf_fields = list_pdf_fields(template)
    if args.list:
        print("PDF form fields:")
        for f in pdf_fields:
            print(f)
        return

    # read excel
    df = pd.read_excel(excel, sheet_name=args.sheet, engine="openpyxl", dtype=str).fillna('')
    print(f"Read {len(df)} rows from Excel.")
    print(f"PDF form fields: {pdf_fields}")
    # build mapping
    if args.mapping:
        with open(args.mapping, "r", encoding="utf-8") as fh:
            mapping_json = json.load(fh)
        # mapping_json expected: { "ExcelColumn": "PdfFieldName", ... }
        # invert to PdfFieldName -> ExcelColumn for usage below
        mapping = {v: k for k, v in mapping_json.items()}
    else:
        # try auto-map by exact column name == pdf field name
        print("No mapping file provided, attempting auto-mapping by exact column names...")
        mapping = prepare_mapping(list(df.columns), pdf_fields)

    if not mapping:
        print("No mapping found. Provide a mapping JSON or ensure Excel column names match PDF field names.")
        print("Use --list to inspect PDF field names.")
        return

    # iterate rows and create PDFs
    for idx, row in df.iterrows():
        # build data dict by pdf_field -> value
        data = {}
        for pdf_field, excel_col in mapping.items():
            if excel_col in df.columns:
                print(f"Mapping PDF field '{pdf_field}' to Excel column '{excel_col}' with value '{row[excel_col]}'")
                data[pdf_field] = row[excel_col]
            else:
                print(f"Warning: Excel column '{excel_col}' not found for PDF field '{pdf_field}'. Leaving blank.")
                data[pdf_field] = ''

        # determine filename: concatenate Factuurnummer + Geaddresseerde
        fact_col = "Factuur nummer"
        addr_col = "Geadresseerde"
        try:
            fact_val = str(row.get(fact_col, '')).strip()
        except Exception:
            fact_val = str(row[fact_col]) if fact_col in row.index else ""
        try:
            addr_val = str(row.get(addr_col, '')).strip()
        except Exception:
            addr_val = str(row[addr_col]) if addr_col in row.index else ""

        if fact_val or addr_val:
            # join with underscore, avoid duplicate underscores/spaces
            if fact_val and addr_val:
                base = f"{fact_val}_{addr_val}"
            else:
                base = fact_val or addr_val
        else:
            # fallback to index-based name
            base = f"invoice_{idx+1}"

        base = sanitize_filename(base)
        out_path = os.path.join(outdir, f"{base}.pdf")
        # pass override font size from CLI
        fill_pdf(template, data, out_path, override_font_size=args.font_size)
        print(f"Wrote {out_path}")


main()
