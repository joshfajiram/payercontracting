#!/usr/bin/env python3
"""Generate a payer contracting/negotiation letter (.docx) for a practice.

Reads the practice's "Payer CPT Report for Recontracting" workbook (the raw
claim activity plus quality data), computes payer-specific reimbursement and
volume statistics, and merges them into the standard negotiation letter
template. The letter text follows the approved sample letter almost verbatim;
practice- and payer-specific values come from the workbook and a small JSON
config file.

No third-party packages are required — .xlsx and .docx are both ZIP+XML and
are handled with the Python standard library, so this runs anywhere Python 3.8+
is installed.

Usage:
    python3 generate_letter.py \
        --excel "Palmetto_Family_Medicine__Payer_CPT_Report.xlsx" \
        --payer "BCBS SC" \
        --config configs/palmetto_family_medicine.json \
        --out output/palmetto_bcbs_sc_letter.docx

Any config value left null renders as a yellow-highlighted [PLACEHOLDER] in
the letter so the practice can fill it in before sending.
"""

import argparse
import datetime
import json
import re
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import defaultdict

MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

# ---------------------------------------------------------------------------
# XLSX reading (stdlib only)
# ---------------------------------------------------------------------------

def _colnum(ref):
    letters = re.match(r"[A-Z]+", ref).group()
    n = 0
    for ch in letters:
        n = n * 26 + ord(ch) - 64
    return n


def read_workbook(path):
    """Return {sheet_name: [ {colnum: value, ...}, ... ]} for all sheets."""
    z = zipfile.ZipFile(path)
    shared = []
    if "xl/sharedStrings.xml" in z.namelist():
        sst = ET.fromstring(z.read("xl/sharedStrings.xml"))
        for si in sst.findall(f"{{{MAIN_NS}}}si"):
            shared.append("".join(t.text or "" for t in si.iter(f"{{{MAIN_NS}}}t")))
    rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
    rmap = {r.get("Id"): r.get("Target") for r in rels}
    wb = ET.fromstring(z.read("xl/workbook.xml"))
    sheets = {}
    for s in wb.find(f"{{{MAIN_NS}}}sheets"):
        name = s.get("name")
        target = rmap[s.get(f"{{{REL_NS}}}id")]
        path_in_zip = target if target.startswith("xl/") else "xl/" + target
        sheet_xml = ET.fromstring(z.read(path_in_zip))
        rows = []
        for row in sheet_xml.find(f"{{{MAIN_NS}}}sheetData").findall(f"{{{MAIN_NS}}}row"):
            vals = {}
            for c in row.findall(f"{{{MAIN_NS}}}c"):
                v = c.find(f"{{{MAIN_NS}}}v")
                if v is None:
                    continue
                if c.get("t") == "s":
                    vals[_colnum(c.get("r"))] = shared[int(v.text)]
                else:
                    vals[_colnum(c.get("r"))] = v.text
            rows.append(vals)
        sheets[name] = rows
    return sheets


def find_sheet(sheets, needle):
    for name in sheets:
        if needle.lower() in name.lower():
            return name
    raise SystemExit(f"ERROR: no sheet matching '{needle}'. Sheets: {list(sheets)}")


# ---------------------------------------------------------------------------
# Data extraction
# ---------------------------------------------------------------------------

def normalize(s):
    return re.sub(r"[^a-z0-9]", "", (s or "").lower())


def resolve_payer(sheets, user_payer):
    """Match the user-supplied payer name against 'ins reporting category'."""
    activity = sheets[find_sheet(sheets, "ACTIVITY")]
    hdr = {str(v).strip().lower(): k for k, v in activity[0].items()}
    cat_col = hdr["ins reporting category"]
    categories = sorted({r.get(cat_col, "") for r in activity[1:] if r.get(cat_col)})
    want = normalize(user_payer)
    exact = [c for c in categories if normalize(c) == want]
    if len(exact) == 1:
        return exact[0], categories
    partial = [c for c in categories if want in normalize(c) or normalize(c) in want]
    if len(partial) == 1:
        return partial[0], categories
    if partial:
        raise SystemExit(
            f"ERROR: payer '{user_payer}' is ambiguous. Candidates: {partial}"
        )
    raise SystemExit(
        f"ERROR: payer '{user_payer}' not found in the Activity tab. "
        f"Available categories: {categories}"
    )


def activity_stats(sheets, payer_category, cpt_codes):
    """Compute per-CPT average reimbursement and patient/volume stats."""
    activity = sheets[find_sheet(sheets, "ACTIVITY")]
    hdr = {str(v).strip().lower(): k for k, v in activity[0].items()}
    col = lambda name: hdr[name]
    c_proc, c_cat, c_type = col("procedure"), col("ins reporting category"), col("type")
    c_units, c_pmt, c_pid = col("#chg"), col("netpmt"), col("patient id")

    units = defaultdict(float)
    paid = defaultdict(float)
    payer_patients = set()
    patients_by_cat = defaultdict(set)
    charges_by_cat = defaultdict(float)

    for r in activity[1:]:
        cat = r.get(c_cat, "")
        pid = r.get(c_pid)
        typ = r.get(c_type, "")
        if pid:
            patients_by_cat[cat].add(pid)
        if typ == "CHARGE":
            charges_by_cat[cat] += float(r.get(c_units, 0) or 0)
        if cat != payer_category:
            continue
        if pid:
            payer_patients.add(pid)
        code = str(r.get(c_proc, "")).split(":")[0].strip()
        if typ == "CHARGE":
            units[code] += float(r.get(c_units, 0) or 0)
        elif typ == "PAYMENT":
            paid[code] += float(r.get(c_pmt, 0) or 0)

    cpt_rows = []
    for code in cpt_codes:
        u = units.get(code, 0)
        p = -paid.get(code, 0)
        # A code with charges but no posted payments has no meaningful average
        # yet — surface it as [NO DATA] rather than a $0.00 "rate".
        cpt_rows.append({
            "cpt": code,
            "units": u,
            "total_paid": round(p, 2),
            "avg": round(p / u, 2) if u and p else None,
        })

    all_patients = set().union(*patients_by_cat.values()) if patients_by_cat else set()
    # Self-pay is not a payer — exclude it when ranking payers by patient count.
    ranked = sorted(
        ((c, p) for c, p in patients_by_cat.items() if "selfpay" not in normalize(c)),
        key=lambda kv: -len(kv[1]),
    )
    rank = next((i + 1 for i, (cat, _) in enumerate(ranked) if cat == payer_category), None)
    return {
        "cpt_rows": cpt_rows,
        "payer_patient_count": len(payer_patients),
        "total_patient_count": len(all_patients),
        "patient_mix_pct": round(100 * len(payer_patients) / len(all_patients), 1) if all_patients else None,
        "payer_rank_by_patients": rank,
        "encounter_mix_pct": round(
            100 * charges_by_cat.get(payer_category, 0) / sum(charges_by_cat.values()), 1
        ) if sum(charges_by_cat.values()) else None,
        "patients_by_payer_top5": [(c, len(p)) for c, p in ranked[:5]],
    }


def quality_data(sheets):
    """Parse the QUALITY DATA tab: measures, rates, and experience survey."""
    rows = sheets[find_sheet(sheets, "QUALITY")]
    measures = []      # [{code, name, rate}]
    experience = []    # [{category, question, score, target}]
    acv_rate = None
    mode = None
    for r in rows:
        first = str(r.get(1, "")).strip()
        if first.startswith("Total MA-PCPi"):
            for v in list(r.values())[::-1]:
                try:
                    acv_rate = float(v)
                    break
                except (TypeError, ValueError):
                    continue
        if first == "Quality Measure":
            mode = "measures"
            continue
        if first == "Category":
            mode = "experience"
            continue
        if first.startswith("Quality Care Bonus"):
            mode = None
            continue
        if mode == "measures" and first and re.match(r"^[A-Z]+\d+-", first):
            rate = None
            for v in [r.get(k) for k in sorted(r) if k > 1][::-1]:
                try:
                    rate = float(v)
                    break
                except (TypeError, ValueError):
                    continue
            code = first.split("-")[0]
            measures.append({"code": code, "name": first, "rate": rate})
        elif mode == "experience" and first and r.get(2):
            nums = []
            for k in sorted(r):
                if k < 3:
                    continue
                try:
                    nums.append(float(r[k]))
                except (TypeError, ValueError):
                    pass
            experience.append({
                "category": first,
                "question": str(r.get(2, "")).strip(),
                "score": nums[0] if nums else None,
                "target": nums[1] if len(nums) > 1 else None,
            })
    return {"measures": measures, "experience": experience, "acv_rate": acv_rate}


def star_rating(rate, ref):
    """Return (rating, weighted) using CMS cut points; None when not derivable."""
    if rate is None or ref is None:
        return None, None
    cuts = [
        (ref.get("five_star"), 5),
        (ref.get("four_star"), 4),
        (ref.get("three_star"), 3),
        (ref.get("two_star"), 2),
    ]
    for cut, stars in cuts:
        if cut is not None and rate >= cut:
            weight = ref.get("weight")
            return stars, stars * weight if weight else None
    if ref.get("two_star") is not None:
        weight = ref.get("weight")
        return 1, 1 * weight if weight else None
    return None, None  # below 4-star and lower cut points unknown


# ---------------------------------------------------------------------------
# DOCX writing (stdlib only)
# ---------------------------------------------------------------------------

def esc(s):
    return (str(s).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
            .replace('"', "&quot;"))


def run(text, bold=False, italic=False, highlight=False, size=None):
    props = []
    if bold:
        props.append("<w:b/>")
    if italic:
        props.append("<w:i/>")
    if highlight:
        props.append('<w:highlight w:val="yellow"/>')
    if size:
        props.append(f'<w:sz w:val="{size * 2}"/><w:szCs w:val="{size * 2}"/>')
    rpr = f"<w:rPr>{''.join(props)}</w:rPr>" if props else ""
    return f'<w:r>{rpr}<w:t xml:space="preserve">{esc(text)}</w:t></w:r>'


PLACEHOLDER_RE = re.compile(r"(\[[A-Z][A-Z0-9 %/&.\'-]*\])")


def runs_with_placeholders(text, **kw):
    """Split text so [PLACEHOLDER] fragments render yellow-highlighted."""
    out = []
    for part in PLACEHOLDER_RE.split(text):
        if not part:
            continue
        if PLACEHOLDER_RE.fullmatch(part):
            out.append(run(part, highlight=True, **kw))
        else:
            out.append(run(part, **kw))
    return "".join(out)


def para(text="", bold=False, align=None, space_after=160):
    ppr = [f'<w:spacing w:after="{space_after}"/>']
    if align:
        ppr.append(f'<w:jc w:val="{align}"/>')
    body = runs_with_placeholders(text, bold=bold) if text else ""
    return f"<w:p><w:pPr>{''.join(ppr)}</w:pPr>{body}</w:p>"


def bullet(text):
    return ('<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'
            '<w:spacing w:after="160"/></w:pPr>'
            + runs_with_placeholders(text) + "</w:p>")


def table(header, rows, widths, header_bold=True):
    """header: list[str]; rows: list[list[str]]; widths: DXA ints."""
    total = sum(widths)
    grid = "".join(f'<w:gridCol w:w="{w}"/>' for w in widths)
    borders = ('<w:tblBorders>'
               + "".join(f'<w:{side} w:val="single" w:sz="4" w:color="999999"/>'
                         for side in ("top", "left", "bottom", "right", "insideH", "insideV"))
               + "</w:tblBorders>")

    def cell(text, w, bold=False, shade=None):
        shading = f'<w:shd w:val="clear" w:fill="{shade}"/>' if shade else ""
        return (f'<w:tc><w:tcPr><w:tcW w:w="{w}" w:type="dxa"/>{shading}</w:tcPr>'
                f'<w:p><w:pPr><w:spacing w:after="40"/></w:pPr>'
                f'{runs_with_placeholders(str(text), bold=bold, size=10)}</w:p></w:tc>')

    xml = [f'<w:tbl><w:tblPr><w:tblW w:w="{total}" w:type="dxa"/>{borders}'
           f'<w:jc w:val="center"/></w:tblPr><w:tblGrid>{grid}</w:tblGrid>']
    if header:
        xml.append("<w:tr>" + "".join(
            cell(h, widths[i], bold=header_bold, shade="D9E2F3") for i, h in enumerate(header)
        ) + "</w:tr>")
    for r in rows:
        xml.append("<w:tr>" + "".join(cell(v, widths[i]) for i, v in enumerate(r)) + "</w:tr>")
    xml.append("</w:tbl>")
    return "".join(xml)


STYLES_XML = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults><w:rPrDefault><w:rPr>
    <w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/>
    <w:sz w:val="22"/><w:szCs w:val="22"/>
  </w:rPr></w:rPrDefault></w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
</w:styles>"""

NUMBERING_XML = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:abstractNum w:abstractNumId="0">
    <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/>
      <w:lvlText w:val="&#8226;"/><w:lvlJc w:val="left"/>
      <w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr>
      <w:rPr><w:rFonts w:ascii="Symbol" w:hAnsi="Symbol"/></w:rPr></w:lvl>
  </w:abstractNum>
  <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
</w:numbering>"""

CONTENT_TYPES = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
  <Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>
</Types>"""

ROOT_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>"""

DOC_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>
</Relationships>"""


def write_docx(path, body_xml):
    document = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        f"<w:body>{body_xml}"
        '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/>'
        '<w:pgMar w:top="1080" w:right="1080" w:bottom="1080" w:left="1080"/>'
        "</w:sectPr></w:body></w:document>"
    )
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", CONTENT_TYPES)
        z.writestr("_rels/.rels", ROOT_RELS)
        z.writestr("word/_rels/document.xml.rels", DOC_RELS)
        z.writestr("word/document.xml", document)
        z.writestr("word/styles.xml", STYLES_XML)
        z.writestr("word/numbering.xml", NUMBERING_XML)


# ---------------------------------------------------------------------------
# Letter assembly
# ---------------------------------------------------------------------------

def fmt_money(v):
    return f"${v:,.2f}" if v is not None else "[NO DATA]"


def fmt_pct(v):
    return f"{round(v * 100)}%" if v is not None else "[NO DATA]"


def nice_over(n):
    """339 -> 'over 300'; 1178 -> 'over 1,100'."""
    if n >= 1000:
        base = (n // 100) * 100
    elif n >= 100:
        base = (n // 50) * 50
    else:
        base = (n // 10) * 10
    return f"over {base:,}"


def cfg_val(config, key, placeholder):
    v = config.get(key)
    if v in (None, ""):
        return f"[{placeholder}]", True
    return str(v), False


def build_letter(config, payer_cfg, stats, quality, star_ref, letter_date):
    missing = []

    def g(key, placeholder):
        v, was_missing = cfg_val(config, key, placeholder)
        if was_missing:
            missing.append(placeholder)
        return v

    practice = g("practice_name", "PRACTICE NAME")
    short = config.get("practice_short_name") or practice
    specialty = g("specialty_description", "SPECIALTY DESCRIPTION")
    founding = g("founding_year", "FOUNDING YEAR")
    market = g("market_area", "MARKET AREA")
    years = g("years_since_last_increase", "YEARS SINCE LAST INCREASE")
    cost_pct = g("cost_increase_pct", "COST INCREASE %")
    ask_pct = g("requested_increase_pct", "REQUESTED INCREASE %")
    contact_name = g("contact_name", "CONTACT NAME")
    contact_title = g("contact_title", "CONTACT TITLE")
    phone = g("contact_phone", "PHONE")
    email = g("contact_email", "EMAIL")
    period = config.get("data_period_label")
    if not period:
        period = "[DATA PERIOD]"
        missing.append("DATA PERIOD")

    payer_display = payer_cfg.get("display_name") or payer_cfg["category"]
    payer_short = payer_cfg.get("short_name") or payer_display

    n_pat = stats["payer_patient_count"]
    mix = stats["patient_mix_pct"]
    rank = stats["payer_rank_by_patients"]
    rank_phrase = {1: "our largest payer", 2: "our second-largest payer",
                   3: "our third-largest payer"}.get(rank, "one of our key payers")
    pat_phrase = nice_over(n_pat)
    mix_phrase = f"approximately {round(mix)}%" if mix is not None else "[MIX %]"

    body = []
    body.append(para(letter_date, space_after=0))
    body.append(para("Contracting Department", space_after=0))
    body.append(para(payer_display, space_after=240))
    body.append(para(f"Dear {payer_short} Representative,", space_after=240))

    body.append(para(
        f"Since its founding in {founding}, {practice} has remained committed to "
        f"delivering high-quality, patient-centered care to our community. As a "
        f"{specialty}, we are proud to be a trusted source of comprehensive care "
        f"that emphasizes prevention, continuity, and cost-effective management."))

    body.append(para(
        f"Over the past {years} years, {short} has not received an increase in our "
        f"contractual reimbursement rates from {payer_display}. During that same "
        f"time, our operational costs per patient have risen by approximately "
        f"{cost_pct}%. Despite this, we have continued to deliver exceptional care "
        f"and have consistently worked to keep {payer_short} members healthy and "
        f"out of the hospital—efforts that translate to substantial cost "
        f"savings for your organization each year."))

    body.append(para(
        f"In reviewing the current market landscape, we have identified that "
        f"{short} is currently being reimbursed below prevailing rates paid to "
        f"similar long-standing practices in the {market} area. Based on this "
        f"analysis, a {ask_pct}% increase in our reimbursement rates would bring "
        f"our compensation in line with current market value for practices that "
        f"serve {pat_phrase} {payer_short} patients."))

    body.append(para(
        f"{period} Average {payer_short} Reimbursement Rates for Primary CPT Codes",
        bold=True, align="center", space_after=120))

    # Two-column CPT grid like the sample (new-patient codes left, established right)
    cpt_rows = [r for r in stats["cpt_rows"]]
    left = [r for r in cpt_rows if r["cpt"] < "99210"]
    right = [r for r in cpt_rows if r["cpt"] >= "99210"]
    grid_rows = []
    for i in range(max(len(left), len(right))):
        l = left[i] if i < len(left) else None
        r = right[i] if i < len(right) else None
        grid_rows.append([
            l["cpt"] if l else "", fmt_money(l["avg"]) if l else "",
            r["cpt"] if r else "", fmt_money(r["avg"]) if r else "",
        ])
    hdr = ["CPT", f"{payer_short} Average Reimbursement", "CPT",
           f"{payer_short} Average Reimbursement"]
    body.append(table(hdr, grid_rows, [1100, 2600, 1100, 2600]))
    body.append(
        '<w:p><w:pPr><w:jc w:val="center"/><w:spacing w:after="120"/></w:pPr>'
        + run("Averages reflect payments posted in the report extract; codes "
              "without adjudicated payments are shown as [NO DATA].",
              italic=True, size=9)
        + "</w:p>")

    body.append(bullet(
        f"We estimate that our efforts in reducing hospitalizations, emergency "
        f"department visits, and downstream complications have resulted in "
        f"substantial savings for {payer_short} — likely in the millions of "
        f"dollars. We are proud of this achievement, and we believe it "
        f"demonstrates not only the quality and effectiveness of our care, but "
        f"also the overall value we provide to your network."))

    # Star-rated quality measure table (measures with CMS thresholds on file)
    q_rows = []
    for m in quality["measures"]:
        ref = star_ref.get(m["code"])
        if not ref:
            continue
        rating, weighted = star_rating(m["rate"], ref)
        q_rows.append([
            m["name"], fmt_pct(m["rate"]),
            f"≥{ref['four_star'] * 100:.1f}%", f"≥{ref['five_star'] * 100:.1f}%",
            rating if rating is not None else "[TBD]",
            ref.get("weight", "[TBD]"),
            weighted if weighted is not None else "[TBD]",
        ])
    body.append(table(
        ["Quality Measure", "Current Rate", "4 STAR Threshold % Target",
         "5 STAR Threshold % Target", "Quality Rating", "CMS Weight",
         "CMS Weighted Quality Rating"],
        q_rows, [3200, 900, 1200, 1200, 900, 800, 1100]))
    body.append(para("", space_after=120))

    body.append(para(
        f"Simply put, {short} is delivering the kind of preventive care that "
        f"keeps {payer_short} members out of the hospital—and the data shows "
        f"it. We are confident that aligning our reimbursement structure with our "
        f"value will support the long-term sustainability of this partnership and "
        f"continued excellence in patient care."))

    hedis_codes = config.get("hedis_measures") or ["C11", "D12", "C16", "DMC22"]
    h_rows = [[m["name"], fmt_pct(m["rate"])]
              for m in quality["measures"] if m["code"] in hedis_codes]
    body.append(table(["HEDIS Measures", "Current Rate"], h_rows, [5200, 1400]))
    body.append(para("", space_after=120))

    body.append(para(
        f"Equally important to the quality of our clinical care is the experience "
        f"and satisfaction of your members. Our {payer_short} patients "
        f"consistently express their appreciation for the attentive, personalized "
        f"care and proactive follow-up they receive from our team. We ensure "
        f"patients are informed, engaged, and supported in managing their health, "
        f"which helps prevent complications and encourages timely intervention "
        f"when issues arise."))

    e_rows = [[e["category"], e["question"], fmt_pct(e["score"])]
              for e in quality["experience"]]
    body.append(table(["Category", "Patient Experience Survey Question", "Score"],
                      e_rows, [1900, 5300, 900]))
    body.append(para("", space_after=120))

    body.append(para(
        f"{short} currently supports {pat_phrase} {payer_short} patients in the "
        f"{market} market, making {payer_display} {rank_phrase}, accounting for "
        f"{mix_phrase} of our total payer mix. Given the central role "
        f"{payer_short} plays in our patient base, it is essential that our "
        f"reimbursement rates reflect fair market value. At present, our rates "
        f"fall below those paid to comparable, long-standing practices in the "
        f"region. A modest {ask_pct}% increase would align our rates with market "
        f"standards and ensure our continued ability to serve {payer_short} "
        f"members with the quality and consistency they expect."))

    body.append(para(
        f"To add to the urgency: {short} has not received any rate increase from "
        f"{payer_short} in over {years} years. In that time, operating "
        f"costs—staffing, supplies, compliance, and patient services—"
        f"have steadily increased. A {ask_pct}% reimbursement increase would bring "
        f"our rates in line with market standards for long-standing practices in "
        f"the {market} area with similar patient volumes, and is the minimum "
        f"necessary to sustain and continue delivering the level of care "
        f"{payer_short} members deserve."))

    body.append(para(
        f"We also want to express our interest in strengthening this partnership "
        f"further. In anticipation of our meeting, {short} is open to exploring "
        f"value-based payment models that align incentives and outcomes. We "
        f"believe our commitment to prevention, coordination, and patient "
        f"engagement makes us an ideal candidate for such models and can offer "
        f"even greater value to {payer_short}."))

    body.append(para(
        f"We would appreciate the opportunity to meet and discuss this proposal "
        f"in detail. Please contact me directly at {phone} or {email} to arrange "
        f"a meeting time."))

    body.append(para("Sincerely,", space_after=480))
    body.append(para(contact_name, space_after=0))
    body.append(para(contact_title, space_after=0))
    body.append(para(practice, space_after=0))

    return "".join(body), missing


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main():
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    ap.add_argument("--excel", required=True, help="Payer CPT Report workbook (.xlsx)")
    ap.add_argument("--payer", required=True,
                    help='Payer to negotiate with, e.g. "BCBS SC" (matched against '
                         'the Activity tab\'s "ins reporting category")')
    ap.add_argument("--config", required=True, help="Practice config JSON")
    ap.add_argument("--out", required=True, help="Output .docx path")
    ap.add_argument("--star-reference", default=None,
                    help="CMS star thresholds JSON (default: reference/ma_star_thresholds.json "
                         "next to this script)")
    ap.add_argument("--cpt-codes", default="99202,99203,99204,99205,99212,99213,99214,99215",
                    help="Comma-separated CPT codes for the reimbursement table")
    args = ap.parse_args()

    import os
    here = os.path.dirname(os.path.abspath(__file__))
    star_path = args.star_reference or os.path.join(here, "reference", "ma_star_thresholds.json")
    with open(args.config) as f:
        config = json.load(f)
    with open(star_path) as f:
        star_ref = json.load(f).get("measures", {})

    sheets = read_workbook(args.excel)
    payer_category, categories = resolve_payer(sheets, args.payer)
    print(f"Payer matched: '{args.payer}' -> '{payer_category}'")

    payer_cfg = dict(config.get("payers", {}).get(payer_category, {}))
    payer_cfg["category"] = payer_category

    cpt_codes = [c.strip() for c in args.cpt_codes.split(",") if c.strip()]
    stats = activity_stats(sheets, payer_category, cpt_codes)
    quality = quality_data(sheets)

    letter_date = config.get("letter_date") or datetime.date.today().strftime("%-m/%-d/%Y")
    body, missing = build_letter(config, payer_cfg, stats, quality, star_ref, letter_date)
    write_docx(args.out, body)

    summary = {
        "payer_category": payer_category,
        "letter": args.out,
        "stats": {k: v for k, v in stats.items() if k != "cpt_rows"},
        "cpt_reimbursement": stats["cpt_rows"],
        "missing_config_fields": sorted(set(missing)),
    }
    summary_path = re.sub(r"\.docx$", "", args.out) + "_summary.json"
    with open(summary_path, "w") as f:
        json.dump(summary, f, indent=2)

    print(f"Letter written: {args.out}")
    print(f"Run summary:    {summary_path}")
    print(f"\n{payer_category}: {stats['payer_patient_count']} distinct patients "
          f"of {stats['total_patient_count']} total ({stats['patient_mix_pct']}% of panel), "
          f"rank #{stats['payer_rank_by_patients']} by patient count")
    print("\nCPT   Units   Total Paid   Avg/Unit")
    for r in stats["cpt_rows"]:
        avg = f"{r['avg']:.2f}" if r["avg"] is not None else "n/a"
        print(f"{r['cpt']}  {r['units']:5.0f}  {r['total_paid']:11,.2f}  {avg:>9}")
    if missing:
        print("\nWARNING - these fields are not set in the config and appear as "
              "yellow-highlighted placeholders in the letter:")
        for m in sorted(set(missing)):
            print(f"  [{m}]")


if __name__ == "__main__":
    main()
