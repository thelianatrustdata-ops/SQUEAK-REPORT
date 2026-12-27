"""Build the TA001 trap map overlay page from a Traps_*.xlsx export.

Usage:
    python build_trap_map.py [Traps_xlsx] [drone_image] [out.html]

With no arguments it uses the newest Traps_*.xlsx in this folder (highest SO).

Reads the 'Traps' sheet (one row per trap location, 20 columns per sampling
occasion SO01..SO07, starting at column N), summarises each trap and each
session, and writes a single self-contained HTML page (template.html +
embedded data + the drone orthomosaic as background).

Trap positions come from TA001_TrapLocationMap.pdf (POS, below) and are
projected onto the drone image with H_DRONE, a homography fitted by matching
the bund network of the PDF's satellite base to the bunds in the drone image.
"""
import base64, datetime as dt, io, json, re, sys
from pathlib import Path

import numpy as np
import openpyxl
from PIL import Image

HERE = Path(__file__).parent

# Dot centres of the 81 trap locations on TA001_TrapLocationMap.pdf, in pixels
# of the page rendered at 100 dpi (1169 x 827). Taken from the PDF's vector
# markers and matched to the printed labels.
POS = {
 "TLZ01":(252.9,61.0),"TLZ02":(287.1,63.0),"TLZ03":(362.1,66.0),"TLZ04":(452.7,67.1),
 "TLZ05":(520.9,67.9),"TLD01":(575.6,70.0),"TLZ06":(699.5,64.3),"TLF01":(740.2,61.6),
 "TLZ07":(823.2,60.3),"TLG01":(886.4,59.4),"TLD02":(576.5,87.6),"TLG02":(890.5,87.2),
 "TLD03":(577.3,151.1),"TLF02":(744.1,150.7),"TLG03":(892.9,148.8),"TLD04":(580.0,220.0),
 "TLF03":(752.6,223.1),"TLD05":(580.1,240.3),"TLY04":(522.9,241.6),"TLC01":(455.0,245.8),
 "TLX04":(968.4,251.4),"TLY03":(370.3,252.7),"TLG04":(897.4,257.7),"TLY02":(283.9,258.2),
 "TLY01":(255.1,258.8),"TLX03":(806.5,269.7),"TLF04":(755.8,273.1),"TLE01":(658.9,291.2),
 "TLD06":(583.8,301.2),"TLC02":(456.9,317.4),"TLG05":(913.5,328.0),"TLF05":(762.6,328.2),
 "TLE02":(666.6,329.3),"TLD07":(567.1,329.8),"TLX02":(363.8,331.4),"TLB01":(313.6,337.4),
 "TLX01":(256.4,343.8),"TLG06":(914.4,391.6),"TLE03":(679.1,417.0),"TLF06":(774.6,418.1),
 "TLC03":(452.4,419.1),"TLG07":(918.0,430.7),"TLD08":(584.8,443.7),"TLB02":(331.0,449.6),
 "TLC04":(460.5,487.9),"TLW05":(970.8,496.2),"TLF07":(784.7,496.5),"TLW04":(804.6,496.7),
 "TLG08":(921.7,499.8),"TLE04":(692.1,506.7),"TLB03":(342.0,510.5),"TLD09":(582.0,521.3),
 "TLW03":(542.9,524.5),"TLC05":(463.6,533.1),"TLB04":(349.3,551.3),"TLW02":(274.9,560.9),
 "TLW01":(257.8,563.2),"TLG09":(922.8,565.8),"TLG10":(922.9,593.3),"TLF08":(799.4,594.6),
 "TLD10":(590.6,596.9),"TLE05":(708.8,598.1),"TLC06":(459.5,627.7),"TLV05":(972.9,670.4),
 "TLV04":(831.8,674.0),"TLF09":(809.9,674.9),"TLG11":(925.5,677.1),"TLE06":(720.5,677.6),
 "TLD11":(599.4,686.7),"TLV03":(526.3,691.6),"TLC07":(460.3,698.7),"TLV02":(371.5,704.6),
 "TLV01":(279.5,713.7),"TLA01":(259.5,714.4),"TLG12":(921.6,746.3),"TLE07":(725.6,772.9),
 "TLG13":(929.1,773.0),"TLD12":(610.2,774.7),"TLF10":(818.6,774.7),"TLC08":(467.1,777.8),
 "TLA02":(271.7,779.3),
}

# PDF (100 dpi px) -> drone_TA001.webp (2000 x 1846 px)
H_DRONE = np.array([[1.12138689, 0.25116676, -50.00571442],
                    [-0.29077801, 1.1815989, 520.55529785],
                    [-5.351e-05, 8.2e-06, 1.0]])


def to_drone(x, y):
    u, v, w = H_DRONE @ (x, y, 1.0)
    return round(u / w, 1), round(v / w, 1)


FIELDS = {  # header text in row 2 (lower-case prefix) -> key
    "setup date": "setup", "sherman trap id": "trap", "bait": "bait", "trap coating": "coat",
    "moon phase": "moon", "check date": "check", "triggered": "trig", "bait eaten": "eaten",
    "animal in trap": "animal", "no. individuals": "n", "species code": "species",
    "individual id": "ind", "pit tag": "pit", "age class": "age", "weight": "wt",
    "hbl": "hbl", "tl (mm)": "tl", "remarks": "rem",
}
# Outcome of one trap-night, in order of precedence. Capture is the only success.
OUTCOMES = ["capture", "bait", "sprung", "none"]
FLAG_WORDS = r"issue|not put bait|replaced|tractor|damag|missing|stolen|closed|broken"


def yes(v):
    return str(v or "").strip().upper().startswith("Y")


def day(v):
    return v.strftime("%Y-%m-%d") if isinstance(v, (dt.date, dt.datetime)) else (str(v) if v else None)


def num(v):
    try:
        return float(v)
    except (TypeError, ValueError):
        return None


def signs(rem):
    r = (rem or "").lower()
    return dict(
        rodent=bool(re.search(r"faec|feace|fece|dropping|scat", r)) and "no sign" not in r,
        ants=bool(re.search(r"\bants?\b", r)),
        flag=bool(re.search(FLAG_WORDS, r)),
    )


def occasion_columns(ws):
    """Find each SOxx block from row 1 and its fields from row 2, so added or
    moved columns in the template do not silently shift the data."""
    top = [c.value for c in ws[1]]
    sub = [str(c.value or "").strip().lower() for c in ws[2]]
    head = [str(v or "").strip() for v in top]
    starts = [(i, int(m.group(1))) for i, v in enumerate(head) if (m := re.fullmatch(r"SO0*(\d+)", v))]
    if not starts:
        sys.exit("No SO01.. headers found in row 1 of the Traps sheet.")
    blocks = []
    for j, (i, so) in enumerate(starts):
        end = starts[j + 1][0] if j + 1 < len(starts) else len(sub)
        cols = {}
        for c in range(i, end):
            for pre, key in FIELDS.items():
                if sub[c].startswith(pre) and key not in cols:
                    cols[key] = c
                    break
        missing = {"setup", "trap", "trig", "eaten", "animal"} - cols.keys()
        if missing:
            sys.exit(f"SO{so:02d}: columns not found: {', '.join(sorted(missing))}")
        blocks.append((so, cols))
    tid_col = next((i for i, v in enumerate(head) if v.lower().startswith("trap location id")), 5)
    return blocks, tid_col


# Pairs of traps at the two ends of a straight bund; their mean angle is the
# grid's tilt in the drone image (rows as-is, columns minus 90 degrees).
ROW_PAIRS = [("TLZ01", "TLG01"), ("TLX01", "TLX04"), ("TLW01", "TLW05"), ("TLA01", "TLV05")]
COL_PAIRS = [("TLD01", "TLD12"), ("TLC01", "TLC08"), ("TLG01", "TLG13"), ("TLF01", "TLF10"), ("TLE01", "TLE07")]
CROP_MARGIN = 95  # px of field kept around the outermost traps


def squared_view(im):
    """Rotate the drone image so the trap grid is axis-aligned, crop it to the
    grid plus a margin, and return the image and each trap's new position."""
    pts = {k: np.array(to_drone(*v)) for k, v in POS.items()}
    ang = lambda a, b: np.arctan2(*(pts[b] - pts[a])[::-1])
    theta = np.mean([ang(a, b) for a, b in ROW_PAIRS] + [ang(a, b) - np.pi / 2 for a, b in COL_PAIRS])
    c, s = np.cos(-theta), np.sin(-theta)
    R = np.array([[c, -s], [s, c]])                       # rotate by -theta (y down)
    rot = {k: R @ p for k, p in pts.items()}
    xy = np.array(list(rot.values()))
    lo = xy.min(0) - CROP_MARGIN
    size = np.ceil(xy.max(0) + CROP_MARGIN - lo).astype(int)
    Ri = R.T                                              # output -> source
    off = Ri @ lo
    out = im.transform(tuple(size), Image.AFFINE, (Ri[0, 0], Ri[0, 1], off[0], Ri[1, 0], Ri[1, 1], off[1]),
                       resample=Image.BICUBIC, fillcolor=(0, 0, 0, 0))
    bg = Image.new("RGB", out.size, (20, 24, 23))
    bg.paste(out, mask=out.split()[3])
    print(f"grid tilt {np.degrees(theta):.1f} deg, cropped to {size[0]} x {size[1]} px")
    return bg, {k: tuple(np.round(p - lo, 1).tolist()) for k, p in rot.items()}


def build(xlsx, drone, out):
    ws = openpyxl.load_workbook(xlsx, data_only=True)["Traps"]
    blocks, tid_col = occasion_columns(ws)
    rows, meta, warn = {}, {}, []
    for r in ws.iter_rows(min_row=3, values_only=True):
        tid = str(r[tid_col] or "").strip().upper()
        if not tid:
            continue
        if tid not in POS:
            warn.append(f"{tid}: not on the map, skipped")
            continue
        meta = meta or dict(village=r[0], start=day(r[2]), end=day(r[3]), crop=r[4])
        nights = []
        for so, c in blocks:
            g = lambda k: r[c[k]] if k in c else None
            if g("setup") is None and g("trap") is None:
                continue
            n = num(g("n"))
            n = int(n) if n is not None else (1 if yes(g("animal")) else 0)
            night = dict(so=so, setup=day(g("setup")), check=day(g("check")), trap=g("trap"),
                         bait=g("bait"), moon=num(g("moon")), trig=yes(g("trig")),
                         eaten=yes(g("eaten")), n=n, species=g("species"),
                         ind=g("ind"), pit=g("pit"), age=g("age"), wt=num(g("wt")),
                         hbl=num(g("hbl")), tl=num(g("tl")),
                         rem=str(g("rem") or "").strip(), **signs(g("rem")))
            if n and not night["species"]:
                warn.append(f"{tid} SO{so:02d}: capture without species code")
            if g("check") is None:
                warn.append(f"{tid} SO{so:02d}: set but no check date")
            night["out"] = ("capture" if n > 0 else "bait" if night["eaten"]
                            else "sprung" if night["trig"] else "none")
            nights.append(night)
        rows[tid] = nights

    im, place = squared_view(Image.open(drone).convert("RGBA"))
    traps = []
    for tid in POS:
        x, y = place[tid]
        traps.append(dict(id=tid, line=tid[2], x=x, y=y, nights=rows.get(tid, [])))
    buf = io.BytesIO(); im.save(buf, "JPEG", quality=80, optimize=True, progressive=True)
    img = base64.b64encode(buf.getvalue()).decode()

    meta["array"] = (re.findall(r"TA\d+", Path(xlsx).name) or ["TA001"])[0]
    data = dict(w=im.width, h=im.height, meta=meta, source=Path(xlsx).name, sheet=ws.title,
                built=dt.date.today().isoformat(), sos=[so for so, _ in blocks if any(
                    n["so"] == so for t in traps for n in t["nights"])], traps=traps, warnings=warn)
    html = (HERE / "template.html").read_text(encoding="utf-8")
    html = html.replace("/*DATA*/null", json.dumps(data, separators=(",", ":"), default=str))
    html = html.replace("__MAPIMG__", "data:image/jpeg;base64," + img)
    Path(out).write_text(html, encoding="utf-8")
    tn = sum(len(t["nights"]) for t in traps)
    print(f"{xlsx} [sheet {ws.title}]: {len(rows)} traps in sheet, {tn} trap-nights, {len(data['sos'])} nights -> {out}")
    for w in warn:
        print("  warning:", w)


def latest_export():
    files = sorted(HERE.glob("Traps_*.xlsx"), key=lambda p: (re.findall(r"SO(\d+)", p.name) or ["0"])[-1].zfill(3) + str(p.stat().st_mtime))
    if not files:
        sys.exit("No Traps_*.xlsx in " + str(HERE))
    return files[-1]


if __name__ == "__main__":
    a = sys.argv[1:]
    build(a[0] if a else latest_export(),
          a[1] if len(a) > 1 else HERE / "drone_TA001.webp",
          a[2] if len(a) > 2 else HERE / "index.html")
