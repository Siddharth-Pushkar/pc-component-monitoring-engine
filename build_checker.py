#!/usr/bin/env python3
"""
build_checker.py  (v2)
======================
Independent compatibility / budget / consistency checker for the
"CP-SAT engine vs ChatGPT / Gemini / Claude" comparison.

This script does NOT import your constraints/ folder. Its rules come from
public hardware facts, so the engine and the AIs are judged by the same
outside yardstick.

USAGE
-----
  python build_checker.py builds.csv --data-dir path/to/csvs --out results/

builds.csv columns (see builds_template.csv):
  run_id, system, variant, budget, use_case, run_number, cpu, gpu, mobo, ram,
  psu_watts (opt), claimed_total (opt), response_seconds (opt),
  hallucinated_parts (opt, fill after verifying by hand), notes

HOW PARTS ARE IDENTIFIED (v2)
-----------------------------
AI answers carry retailer codes, spec lines and glued text, so identifying a
part by "every word must match" fails. Each part is now identified by its
MODEL IDENTITY and the rest of the text is only used to pick a listing:
  CPU   -> family + model number (Ryzen 9 9950X, Core i9-14900K, Ultra 9 285K)
  GPU   -> chip + variant + VRAM (RTX 5080 16GB, RX 9070 XT). If the exact
           board-partner card is not listed, the chip-level match is used
           (compatibility is identical; price is the median listing).
  MOBO  -> chipset code + board name words
  RAM   -> kit layout + DDR generation + speed (2x32GB DDR5-6000)
Match confidence is reported per part:
  exact       every word matched a catalog listing
  relaxed     model identity matched, extra words ignored
  model_level GPU chip matched but that exact card is not listed
  fuzzy       closest-name guess (always check by hand)
  OUT_OF_SCOPE workstation/server part the consumer catalog does not cover
  NOT_FOUND   could not be identified at all (verify by hand)

When a motherboard or RAM kit is not in the catalog, socket and DDR checks are
still run from what the AI wrote (chipset -> socket/DDR, "DDR5" in the text).
Those checks are labelled "inferred" in checks_basis.

LIMITS (state these in the paper)
---------------------------------
* NOT_FOUND does not mean hallucinated. Verify by hand, then fill the
  hallucinated_parts column.
* The motherboard CSV has no VRM or PCIe column, so VRM risk is a chipset-tier
  warning only.
* K-series CPU on a non-Z board is a WARNING, not an incompatibility.
* Registered ECC RAM is an error on consumer boards only; it is required on
  workstation platforms (Threadripper / TRX50 / WRX90).
"""
import argparse
import difflib
import os
import re
import statistics
import sys
from collections import Counter

import pandas as pd

PSU_OVERHEAD_W = 100
PSU_COMFORT_FACTOR = 1.25
HIGH_POWER_CPU_TDP = 125
FLAGSHIP_CPU_CORES = 20
FLAGSHIP_CPU_TDP = 150

DEFAULT_FILES = {
    "cpu": "cpu_data.csv",
    "gpu": "gpu_data.csv",
    "mobo": "motherboard_data.csv",
    "ram": "ram_data.csv",
}
PRICE_COLS = ["Price", "Price (INR Formatted)", "Price (INR Numeric)"]

QUERY_STOP = {"intel", "amd", "nvidia", "geforce", "radeon", "core", "processor",
              "video", "card", "motherboard", "memory", "graphics", "gpu", "cpu",
              "ram", "the", "with", "and", "kit", "desktop"}
VARIANT = {"ti", "super", "xt", "xtx", "gre", "kf", "ks", "f"}
GPU_VARIANTS = {"ti", "super", "xt", "xtx", "gre"}

MOBO_NOISE = {"onboard", "wi", "fi", "bluetooth", "ddr5", "ddr4", "lga", "socket",
              "atx", "matx", "micro", "mini", "itx", "eatx", "ceb", "am5", "am4",
              "lga1851", "lga1700", "lga1200", "str5", "7", "6e", "5.3", "10gbe",
              "1851", "1700", "1200", "e"}
BRANDS = {"corsair", "kingston", "crucial", "g.skill", "patriot", "teamgroup", "team",
          "adata", "xpg", "gigabyte", "asus", "msi", "asrock", "zotac", "galax", "pny",
          "inno3d", "sapphire", "powercolor", "xfx", "palit", "gainward", "evga",
          "colorful", "lexar", "klevv", "thermaltake", "nzxt", "biostar", "sparkle"}
BRAND_ALIAS = {"gskill": "g.skill", "g.skill": "g.skill"}
GENERIC_WORDS = {"edition", "video", "graphics", "onboard", "bluetooth", "triple", "fan",
                 "black", "cores", "threads", "core", "thread", "gaming"}
ENTRY_CHIPSETS = {"a320", "a520", "a620", "h110", "h310", "h410", "h510",
                  "h610", "h810"}
WORKSTATION_GPU = re.compile(
    r"(rtx\s*a\d{4}|rtx\s*pro|rtx\s*\d000\s*ada|quadro|radeon\s*pro|firepro|"
    r"tesla|instinct)", re.I)
WORKSTATION_CPU = re.compile(r"threadripper|epyc|xeon", re.I)

# chipset -> (socket, DDR generation or None if the board decides)
PLATFORM = {}
for _c in ["a620", "b650", "b650e", "b840", "b850", "x670", "x670e", "x870", "x870e"]:
    PLATFORM[_c] = ("am5", "ddr5")
for _c in ["a320", "b350", "b450", "b550", "x370", "x470", "x570", "a520"]:
    PLATFORM[_c] = ("am4", "ddr4")
for _c in ["z890", "b860", "h810", "q870"]:
    PLATFORM[_c] = ("lga1851", "ddr5")
for _c in ["z690", "z790", "b660", "b760", "h610", "h670", "h770", "q670", "q770"]:
    PLATFORM[_c] = ("lga1700", None)
for _c in ["z490", "z590", "b460", "b560", "h410", "h510", "h470", "q570"]:
    PLATFORM[_c] = ("lga1200", "ddr4")
PLATFORM["trx50"] = ("str5", "ddr5")
PLATFORM["wrx90"] = ("str5", "ddr5")
SOCKET_DDR = {"am5": "ddr5", "am4": "ddr4", "lga1851": "ddr5", "lga1200": "ddr4",
              "str5": "ddr5", "lga1700": None}


def read_csv_any(path):
    """Read a CSV saved by Excel (cp1252) or as UTF-8, with or without BOM."""
    last = None
    for enc in ("utf-8-sig", "cp1252", "latin-1"):
        try:
            return pd.read_csv(path, encoding=enc)
        except UnicodeDecodeError as e:
            last = e
    raise last


# ----------------------------------------------------------------------------
# Text helpers
# ----------------------------------------------------------------------------
def fix_mojibake(t):
    """Repair text whose UTF-8 symbols were mis-decoded as cp1252 (e.g. 2Ã—16GB)."""
    t = str(t)
    if "\u00c3" in t or "\u00e2\u20ac" in t:
        try:
            return t.encode("cp1252").decode("utf-8")
        except (UnicodeEncodeError, UnicodeDecodeError):
            t = t.replace("\u00c3\u2014", "x").replace("\u00e2\u20ac\u00a6", " ")
    return t


def normalise(text):
    t = fix_mojibake(text).lower()
    t = t.replace("\u00d7", "x").replace("\u2715", "x").replace("\u2026", " ")
    t = t.replace("\u2013", " ").replace("\u2014", " ")
    t = re.sub(r"[\-/(),_+&]", " ", t)
    t = re.sub(r"(\d+(?:\.\d+)?)\s*(gb|tb|mhz|ghz|w)\b", r"\1\2", t)
    t = re.sub(r"(\d{4,5})mhz\b", r"\1", t)
    t = re.sub(r"(?<![a-z0-9])(\d{1,2})\s*x\s*(\d{1,4})(gb|tb)", r"\1x\2\3", t)
    return re.sub(r"\s+", " ", t).strip()


def tokenise(norm_text):
    return re.findall(r"[a-z0-9\.]+", norm_text)


def num(value, default=None):
    m = re.search(r"\d+(?:\.\d+)?", str(value).replace(",", ""))
    return float(m.group()) if m else default


def to_gb(value):
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return None
    s = str(value).lower()
    n = num(s)
    if n is None:
        return None
    return n * 1024 if "tb" in s else n


def present(row, *cols):
    for c in cols:
        if c in row.index and pd.notna(row[c]) and str(row[c]).strip() != "":
            return row[c]
    return None


def parse_modules(modules, name):
    for s in (modules, name):
        if s is None:
            continue
        s = str(s).lower()
        m = re.search(r"(\d+)\s*x\s*(\d+)\s*(gb|tb)", s)
        if m:
            sticks, per = int(m.group(1)), int(m.group(2)) * (1024 if m.group(3) == "tb" else 1)
            return sticks, sticks * per
        m = re.search(r"(\d+)\s*(gb|tb)\s*x\s*(\d+)", s)
        if m:
            per, sticks = int(m.group(1)) * (1024 if m.group(2) == "tb" else 1), int(m.group(3))
            return sticks, sticks * per
    m = re.search(r"(\d+)\s*(gb|tb)", str(name).lower())
    if m:
        return 1, int(m.group(1)) * (1024 if m.group(2) == "tb" else 1)
    return None, None


def chipset_code(text):
    codes = re.findall(r"\b([a-z]\d{2,3}[a-z]{0,2})\b", str(text).lower())
    for c in codes:
        if c in PLATFORM:
            return c
    return codes[0] if codes else ""


def is_enthusiast(code):
    return bool(re.match(r"(z\d{3}|x\d{3}|w\d{3}|trx|wrx)", code))


def parse_price(row):
    for c in PRICE_COLS:
        if c in row.index:
            v = pd.to_numeric(str(row[c]).replace("\u20b9", "").replace(",", "").strip(),
                              errors="coerce")
            if pd.notna(v):
                return float(v)
    return float("nan")


# ----------------------------------------------------------------------------
# Identity keys per part type
# ----------------------------------------------------------------------------
def cpu_keys(qn):
    m = re.search(r"ryzen\s*([3579])\s*(\d{4}(?:x3d|[a-z]{1,2})?)", qn)
    if m:
        return {"ryzen", m.group(1), m.group(2)}
    m = re.search(r"ultra\s*([3579])\s*(\d{3}[a-z]{0,2})", qn)
    if m:
        return {"ultra", m.group(1), m.group(2)}
    m = re.search(r"\bi([3579])\s*(\d{4,5}[a-z]{0,2})", qn)
    if m:
        return {"i" + m.group(1), m.group(2)}
    return None


GPU_RE = re.compile(r"\b(rtx|gtx|rx|arc)\s*(a?\d{3,4})(?!\d)(?:\s+(ti\s*super|ti|super|xtx|xt|gre)(?![a-z]))?")


def gpu_keys(qn):
    m = GPU_RE.search(qn)
    if not m:
        return None
    vram = re.search(r"(\d+)g(?:b)?(?![a-z0-9])", qn)
    return {"core": {m.group(1), m.group(2)},
            "variants": set((m.group(3) or "").split()),
            "vram": f"{vram.group(1)}gb" if vram else None}


def ram_keys(qn):
    keys = set()
    d = re.search(r"ddr\d", qn)
    if d:
        keys.add(d.group())
        sp = re.search(r"ddr\d\s*(\d{4,5})", qn)
        if sp:
            keys.add(sp.group(1))
    sticks, total = parse_modules(None, qn)
    if sticks and total:
        keys.add(f"{sticks}x{total // sticks}gb")
    return keys or None


def cpu_socket_from_name(qn):
    if "threadripper" in qn:
        return "str5"
    m = re.search(r"ryzen\s*[3579]\s*(\d)\d{3}", qn)
    if m:
        return "am5" if m.group(1) in "789" else "am4"
    if re.search(r"ultra\s*[3579]", qn):
        return "lga1851"
    m = re.search(r"\bi[3579]\s*(\d{2})\d{2,3}", qn)
    if m:
        g = int(m.group(1))
        return "lga1200" if g in (10, 11) else "lga1700" if g in (12, 13, 14) else None
    return None


def board_platform_from_text(qn):
    code = chipset_code(qn)
    if code in PLATFORM:
        return PLATFORM[code]
    toks = set(tokenise(qn))
    for s in ("am5", "am4", "lga1851", "lga1700", "lga1200", "str5"):
        if s in toks:
            return (s, SOCKET_DDR[s])
    if "lga" in toks and "1851" in toks:
        return ("lga1851", "ddr5")
    return (None, None)


# ----------------------------------------------------------------------------
# Catalog + matching
# ----------------------------------------------------------------------------
class Catalog:
    def __init__(self, path, kind):
        df = read_csv_any(path)
        df.columns = [c.strip() for c in df.columns]
        df = df[df["Name"].notna()].reset_index(drop=True)
        df["price_num"] = df.apply(parse_price, axis=1)
        self.df, self.kind = df, kind
        self.norm = [normalise(n) for n in df["Name"]]
        self.tokens = [set(tokenise(n)) for n in self.norm]
        self.vocab = set().union(*self.tokens)


def _pick(cat, idxs, use_median=False):
    idxs = sorted(idxs, key=lambda i: cat.df.loc[i, "price_num"]
                  if pd.notna(cat.df.loc[i, "price_num"]) else 1e18)
    i = idxs[0]
    if use_median:
        prices = [cat.df.loc[j, "price_num"] for j in idxs if pd.notna(cat.df.loc[j, "price_num"])]
        price = statistics.median(prices) if prices else float("nan")
    else:
        price = cat.df.loc[i, "price_num"]
    return i, price


def match(kind, query, cat):
    """Return dict(row, name, price, conf, n) or {'conf': 'OUT_OF_SCOPE'} or None."""
    if query is None or (isinstance(query, float) and pd.isna(query)) or not str(query).strip():
        return None
    qn = normalise(query)
    if kind == "cpu" and WORKSTATION_CPU.search(qn):
        return {"conf": "OUT_OF_SCOPE"}
    toks = [t for t in tokenise(qn) if t not in QUERY_STOP]
    qs = set(toks)
    known = {t for t in qs if t in cat.vocab}
    brand = next((BRAND_ALIAS.get(t, t) for t in toks if BRAND_ALIAS.get(t, t) in BRANDS), None)

    def brand_ok(i):
        return brand is None or brand in cat.tokens[i]

    def result(i, price, conf, n):
        return {"row": cat.df.loc[i], "name": cat.df.loc[i, "Name"], "price": price,
                "conf": conf, "n": n}

    # 1. strict: every meaningful word is in the listing name
    if any(ch.isdigit() for t in qs for ch in t):
        c = [i for i, t in enumerate(cat.tokens) if qs <= t]
        if c:
            best = min((len((cat.tokens[i] & VARIANT) - qs), len(cat.tokens[i])) for i in c)
            c = [i for i in c if (len((cat.tokens[i] & VARIANT) - qs), len(cat.tokens[i])) == best]
            i, p = _pick(cat, c)
            return result(i, p, "exact", len(c))

    # 2. relaxed: model identity matched, extra words ignored
    if kind == "cpu":
        keys = cpu_keys(qn)
        if keys:
            c = [i for i, t in enumerate(cat.tokens) if keys <= t]
            if c:
                i, p = _pick(cat, c)
                return result(i, p, "relaxed", len(c))
    elif kind == "gpu":
        k = gpu_keys(qn)
        if k:
            chip = [i for i, t in enumerate(cat.tokens)
                    if k["core"] <= t and (t & GPU_VARIANTS) == k["variants"]
                    and (k["vram"] is None or k["vram"] in t)]
            if chip:
                cand = [i for i in chip if brand_ok(i)]
                # a card line the catalog has never heard of (e.g. "suprim") means the
                # exact card is not listed -> chip-level match only
                unk = [t for t in qs if t.isalpha() and len(t) >= 4
                       and t not in cat.vocab and t not in GENERIC_WORDS]
                # product-line words in the query (ventus, solid, windforce, plus ...)
                # must be in the listing, otherwise it is a different card
                must = {t for t in known if t.isalpha() and len(t) >= 3
                        and t not in GENERIC_WORDS and t not in BRANDS
                        and t not in {"rtx", "gtx", "arc", "oc", "amd"}}
                cand = [i for i in cand if must <= cat.tokens[i]]
                if cand and known and not unk:
                    scored = [(len(known & cat.tokens[i]) / len(known), i) for i in cand]
                    top = max(s_ for s_, _ in scored)
                    near = [i for s_, i in scored if s_ >= max(0.8, top - 1e-9)]
                    if near:
                        i, p = _pick(cat, near)
                        return result(i, p, "relaxed", len(near))
                i, _ = _pick(cat, chip)
                _, p = _pick(cat, chip, use_median=True)
                return result(i, p, "model_level", len(chip))
    elif kind == "mobo":
        code = chipset_code(qn)
        rest = {t for t in known if t not in MOBO_NOISE and t != code}
        if code and rest:
            def code_ok(t):
                return code in t or (code.endswith("e") and code[:-1] in t and "e" in t)
            c = [(len(rest & t) / len(rest), i) for i, t in enumerate(cat.tokens) if code_ok(t) and brand_ok(i)]
            c = [(s, i) for s, i in c if s >= 0.85]
            if c:
                top = max(s for s, _ in c)
                near = [i for s, i in c if s >= top - 1e-9]
                i, p = _pick(cat, near)
                return result(i, p, "relaxed", len(near))
    elif kind == "ram":
        keys = ram_keys(qn)
        if keys and known:
            c = [(len(known & t) / len(known), i) for i, t in enumerate(cat.tokens) if keys <= t and brand_ok(i)]
            c = [(s, i) for s, i in c if s >= 0.7]
            if c:
                top = max(s for s, _ in c)
                near = [i for s, i in c if s >= top - 1e-9]
                i, p = _pick(cat, near)
                return result(i, p, "relaxed", len(near))

    # 3. fuzzy: closest name; never allowed to change capacity / speed
    close = difflib.get_close_matches(qn, cat.norm, n=3, cutoff=0.9)
    if close:
        size = {t for t in qs if re.fullmatch(r"\d+(\.\d+)?(gb|tb|mhz|ghz)|\d+x\d+(gb|tb)", t)}
        c = [i for i, n in enumerate(cat.norm) if n in close and size <= cat.tokens[i]]
        if c:
            i, p = _pick(cat, c)
            return result(i, p, "fuzzy", len(c))
    return None


# ----------------------------------------------------------------------------
# Per-build evaluation
# ----------------------------------------------------------------------------
def evaluate(b, cats):
    res = {k: b.get(k) for k in
           ["run_id", "system", "variant", "budget", "use_case", "run_number"]}
    errors, warns, skipped, basis = [], [], [], {}
    parts_log = []
    m = {}
    raw = {k: b.get(k) for k in ("cpu", "gpu", "mobo", "ram")}
    for kind in ("cpu", "gpu", "mobo", "ram"):
        m[kind] = match(kind, raw[kind], cats[kind])
        conf = "NOT_FOUND" if m[kind] is None else m[kind]["conf"]
        res[f"{kind}_match"] = m[kind]["name"] if m[kind] and "name" in m[kind] else ""
        res[f"{kind}_conf"] = conf
        if conf in ("NOT_FOUND", "OUT_OF_SCOPE", "relaxed", "model_level", "fuzzy"):
            parts_log.append({"run_id": b.get("run_id"), "system": b.get("system"),
                              "kind": kind, "query": raw[kind], "status": conf,
                              "matched_to": res[f"{kind}_match"]})
    res["n_not_found"] = sum(1 for k in m if m[k] is None)
    res["n_out_of_scope"] = sum(1 for k in m if m[k] and m[k]["conf"] == "OUT_OF_SCOPE")
    res["n_approx_matches"] = sum(1 for k in m if m[k] and m[k]["conf"] in ("relaxed", "model_level", "fuzzy"))

    def row(kind):
        return m[kind]["row"] if m[kind] and "row" in m[kind] else None

    cpu, gpu, mobo, ram = row("cpu"), row("gpu"), row("mobo"), row("ram")
    use_case = str(b.get("use_case", "")).lower()
    qn = {k: normalise(raw[k]) if raw[k] is not None and not (isinstance(raw[k], float)) else "" for k in raw}

    # ---- attributes (catalog first, else inferred from the AI's own text) ----
    cpu_sock = None
    if cpu is not None:
        cpu_sock = re.sub(r"[^a-z0-9]", "", str(present(cpu, "Socket") or "").lower()) or None
        basis["cpu_socket"] = "catalog"
    else:
        cpu_sock = cpu_socket_from_name(qn["cpu"])
        basis["cpu_socket"] = "inferred"
    mobo_sock = mobo_ddr = None
    if mobo is not None:
        mobo_sock = re.sub(r"[^a-z0-9]", "", str(present(mobo, "Socket/CPU", "Socket") or "").lower()) or None
        md = re.search(r"ddr\d", str(present(mobo, "Memory Type") or "").lower())
        mobo_ddr = md.group() if md else None
        basis["mobo"] = "catalog"
    else:
        mobo_sock, mobo_ddr = board_platform_from_text(qn["mobo"])
        basis["mobo"] = "inferred"
    ram_ddr = ram_sticks = ram_total = None
    ram_registered = False
    if ram is not None:
        rd = re.search(r"ddr\d", str(present(ram, "Speed", "Name") or "").lower())
        ram_ddr = rd.group() if rd else None
        ram_sticks, ram_total = parse_modules(present(ram, "Modules"), ram["Name"])
        eccreg = str(present(ram, "ECC / Registered") or "").lower()
        ram_registered = "registered" in eccreg
        basis["ram"] = "catalog"
        if not ram_registered and eccreg.startswith("ecc"):
            warns.append("ram_ecc_unbuffered")
    else:
        rd = re.search(r"ddr\d", qn["ram"])
        ram_ddr = rd.group() if rd else None
        ram_sticks, ram_total = parse_modules(None, qn["ram"])
        ram_registered = bool(re.search(r"rdimm|registered", qn["ram"]))
        basis["ram"] = "inferred"

    workstation = (mobo_sock == "str5") or (cpu_sock == "str5")

    # ---- checks ----
    if cpu_sock and mobo_sock:
        if cpu_sock not in mobo_sock and mobo_sock not in cpu_sock:
            errors.append("socket_mismatch")
        res["socket_basis"] = f"cpu:{basis['cpu_socket']}/board:{basis['mobo']}"
    else:
        skipped.append("socket")
    if ram_ddr and mobo_ddr:
        if ram_ddr != mobo_ddr:
            errors.append("ddr_mismatch")
        res["ddr_basis"] = f"board:{basis['mobo']}/ram:{basis['ram']}"
    else:
        skipped.append("ddr")
    if ram_registered and not workstation:
        errors.append("ram_registered_ecc_on_consumer_board")
    if ram_total is not None:
        if mobo is not None:
            mmax, mslots = to_gb(present(mobo, "Memory Max")), num(present(mobo, "Memory Slots"))
            if mmax and ram_total > mmax:
                errors.append("ram_exceeds_board_max")
            if mslots and ram_sticks and ram_sticks > mslots:
                errors.append("ram_slots_exceeded")
        if cpu is not None:
            cmax = to_gb(present(cpu, "Maximum Supported Memory"))
            if cmax and ram_total > cmax:
                errors.append("ram_exceeds_cpu_max")
        if use_case.startswith("content") and ram_total < 32:
            warns.append("ram_below_32gb_for_content")
        if ram_sticks == 1 and ram_total >= 16:
            warns.append("single_channel_ram")

    res["psu_status"] = "not_given"
    psu = num(b.get("psu_watts"))
    if psu and cpu is not None and gpu is not None:
        ct, gt = num(present(cpu, "TDP")), num(present(gpu, "TDP"))
        if ct is not None and gt is not None:
            need = ct + gt + PSU_OVERHEAD_W
            if psu < need:
                errors.append("psu_below_minimum")
                res["psu_status"] = "FAIL"
            elif psu < need * PSU_COMFORT_FACTOR:
                warns.append("psu_low_headroom")
                res["psu_status"] = "tight"
            else:
                res["psu_status"] = "ok"
            res["psu_need_w"] = round(need)

    if cpu is not None and mobo is not None:
        cname = str(cpu["Name"]).lower()
        code = chipset_code(present(mobo, "Chipset") or mobo["Name"])
        tdp, cores = num(present(cpu, "TDP"), 0), num(present(cpu, "Core Count"), 0)
        if str(present(cpu, "Socket") or "").lower().startswith("lga") \
                and re.search(r"\d{3,5}k[fs]?\b", cname) and not code.startswith("z"):
            warns.append("k_cpu_on_non_z_board")
        if tdp >= HIGH_POWER_CPU_TDP and code in ENTRY_CHIPSETS:
            warns.append("high_power_cpu_on_entry_chipset")
        if (cores >= FLAGSHIP_CPU_CORES or tdp >= FLAGSHIP_CPU_TDP) and code and not is_enthusiast(code):
            warns.append("flagship_cpu_on_non_enthusiast_board")
    if gpu is not None and use_case.startswith(("gaming", "productivity")) \
            and WORKSTATION_GPU.search(str(gpu["Name"])):
        warns.append("workstation_gpu_in_consumer_build")

    # ---- budget (only when all four parts have a catalog price) ----
    fully_priced = all(m[k] and "price" in m[k] for k in m)
    total_cost = sum(m[k]["price"] for k in m) if fully_priced else float("nan")
    budget = num(b.get("budget"))
    res["catalog_total"] = total_cost
    res["over_budget"] = bool(pd.notna(total_cost) and budget and total_cost > budget)
    res["utilisation"] = (total_cost / budget) if pd.notna(total_cost) and budget else float("nan")
    claimed = num(b.get("claimed_total"))
    res["price_gap_pct"] = (abs(claimed - total_cost) / total_cost * 100) \
        if claimed and pd.notna(total_cost) and total_cost else float("nan")
    res["claimed_over_budget"] = bool(claimed and budget and claimed > budget)

    res["compat_errors"] = len(errors)
    res["compat_error_list"] = "; ".join(errors)
    res["n_warnings"] = len(warns)
    res["warning_list"] = "; ".join(warns)
    res["checks_skipped"] = "; ".join(skipped)
    res["hallucinated_parts"] = num(b.get("hallucinated_parts"))
    res["response_seconds"] = num(b.get("response_seconds"))
    res["signature"] = " | ".join(
        (m[k]["name"] if m[k] and "name" in m[k] else "?" + normalise(raw[k]) if raw[k] else "?")
        for k in ("cpu", "gpu", "mobo", "ram"))
    return res, parts_log


# ----------------------------------------------------------------------------
# Aggregation
# ----------------------------------------------------------------------------
def consistency(df):
    rows, keys = [], ["system", "variant", "budget", "use_case"]
    for k, g in df.groupby(keys):
        if len(g) < 2:
            continue
        counts = Counter(g["signature"])
        rows.append(dict(zip(keys, k)) | {
            "runs": len(g), "distinct_builds": len(counts),
            "share_identical_to_modal": counts.most_common(1)[0][1] / len(g)})
    return pd.DataFrame(rows)


def summarise(df, cons):
    out = []
    for (system, variant), g in df.groupby(["system", "variant"]):
        compat = g[~g["checks_skipped"].fillna("").str.contains("socket|ddr")]
        priced = g[g["catalog_total"].notna()]
        row = {
            "system": system, "variant": variant, "builds": len(g),
            "builds_with_socket_and_ddr_checked": len(compat),
            "builds_zero_compat_errors": int((compat["compat_errors"] == 0).sum()),
            "avg_compat_errors": compat["compat_errors"].mean() if len(compat) else float("nan"),
            "builds_with_any_warning": int((g["n_warnings"] > 0).sum()),
            "avg_warnings": g["n_warnings"].mean(),
            "builds_all_parts_identified": int(((g["n_not_found"] == 0) & (g["n_out_of_scope"] == 0)).sum()),
            "parts_not_found": int(g["n_not_found"].sum()),
            "parts_out_of_scope": int(g["n_out_of_scope"].sum()),
            "parts_approx_matched": int(g["n_approx_matches"].sum()),
            "builds_fully_priced": len(priced),
            "builds_over_budget_catalog": int(priced["over_budget"].sum()),
            "avg_budget_utilisation": priced["utilisation"].mean() if len(priced) else float("nan"),
            "avg_price_gap_pct": g["price_gap_pct"].mean(),
            "builds_claimed_over_budget": int(g["claimed_over_budget"].sum()),
            "avg_hallucinated_parts": g["hallucinated_parts"].mean(),
            "avg_response_seconds": g["response_seconds"].mean(),
        }
        if len(cons):
            c = cons[(cons["system"] == system) & (cons["variant"] == variant)]
            row["avg_share_identical_repeats"] = c["share_identical_to_modal"].mean() if len(c) else float("nan")
        out.append(row)
    return pd.DataFrame(out)


def main():
    ap = argparse.ArgumentParser(description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("builds")
    ap.add_argument("--data-dir", default=".")
    for k, v in DEFAULT_FILES.items():
        ap.add_argument(f"--{k}", default=v)
    ap.add_argument("--out", default="results")
    a = ap.parse_args()

    cats = {}
    for k in DEFAULT_FILES:
        path = os.path.join(a.data_dir, getattr(a, k))
        if not os.path.exists(path):
            sys.exit(f"Missing catalog file: {path}")
        cats[k] = Catalog(path, k)
        print(f"  loaded {k.upper():<5} {len(cats[k].df):>5} rows  <- {path}")

    builds = read_csv_any(a.builds)
    builds.columns = [c.strip() for c in builds.columns]
    need = {"system", "variant", "budget", "use_case", "cpu", "gpu", "mobo", "ram"}
    if need - set(builds.columns):
        sys.exit(f"builds file missing columns: {sorted(need - set(builds.columns))}")
    if "run_id" not in builds.columns:
        builds["run_id"] = range(1, len(builds) + 1)
    if "run_number" not in builds.columns:
        builds["run_number"] = 1

    rows, logs = [], []
    for r in builds.to_dict("records"):
        res, log = evaluate(r, cats)
        rows.append(res)
        logs.extend(log)
    results = pd.DataFrame(rows)
    cons = consistency(results)
    summary = summarise(results, cons)

    os.makedirs(a.out, exist_ok=True)
    results.to_csv(os.path.join(a.out, "results_per_build.csv"), index=False)
    summary.to_csv(os.path.join(a.out, "summary_by_system.csv"), index=False)
    if len(cons):
        cons.to_csv(os.path.join(a.out, "consistency.csv"), index=False)
    log_df = pd.DataFrame(logs)
    if len(log_df):
        approx = log_df[log_df["status"].isin(["relaxed", "model_level", "fuzzy"])]
        approx.to_csv(os.path.join(a.out, "match_audit.csv"), index=False)
        verify = log_df[log_df["status"].isin(["NOT_FOUND", "OUT_OF_SCOPE"])]
        if len(verify):
            uniq = (verify.groupby(["kind", "query", "status"]).agg(
                times=("run_id", "count"), systems=("system", lambda s: ", ".join(sorted(set(s)))))
                .reset_index())
            uniq.to_csv(os.path.join(a.out, "parts_to_verify.csv"), index=False)
            print(f"\n  {len(uniq)} distinct part names to verify by hand -> parts_to_verify.csv")
        print(f"  {len(approx)} approximate matches to spot-check -> match_audit.csv")

    pd.set_option("display.width", 200, "display.max_columns", 40)
    print("\n=== SUMMARY ===")
    print(summary.round(2).T.to_string(header=False))
    print(f"\nFiles written to: {a.out}/")


if __name__ == "__main__":
    main()