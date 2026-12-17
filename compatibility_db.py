"""
Structured data layer for the z/OS product compatibility matrix.

* Loads the vendor CSVs (*_compat.csv).
* Filters / matches the user's existing product versions for a chosen z/OS version.
* Builds the Excel workbook with the 8 required columns and CLICKABLE hyperlinks.

"Is product X at version Y compatible with z/OS Z" is exact tabular data, so it is
answered with pandas, never by an LLM guess.
"""

from __future__ import annotations

import glob
import io
import os
import re
from dataclasses import dataclass

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

VENDORS = ["IBM", "Broadcom", "BMC", "Rocket", "Precisely", "ASG"]
ZOS_VERSIONS = ["3.2", "3.1", "2.5"]  # versions the data covers (newest first)

CSV_COLUMNS = [
    "vendor", "product", "vrm", "zos31", "zos32", "zos25", "ptf_required", "ptf_required_31", "ptf_required_25",
    "eos_date", "latest_version", "comments", "link", "data_status", "last_checked",
]

# per z/OS version: (status column, PTF column, the previous release's status column, its label)
VER = {
    "3.2": ("zos32", "ptf_required", "zos31", "3.1"),
    "3.1": ("zos31", "ptf_required_31", "zos25", "2.5"),
    "2.5": ("zos25", "ptf_required_25", "", ""),   # oldest version covered
}

STATUS_FILL = {
    "Yes": "C6EFCE", "No": "FFC7CE", "In Progress": "FFEB9C",
    "Unverified": "D9D9D9", "N/A": "EDEDED", "Unknown": "D9D9D9",
}

# Official entry points per vendor (all were reachable when this was built).
SOURCES = [
    ("IBM", "Software Product Compatibility Reports (SPCR)", "https://www.ibm.com/software/reports/compatibility/clarity/index.html", "Per-product Detailed System Requirements incl. z/OS 3.2"),
    ("IBM", "z/OS 3.2 announcement", "https://www.ibm.com/new/announcements/ibm-z-os-3-2-unlocks-the-value-of-ibm-z17", "z/OS 3.2 overview (GA 30 Sep 2025)"),
    ("IBM", "CICS TS detailed system requirements", "https://www.ibm.com/support/pages/detailed-system-requirements-cics-ts-and-related-products", "DSR reports for CICS TS 5.5 - 6.3"),
    ("IBM", "CICS product announcements", "https://www.ibm.com/support/pages/announcements-cics-products", "CICS announcement letters"),
    ("IBM", "IBM software lifecycle (EOS dates)", "https://www.ibm.com/support/pages/lifecycle/", "Search a product to get its end-of-service date"),
    ("Broadcom", "z/OS compatibility grid (all products)", "https://ftpdocs.broadcom.com/phpdocs/0/MSPSaccount/COMPAT/zos_compat.HTML", "Y/N/In-progress per release for z/OS 3.2 and 3.1, with PTF links"),
    ("Broadcom", "How to find compatibility matrices", "https://knowledge.broadcom.com/external/article/18439/how-to-find-endevor-compatibilities-matr.html", "Knowledge article explaining the compatibility pages"),
    ("BMC", "z/OS compatibility resources", "https://www.bmc.com/support/resources/os390-and-zos-compatibilty.html", "Points to the compatibility database / PAC utility"),
    ("BMC", "BMC AMI latest release", "https://www.bmc.com/it-solutions/bmc-ami-latest-release-oct-2025.html", "What's new across the BMC AMI portfolio"),
    ("BMC", "Control-M compatibility 9.0.20", "https://docs.bmc.com/docs/controlm/9020/control-m-compatibility-for-version-9-0-20-900847337.html", "Example of a per-version BMC compatibility page"),
    ("Rocket", "Rocket Software", "https://www.rocketsoftware.com/", "Vendor home; support portal links"),
    ("Rocket", "Rocket Open Source Solutions for z/OS", "https://www.rocketsoftware.com/node/56336", "Open-source tooling on z/OS"),
    ("Rocket", "Rocket Support for Zowe", "https://www.rocketsoftware.com/node/56111", "Zowe support"),
    ("Precisely", "Ironstream now compatible with z/OS 3.2", "https://community.precisely.com/discussion/ironstream-for-ibm-z-now-compatible-with-zos-32", "Announcement, 27 Jul 2026"),
    ("Precisely", "Syncsort MFX support lifecycle", "https://www.precisely.com/support/mfx-support-lifecycle-schedule", "Versions, support tiers, minimum z/OS"),
    ("Precisely", "Syncsort MFX product support", "https://support.precisely.com/products/syncsort-mfx/", "MFX downloads and docs"),
    ("ASG", "ASG products now under Rocket (TMON datasheet)", "https://www.rocketsoftware.com/sites/default/files/resource_files/tmon-zos.pdf", "ASG/TMON now sold as Rocket TMON"),
]


STATUS_CSS = {"Yes": "#C6EFCE", "No": "#FFC7CE", "In Progress": "#FFEB9C",
              "Unverified": "#D9D9D9", "Unknown": "#D9D9D9", "N/A": "#EDEDED"}


_CONCRETE_PTF_RE = re.compile(
    r"\b(?:(?:LU|SO|RO|RI|QO|QI|TS|UI|UJ|UO|PH|OA|DT|TZ|BQU|BQM|BPJ|BQO|PG|WI|TD|TJ|TE|TN)\d{4,6}|"
    r"SDF\w+|PS\d{4}|Z7\w{4,6}|X4\w{4,6}|KA\d{5,7}|Doc\s*\d{5,7}|Bulletin\s*\d{5,7})\b",
    re.I,
)
_FIXCAT_RE = re.compile(
    r"\b(?:CA|IBM|BMC)\.(?:TargetSystem-RequiredService|TargetSystem-Exploitation|Coexistence)\.[^\s),;]+\b",
    re.I,
)
_PTF_ID_RE = _CONCRETE_PTF_RE


def extract_ptf_ids(ptf_text: str) -> str:
    """Return concrete PTF/APAR/FIXCAT IDs from a PTF requirement string."""
    s = str(ptf_text or "").strip()
    if not s or s.startswith(("No", "N/A")):
        m_opt = _CONCRETE_PTF_RE.findall(s)
        return ("Optional: " + ", ".join(dict.fromkeys(m_opt))) if m_opt else "—"
    hits = list(dict.fromkeys(_CONCRETE_PTF_RE.findall(s)))
    if hits:
        return ", ".join(hits)
    fixcats = list(dict.fromkeys(_FIXCAT_RE.findall(s)))
    if fixcats:
        return ", ".join(fixcats)
    if re.search(r"\b(?:BMC\s+)?S?PAC\b", s, re.I):
        return "BMC PAC / SPAC utility (per-product)"
    if "rocket" in s.lower():
        return "Rocket Customer Portal (login required — RS/cumulative pkg)"
    return s


def verdict(d: pd.DataFrame, version: str = "3.2") -> pd.Series:
    """One-glance answer per row for the chosen z/OS version."""
    scol, pcol, _, _ = VER[version]

    def one(r):
        s = r[scol]
        if s == "Yes":
            return "🔧 Compatible - apply PTFs" if r[pcol].startswith("Yes") else "✅ Compatible"
        if s == "No":
            return "⛔ Not compatible"
        if s == "In Progress":
            return "⏳ In progress"
        if s == "N/A":
            return "➖ N/A"
        return "❔ Unverified"
    return pd.Series([one(r) for _, r in d.iterrows()], index=d.index, dtype=object)


def style_table(out: pd.DataFrame, version: str = "3.2"):
    """Colour the compatibility, verdict and PTF cells of the on-screen table."""
    comp = out_columns(version)[3]
    ptf = "If Yes, PTF Required?"

    def c_status(v):
        return f"background-color:{STATUS_CSS[v]};color:#000;font-weight:600" if v in STATUS_CSS else ""

    def c_verdict(v):
        v = str(v)
        col = ("#FFD966" if v.startswith("🔧") else "#C6EFCE" if v.startswith("✅") else "#FFC7CE" if v.startswith("⛔")
               else "#FFEB9C" if v.startswith("⏳") else "#D9D9D9")
        return f"background-color:{col};color:#000;font-weight:600"

    def c_ptf(v):
        return "background-color:#FFD966;color:#000" if str(v).startswith("Yes") else ""

    sty = out.style
    mapper = getattr(sty, "map", None) or sty.applymap
    sty = mapper(c_status, subset=[comp])
    if "Verdict" in out.columns:
        sty = (getattr(sty, "map", None) or sty.applymap)(c_verdict, subset=["Verdict"])
    sty = (getattr(sty, "map", None) or sty.applymap)(c_ptf, subset=[ptf])
    if "PTF Number(s) / Fix IDs" in out.columns:
        sty = (getattr(sty, "map", None) or sty.applymap)(
            lambda v: "background-color:#FFF2CC;color:#000;font-weight:600" if str(v) not in ("", "—") else "",
            subset=["PTF Number(s) / Fix IDs"],
        )
    return sty


def out_columns(version: str = "3.2") -> list[str]:
    """The 8 requested columns; the compatibility header follows the chosen z/OS version."""
    return [
        "Vendor", "Product", "VRM", f"R{version} Compatible (Yes/No)", "If Yes, PTF Required?",
        "EOS Date", "Latest Version", "Comments / Links",
    ]


def norm(s: str) -> str:
    s = re.sub(r"\bpl/1\b", "pl/i", str(s), flags=re.I)
    s = re.sub(r"[^a-z0-9.]+", " ", s.lower()).strip()
    s = re.sub(r"\bmgmt\b", "management", s)
    return s


def norm_vrm(s: str) -> str:
    return re.sub(r"^[vr]\s*", "", norm(s))


_VENDOR_PREFIX_MAP = [
    (re.compile(r"\b(?:broadcom|computer\s+associates)\b|^ca(?:\s+technologies|\s+inc\.?)?$", re.I), "Broadcom"),
    (re.compile(r"\b(?:bmc|compuware)\b", re.I), "BMC"),
    (re.compile(r"\b(?:ibm|international\s+business\s+machines)\b", re.I), "IBM"),
    (re.compile(r"\brocket\b", re.I), "Rocket"),
    (re.compile(r"\b(?:precisely|syncsort)\b", re.I), "Precisely"),
    (re.compile(r"\b(?:asg|allen\s+systems)\b", re.I), "ASG"),
]


def normalize_vendor(v: str) -> str:
    """Map customer inventory vendor strings like 'Broadcom Inc.' or 'BMC Software' to canonical VENDORS."""
    s = str(v or "").strip()
    if not s:
        return ""
    for pat, canon in _VENDOR_PREFIX_MAP:
        if pat.search(s):
            return canon
    return s


def _strip_embedded_version(prod: str) -> str:
    """Strip trailing inline version tokens from inventory product names (e.g. 'IBM z/OS Connect EE V3')."""
    p = str(prod or "").strip()
    p = re.sub(r"\s+[vr]\d+(?:\.\d+)*\s*$", "", p, flags=re.I)
    p = re.sub(r"\s+\d+\.\d+(?:\.\d+)?\s*$", "", p)
    return p.strip()


def _match_vrm(part: pd.DataFrame, vr: str) -> pd.DataFrame:
    """Match VRM strings including major-only inventory versions (e.g. 'V13' -> '13.1', 'V5' -> '5.6')."""
    nv = norm_vrm(vr)
    if not nv or part.empty:
        return part
    db_vrms = part["vrm"].map(norm_vrm)
    exact = part[db_vrms == nv]
    if not exact.empty:
        return exact
    # Major-only version in inventory (e.g. V13, V5, V6, V9) -> match major.* (13.1, 5.6, 6.4, 9.4) or explicit vN label (e.g. 'V2 / V3 LTS')
    if "." not in nv and nv.isdigit():
        pref = part[db_vrms.str.match(rf"^(?:{re.escape(nv)}(?:\.|$)|.*\bv{re.escape(nv)}\b)", na=False)]
        if not pref.empty:
            return pref
    else:
        pref = part[db_vrms.str.startswith(nv, na=False)]
        if not pref.empty:
            return pref
    return part.iloc[0:0]


PRODUCT_ALIASES = {
    "cics": "cics transaction server for z os",
    "cics ts": "cics transaction server for z os",
    "cics ts for z os": "cics transaction server for z os",
    "cics transaction server": "cics transaction server for z os",
    "cics transaction server for z os": "cics transaction server for z os",
    "db2": "db2 for z os",
    "db2 for z os": "db2 for z os",
    "ims": "ims",
    "ims db mgr": "ims",
    "ims tm": "ims",
    "ims database mgr": "ims",
    "ims transaction mgr": "ims",
    "mq": "ibm mq for z os",
    "ibm mq": "ibm mq for z os",
    "cobol": "ibm enterprise cobol for z os",
    "enterprise cobol": "ibm enterprise cobol for z os",
    "enterprise cobol for z os": "ibm enterprise cobol for z os",
    "pli": "ibm enterprise pl i for z os",
    "pl i": "ibm enterprise pl i for z os",
    "pl/i": "ibm enterprise pl i for z os",
    "pl 1": "ibm enterprise pl i for z os",
    "enterprise pl i": "ibm enterprise pl i for z os",
    "enterprise pl 1 for z os": "ibm enterprise pl i for z os",
    "enterprise pl i for z os": "ibm enterprise pl i for z os",
    "enterprise pl i z os": "ibm enterprise pl i for z os",
    "zos connect": "ibm z os connect",
    "z os connect": "ibm z os connect",
    "z os connect ee": "ibm z os connect",
    "ibm z os connect ee": "ibm z os connect",
    "idz": "ibm developer for z os",
    "developer for z os": "ibm developer for z os",
    "mainview": "mainview for z os bmc ami ops monitor for z os",
    "mainview for z os": "mainview for z os bmc ami ops monitor for z os",
    "mainview for db2": "bmc ami ops monitor for db2",
    "ami ops monitor": "mainview for z os bmc ami ops monitor for z os",
    "bmc ami ops monitor for z os": "mainview for z os bmc ami ops monitor for z os",
    "control m": "control m z os agent server",
    "control-m": "control m z os agent server",
    "bmc control m for z os": "control m z os agent server",
    "control m for z os": "control m z os agent server",
    "mfx": "syncsort mfx",
    "syncsort": "syncsort mfx",
    "ironstream": "ironstream for ibm z",
    "zowe": "rocket support for zowe",
    "open appdev": "rocket open appdev for z",
    "tmon": "tmon for z os",
    "zeke": "asg zeke now rocket zeke",
    "mobius": "asg mobius now rocket mobius",
    "acf2": "acf2 for z os",
    "top secret": "top secret for z os",
    "tss": "top secret for z os",
    "endevor": "endevor scm",
    "sysview": "sysview performance management",
    "ca7": "ca 7",
    "ca1": "ca 1 tape management",
    "ca11": "ca 11",
    "mim": "mim resource sharing for z os",
    "ccs": "common components and services for z os",
    "common components": "common components and services for z os",
    "opsmvs": "ops mvs",
    "ops mvs": "ops mvs",
    "om spool": "om spool",
    "spool": "om spool",
    "view": "view deliver",
    "ca view": "view deliver",
    "deliver": "view deliver",
    "ca dads plus for cics": "dads plus",
    "ca easytrieve plus report generator": "easytrieve report generator",
    "ca netmaster network management for tcp ip": "netmaster network management",
    "ca pdsman pds library management": "pdsman for z os",
    "ca tpx session management for z os": "tpx for z os",
}


def parse_product_list(text: str) -> list[str]:
    """Split a pasted product list (newlines, commas, semicolons) and strip bullets/numbers."""
    items = []
    for raw_line in re.split(r"[\r\n;]+", str(text or "")):
        # Also split on commas only if not inside parentheses
        parts = re.split(r",\s*(?![^()]*\))", raw_line)
        for p in parts:
            cleaned = re.sub(r"^\s*(?:[-*•]|\d+[.)])\s*", "", p).strip()
            if cleaned:
                items.append(cleaned)
    return items


@dataclass
class CompatibilityDB:
    df: pd.DataFrame

    # ------------------------------------------------------------------ load
    @classmethod
    def load(cls, data_dir: str = "data") -> "CompatibilityDB":
        """Find the vendor CSVs (*_compat.csv) wherever they were uploaded.

        Looks in data_dir first, then next to the app, then anywhere below it
        (so a flat GitHub upload without a data/ folder also works). Old
        '*_sample.csv' files from earlier versions are ignored.
        """
        base = os.path.dirname(os.path.abspath(data_dir))
        roots = [os.path.abspath(data_dir), base, os.getcwd()]
        files = []
        for root in roots:
            files = sorted(glob.glob(os.path.join(root, "*_compat.csv")))
            if files:
                break
        if not files:
            files = sorted(glob.glob(os.path.join(base, "**", "*_compat.csv"), recursive=True))
        files = [f for f in files if "sample" not in os.path.basename(f).lower()]
        if not files:
            raise FileNotFoundError(
                "No vendor data files found. Put broadcom_compat.csv, ibm_compat.csv, bmc_compat.csv, "
                "rocket_compat.csv, precisely_compat.csv and asg_compat.csv in a 'data' folder next to app.py "
                f"(searched: {', '.join(roots)})."
            )
        frames = [pd.read_csv(f, dtype=str, keep_default_na=False) for f in files]
        return cls(df=cls._clean(pd.concat(frames, ignore_index=True)))

    @staticmethod
    def _clean(df: pd.DataFrame) -> pd.DataFrame:
        df = df.copy()
        for c in CSV_COLUMNS:
            if c not in df.columns:
                df[c] = ""
        df = df[CSV_COLUMNS].fillna("").astype(str)
        for c in df.columns:
            df[c] = df[c].str.strip()
        df["ptf_required_31"] = df["ptf_required_31"].replace("", "Verify")
        df["ptf_required_25"] = df["ptf_required_25"].replace("", "Verify")
        df["zos25"] = df["zos25"].replace("", "Unverified")   # no statement sourced = Unverified, never assumed
        df = df[(df["vendor"] != "") & (df["product"] != "")]
        df = df.drop_duplicates(subset=["vendor", "product", "vrm"], keep="last").reset_index(drop=True)
        df["label"] = df["vendor"] + " | " + df["product"] + " | " + df["vrm"]
        return df

    def normalize_upload(self, raw_df: pd.DataFrame, version: str = "3.2") -> pd.DataFrame:
        """Normalize uploaded CSV/XLSX (supports both raw CSV_COLUMNS and exported display columns)."""
        if raw_df is None or raw_df.empty:
            raise ValueError("Uploaded file has no rows.")
        df = raw_df.copy().fillna("").astype(str)
        scol, pcol, _, _ = VER[version]
        col_aliases = {
            "vendor": "vendor",
            "product": "product",
            "products": "product",
            "product name": "product",
            "software": "product",
            "vrm": "vrm",
            "version": "vrm",
            "release": "vrm",
            "zos32": "zos32",
            "r3.2 compatible (yes/no)": "zos32",
            "r3.2 compatible": "zos32",
            "zos31": "zos31",
            "r3.1 compatible (yes/no)": "zos31",
            "r3.1 compatible": "zos31",
            "zos25": "zos25",
            "r2.5 compatible (yes/no)": "zos25",
            "r2.5 compatible": "zos25",
            "ptf_required": "ptf_required",
            "if yes, ptf required?": pcol,
            "ptf_required_31": "ptf_required_31",
            "ptf_required_25": "ptf_required_25",
            "eos_date": "eos_date",
            "eos date": "eos_date",
            "latest_version": "latest_version",
            "latest version": "latest_version",
            "comments": "comments",
            "comments / links": "comments",
            "link": "link",
            "open link": "link",
            "vendor link": "link",
            "data_status": "data_status",
            "last_checked": "last_checked",
        }
        renamed = {}
        for c in df.columns:
            key = str(c).strip().lower()
            if key in col_aliases and col_aliases[key] not in renamed.values():
                renamed[c] = col_aliases[key]
        df = df.rename(columns=renamed)
        if "product" not in df.columns:
            raise ValueError("Uploaded file needs at least a 'Product' (or 'product') column.")
        if "vendor" not in df.columns:
            df["vendor"] = ""
        # Infer or normalize vendor names on uploaded rows
        prod_to_vendor = {norm(r["product"]): r["vendor"] for _, r in self.df.iterrows()}
        for idx, r in df.iterrows():
            p = str(r["product"]).strip()
            v = str(r["vendor"]).strip()
            if p and not v:
                df.at[idx, "vendor"] = prod_to_vendor.get(norm(p), "Custom")
            elif v:
                df.at[idx, "vendor"] = normalize_vendor(v)
        if "vrm" not in df.columns:
            df["vrm"] = "Current"
        df["vrm"] = df["vrm"].replace("", "Current")
        if scol not in df.columns:
            df[scol] = "Unverified"
        if "data_status" not in df.columns:
            df["data_status"] = "User uploaded override"
        cleaned = self._clean(df)
        if cleaned.empty:
            raise ValueError("No valid product rows found in the uploaded file.")
        return cleaned

    def merged_with(self, extra: pd.DataFrame | None) -> "CompatibilityDB":
        """New DB where rows from `extra` override matching vendor/product/VRM rows."""
        if extra is None or extra.empty:
            return self
        base = self.df.drop(columns=["label"], errors="ignore")
        return CompatibilityDB(df=self._clean(pd.concat([base, extra], ignore_index=True)))

    # --------------------------------------------------------------- filters
    def filter(self, vendors=None, status=None, ptf=None, breaking_only=False, search="",
               version: str = "3.2") -> pd.DataFrame:
        scol, pcol, prev_col, _ = VER[version]
        d = self.df
        if vendors:
            d = d[d["vendor"].isin(vendors)]
        if status:
            d = d[d[scol].isin(status)]
        if ptf == "PTF required":
            d = d[d[pcol].str.startswith("Yes")]
        elif ptf == "No PTF needed":
            d = d[d[pcol] == "No"]
        if breaking_only and prev_col:      # works on the previous release but not on this one
            d = d[(d[prev_col] == "Yes") & (d[scol] == "No")]
        if search:
            s = search.lower()
            d = d[d.apply(lambda r: s in " ".join(r.astype(str)).lower(), axis=1)]
        return d

    # ----------------------------------------------------- inventory matching
    def match_inventory(self, inv: pd.DataFrame):
        """Match an uploaded CSV/XLSX inventory (supports Vendor+Product+VRM, Product-only, or headerless lists)."""
        if inv is None or (inv.empty and len(inv.columns) == 0):
            return self.df.iloc[0:0], []

        cols = {str(c).lower().strip(): c for c in inv.columns}
        prod_col = next(
            (cols[k] for k in ("product", "products", "product name", "product_name", "software", "component", "item", "name", "tool") if k in cols),
            None,
        )
        vendor_col = next((cols[k] for k in ("vendor", "publisher", "supplier", "company") if k in cols), None)
        vrm_col = next((cols[k] for k in ("vrm", "version", "release", "ver", "level") if k in cols), None)

        # Product-only or headerless sheet fallback: extract product lines and use smart product-list matcher
        if prod_col is None or vendor_col is None or vrm_col is None:
            queries = []
            if prod_col is not None:
                for _, r in inv.iterrows():
                    parts = [
                        normalize_vendor(str(r[vendor_col]).strip()) if vendor_col else "",
                        str(r[prod_col]).strip(),
                        str(r[vrm_col]).strip() if vrm_col else "",
                    ]
                    q = " ".join(x for x in parts if x and x.lower() != "nan")
                    if q:
                        queries.append(q)
            else:
                # Headerless or unknown header name: take first column, including header cell if it isn't generic
                first_col = inv.columns[0]
                hdr = str(first_col).strip()
                if hdr and hdr.lower() not in ("unnamed: 0", "0", "column1", "col1", "list", "inventory"):
                    queries.append(hdr)
                for val in inv[first_col].tolist():
                    s = str(val).strip()
                    if s and s.lower() != "nan":
                        queries.append(s)
            matched, misses, _ = self.match_product_list("\n".join(queries))
            return matched, misses

        hits, misses = [], []
        for _, r in inv.iterrows():
            raw_v = str(r[vendor_col]).strip()
            v = normalize_vendor(raw_v)
            p = str(r[prod_col]).strip()
            vr = str(r[vrm_col]).strip()
            if not p or p.lower() == "nan":
                continue
            if not v or not vr or v.lower() == "nan" or vr.lower() == "nan":
                q = " | ".join(x for x in (v, p, vr) if x and x.lower() != "nan") if (v and vr) else " ".join(
                    x for x in (v, p, vr) if x and x.lower() != "nan"
                )
                m_sub, miss_sub, _ = self.match_product_list(q)
                if not m_sub.empty:
                    hits.append(m_sub)
                misses.extend(miss_sub)
                continue

            if v not in VENDORS:
                misses.append(f"{raw_v} | {p} | {vr}: vendor not in tracked 6-vendor catalog (IBM, Broadcom, BMC, Rocket, Precisely, ASG)")
                continue

            part = self._find_product_candidates(p, v)
            if part.empty:
                misses.append(f"{raw_v} | {p} | {vr}: product not in the database - check the vendor link")
                continue

            m = _match_vrm(part, vr)
            if m.empty:
                known = ", ".join(sorted(part["vrm"].unique()))
                misses.append(f"{raw_v} | {p} | {vr}: VRM not in the database (known: {known})")
            else:
                hits.append(m)
        matched = (
            pd.concat(hits, ignore_index=True).drop_duplicates(subset=["vendor", "product", "vrm"])
            if hits else self.df.iloc[0:0]
        )
        return matched, misses

    def _find_product_candidates(self, q_prod: str, q_vendor: str = "") -> pd.DataFrame:
        """Find matching catalog rows for a product query using aliases, prefix stripping, and token matching."""
        raw_clean = _strip_embedded_version(q_prod)
        base_qn = norm(q_prod)
        clean_qn = norm(raw_clean)
        if not base_qn:
            return self.df.iloc[0:0]

        # Do not match bare base OS string ("z/OS") against "for z/OS" middleware products
        if clean_qn in ("z os", "zos", "ibm z os"):
            return self.df.iloc[0:0]

        if q_vendor == "Rocket":
            pool = self.df[self.df["vendor"].isin(["Rocket", "ASG"])]
        elif q_vendor:
            pool = self.df[self.df["vendor"] == q_vendor]
        else:
            pool = self.df
        if pool.empty:
            return pool

        variants = []
        for s in (base_qn, clean_qn):
            if s and s not in variants:
                variants.append(s)
            # Strip trailing "for z os" / "for z" / "z os" variant for secondary checks later
            no_zos = re.sub(r"\s+(?:for\s+)?z(?:\s+os|\s+series)?$", "", s).strip()
            if no_zos and no_zos not in ("z", "os"):
                if no_zos not in variants:
                    variants.append(no_zos)
            # Strip leading CA / BMC brand prefixes (keeping CA 1, CA 7, CA 11 intact)
            if s.startswith("ca ") and not re.match(r"^ca\s+\d", s):
                stripped = s[3:].strip()
                if stripped and stripped not in variants:
                    variants.append(stripped)
            if s.startswith("bmc "):
                stripped = s[4:].strip()
                if stripped and stripped not in variants:
                    variants.append(stripped)

        expanded = []
        for s in variants:
            s_space = s.replace(".", " ").strip()
            alias = PRODUCT_ALIASES.get(s) or PRODUCT_ALIASES.get(s_space)
            if alias and alias not in expanded:
                expanded.append(alias)
            if s not in expanded:
                expanded.append(s)

        pn = pool["product"].map(norm)
        # 1. Exact normalized match
        for cand in expanded:
            hit = pool[pn == cand]
            if not hit.empty:
                return hit

        # 2. Substring match on explicit product names / aliases (skip overly broad <=3-char forms)
        for cand in expanded:
            if len(cand) < 3:
                continue
            hit = pool[pn.str.contains(re.escape(cand), na=False)]
            if not hit.empty:
                return hit

        # 3. Significant-token matching inside vendor pool when vendor is known or query has multiple words
        stop_words = {"for", "of", "and", "on", "the", "in", "to", "with", "z", "os", "zos", "mvs", "ee", "ca", "bmc", "ibm", "rocket"}
        for cand in (clean_qn, expanded[0]):
            sig_tokens = [t for t in cand.replace(".", " ").split() if len(t) >= 2 and t not in stop_words]
            if sig_tokens and (len(sig_tokens) >= 2 or not q_vendor):
                mask = pool.apply(
                    lambda r: all(t in norm(f"{r['vendor']} {r['product']}").replace(".", " ").split() for t in sig_tokens),
                    axis=1,
                )
                hit = pool[mask]
                if not hit.empty:
                    return hit

        return self.df.iloc[0:0]

    def match_product_list(self, text: str) -> tuple[pd.DataFrame, list[str], list[dict]]:
        """Match a pasted list of product names (with or without vendor/VRM) against the matrix."""
        items = parse_product_list(text)
        if not items:
            return self.df.iloc[0:0], [], []

        vendor_map = {v.lower(): v for v in VENDORS}
        vendor_map["ca"] = "Broadcom"

        all_hits = []
        misses = []
        per_item = []

        for raw in items:
            # Handle pipe-delimited "Vendor | Product | VRM" if pasted directly
            if "|" in raw:
                segs = [s.strip() for s in raw.split("|") if s.strip()]
                canon_v = normalize_vendor(segs[0]) if segs else ""
                q_vendor = canon_v if canon_v in VENDORS else ""
                q_prod_raw = segs[1] if (q_vendor and len(segs) > 1) else (segs[0] if segs else "")
                q_vrm = segs[2] if (q_vendor and len(segs) > 2) else (segs[1] if (not q_vendor and len(segs) > 1) else "")
            else:
                q_vendor = ""
                q_vrm = ""
                work = raw.strip()
                # Check leading vendor token (keep "CA 1", "CA 7", "CA 11" intact as product names)
                m_v = re.match(r"^([A-Za-z]+)\s+(.+)$", work)
                if m_v and m_v.group(1).lower() in vendor_map:
                    if not (m_v.group(1).lower() == "ca" and re.match(r"^\d", m_v.group(2).strip())):
                        q_vendor = vendor_map[m_v.group(1).lower()]
                        work = m_v.group(2).strip()
                # Check trailing version like "13.1", "v17.0", "r16.0", "V13", "9.0.21"
                m_ver = re.match(r"^(.+?)\s+[vr]?(\d+(?:\.\d+){0,2}(?:[a-z0-9]*)?)$", work, re.I)
                if m_ver:
                    q_prod_raw, q_vrm = m_ver.group(1).strip(), m_ver.group(2).strip()
                else:
                    q_prod_raw = work

            qn = norm(q_prod_raw)
            # If the user entered only a vendor name (e.g. "BMC", "IBM", "Broadcom"), return all products for that vendor
            if qn in vendor_map and not q_vendor:
                cand = self.df[self.df["vendor"] == vendor_map[qn]]
            else:
                cand = self._find_product_candidates(q_prod_raw, q_vendor)
                # If a leading vendor token like "Rocket Zeke" or "ASG TMON" missed that vendor bucket, retry across all vendors
                if cand.empty and q_vendor:
                    cand = self._find_product_candidates(q_prod_raw, "")

            if cand.empty:
                misses.append(f"{raw}: no matching product found in database")
                continue

            note = ""
            if q_vrm:
                ver_hit = _match_vrm(cand, q_vrm)
                if not ver_hit.empty:
                    cand = ver_hit
                else:
                    known = ", ".join(cand["vrm"].unique())
                    note = f"Requested VRM `{q_vrm}` not listed; showing all tracked versions ({known})."

            all_hits.append(cand)
            per_item.append({"query": raw, "rows": cand, "note": note})

        matched = (
            pd.concat(all_hits, ignore_index=True).drop_duplicates(subset=["vendor", "product", "vrm"])
            if all_hits else self.df.iloc[0:0]
        )
        return matched, misses, per_item

    # -------------------------------------------------------------- summaries
    @staticmethod
    def summarize(d: pd.DataFrame, version: str = "3.2") -> dict:
        scol, pcol, _, _ = VER[version]
        return {
            "total": len(d),
            "yes": int((d[scol] == "Yes").sum()),
            "no": int((d[scol] == "No").sum()),
            "in_progress": int((d[scol] == "In Progress").sum()),
            "unverified": int(d[scol].isin(["Unverified", "Unknown"]).sum()),
            "ptf": int(((d[scol] == "Yes") & d[pcol].str.startswith("Yes")).sum()),
        }


# ---------------------------------------------------------------------- output
def comment_text(r: pd.Series, version: str = "3.2") -> str:
    others = [v for v in ZOS_VERSIONS if v != version]
    parts = [" ".join(f"z/OS {v}: {r[VER[v][0]]}." for v in others)]
    if r["comments"]:
        parts.append(r["comments"])
    parts.append(f"[{r['data_status']}; checked {r['last_checked']}]")
    return " ".join(parts)


def to_output(d: pd.DataFrame, with_link_column: bool = False, version: str = "3.2") -> pd.DataFrame:
    """Rows -> the 8 requested columns (optionally + a clickable 'Open link' column)."""
    cols = out_columns(version) + (["Open link"] if with_link_column else [])
    if d.empty:
        return pd.DataFrame(columns=cols)
    scol, pcol, _, _ = VER[version]
    out = pd.DataFrame({
        "Vendor": d["vendor"], "Product": d["product"], "VRM": d["vrm"],
        cols[3]: d[scol], "If Yes, PTF Required?": d[pcol],
        "EOS Date": d["eos_date"], "Latest Version": d["latest_version"],
        "Comments / Links": d.apply(
            lambda r: comment_text(r, version) + ("" if with_link_column else f" {r['link']}"), axis=1),
    })
    if with_link_column:
        out["Open link"] = d["link"]
    return out.reset_index(drop=True)


def _write_matrix_sheet(ws, d: pd.DataFrame, version: str):
    scol, pcol, _, _ = VER[version]
    ws.append(out_columns(version))
    head_fill = PatternFill("solid", fgColor="1F4E78")
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = head_fill
        c.alignment = Alignment(vertical="center", wrap_text=True)
    for _, r in d.iterrows():
        text = comment_text(r, version)
        ws.append([r["vendor"], r["product"], r["vrm"], r[scol], r[pcol],
                   r["eos_date"], r["latest_version"], text + ("\n" + r["link"] if r["link"] else "")])
        row = ws.max_row
        cell = ws.cell(row=row, column=8)
        if r["link"].lower().startswith(("http://", "https://")):
            cell.hyperlink = r["link"]          # real, clickable Excel hyperlink
            cell.font = Font(color="0563C1", underline="single")
        fill = STATUS_FILL.get(r[scol])
        if fill:
            ws.cell(row=row, column=4).fill = PatternFill("solid", fgColor=fill)
        if str(r[pcol]).startswith("Yes"):
            ws.cell(row=row, column=5).fill = PatternFill("solid", fgColor="FFD966")   # PTFs needed
        for col in range(1, 9):
            ws.cell(row=row, column=col).alignment = Alignment(wrap_text=True, vertical="top")
    for i, w in enumerate([12, 38, 12, 18, 48, 26, 16, 90], 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"
    if ws.max_row > 1:
        ws.auto_filter.ref = ws.dimensions


def build_excel(sheets: dict[str, pd.DataFrame], notes: list[str] | None = None, version: str = "3.2") -> bytes:
    """sheets: {sheet name: DataFrame in CSV_COLUMNS layout}. Adds clickable Sources and Notes sheets."""
    wb = Workbook()
    wb.remove(wb.active)
    for name, d in sheets.items():
        safe = re.sub(r"[\\/?*\[\]:]", "-", name)[:31]   # Excel forbids \ / ? * [ ] : in sheet names
        _write_matrix_sheet(wb.create_sheet(safe), d, version)

    ws = wb.create_sheet("Sources")
    ws.append(["Vendor", "Source", "Link (click to open)", "What you get"])
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1F4E78")
    for v, name, url, what in SOURCES:
        ws.append([v, name, url, what])
        cell = ws.cell(row=ws.max_row, column=3)
        cell.hyperlink = url
        cell.font = Font(color="0563C1", underline="single")
    for i, w in enumerate([12, 48, 95, 60], 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"

    ws = wb.create_sheet("Notes")
    for line in [f"z/OS version in this workbook: {version}."] + (notes or []) + [
        f"R{version} Compatible: Yes / No / In Progress (vendor says support is coming) / Unverified (no vendor statement found yet).",
        "Broadcom rows come from Broadcom's public z/OS compatibility grid. 'PTF required = Yes' means the grid shows a PTF list for that release and z/OS version.",
        "'Latest Version' for Broadcom is the highest release shown on that grid, not necessarily the newest vendor GA.",
        "EOS dates are only filled when a vendor publishes them; otherwise check the vendor lifecycle page.",
        "Always confirm against the live vendor page before production changes.",
    ]:
        ws.append([line])
    ws.column_dimensions["A"].width = 150
    for row in ws.iter_rows():
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
