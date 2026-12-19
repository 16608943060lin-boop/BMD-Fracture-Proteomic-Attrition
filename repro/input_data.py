"""Raw summary-statistic and 1000 Genomes access for Stage R1."""
from collections import defaultdict
from concurrent.futures import ProcessPoolExecutor
from pathlib import Path
import gzip
import json
import math
import pickle
import sys

WORK = Path(__file__).resolve().parent
OUT = WORK.parent
ROOT = OUT.parent
OLD = ROOT / "work" / "step2a"
sys.path[:0] = [str(OLD), str(OLD / "pydeps")]
import numpy as np
from pyliftover import LiftOver
import mr as legacy

# Keep the legacy sources read-only. Only the diagnostic file from get_iv is redirected.
legacy.PROBE = WORK
AB = set("ACGT")
COMP = str.maketrans("ACGT", "TGCA")
PANEL = OLD / "data" / "EUR_LDSC"
N_X = {"Ferkingstad": 35559, "Sun": 34557}
CONTROLS = tuple(legacy.CONTROLS)
SEED = 2026
CASES = {
    "Morris_UKB_original": (53184, 373611), "Nethander_forearm": (50471, 969623),
    "OSTEOPOROSIS_FRACTURE_FG": (2808, 368412), "ST19_FRACT_FOREA": (29793, 460250),
    "M13_OSTEOPOROSIS": (11704, 471012), "K11_APPENDACUT": (39702, 457423),
    "H8_CERUMEN": (3996, 484002), "E4_HYTHY_AI_STRICT": (56098, 358456),
}
DEFAULT_N = {"Chai_eBMD":448010,"Zheng_FN_DXA":32735,"Zheng_LS_DXA":28498,"Zheng_FA_DXA":8143,
             "Miao_FN_DXA":79940,"Miao_LS_DXA":79071,"Miao_TB_DXA":117015,
             "Medina_TB_original":66628,"Thyroid_TSH":482873,"Thyroid_T4":191449}
THYROID = ("Thyroid_TSH", "Thyroid_T4", "Thyroid_hypothyroidism", "E4_HYTHY_AI_STRICT")
DXA = ("Zheng_FN_DXA","Zheng_LS_DXA","Zheng_FA_DXA","Miao_FN_DXA","Miao_LS_DXA","Miao_TB_DXA","Medina_TB_original")
FRACTURES = ("Morris_UKB_original", "OSTEOPOROSIS_FRACTURE_FG", "ST19_FRACT_FOREA", "Nethander_forearm")
NEG = ("K11_APPENDACUT","H8_CERUMEN")
OUTCOMES = ("Chai_eBMD", *DXA, *FRACTURES, "M13_OSTEOPOROSIS", *NEG)
BUILD38 = {"Chai_eBMD","Nethander_forearm","ST19_FRACT_FOREA","OSTEOPOROSIS_FRACTURE_FG",
           "M13_OSTEOPOROSIS","K11_APPENDACUT","H8_CERUMEN","E4_HYTHY_AI_STRICT"}
MANIFEST = json.loads((OUT / "r1a_verified_sources.json").read_text(encoding="utf-8"))
FILES = {r["key"]: ROOT / r["file"] for r in MANIFEST["sources"] if r.get("state") == "FULL_VERIFIED"}
FILES["Chai_eBMD"] = legacy.path_for("eBMD")
# Accept completed post-R1-A VIKING downloads only with the downloader's QC receipt.
for receipt in (OUT/"r1a_evidence").glob("VIKING_*.json"):
    if receipt.stem.endswith("_probe"):continue
    try:
        item=json.loads(receipt.read_text(encoding="utf-8"))
        if item.get("state")=="FULL_VERIFIED":
            FILES[receipt.stem]=ROOT/item["file"]
    except (ValueError,OSError,KeyError):
        continue
SCHEMAS = {
    "modern": ("chromosome","base_pair_location","effect_allele","other_allele","beta","standard_error",
               "effect_allele_frequency","rs_id","n","p_value"),
    "finn": ("#chrom","pos","alt","ref","beta","sebeta","af_alt","rsids",None,"pval"),
    "morris": ("chr","bp","allele1","allele0","logor","logor.se","a1freq","snp","n","p"),
    "zheng": ("chromosome","position","reference_allele","other_allele","beta","se","eaf","rs_number","n_samples","p-value"),
    "medina": ("markername",None,"allele1","allele2","effect","stderr","freq1",None,"n","p.value"),
}


def chromosome(value):
    value = value.removeprefix("chr")
    return "X" if value in ("23", "X") else value


def pair(a, b):
    return "".join(sorted((a, b)))


def dump(name, value):
    path = WORK / name
    temporary = path.with_suffix(path.suffix + ".part")
    with temporary.open("wb") as stream:
        pickle.dump(value, stream, protocol=5)
    temporary.replace(path)


def load(name):
    with (WORK / name).open("rb") as stream:
        return pickle.load(stream)


def convert(lift, c, p, a, b):
    mapped = lift.convert_coordinate("chr" + c, p - 1)
    if not mapped or len(mapped) != 1 or chromosome(mapped[0][0]) != c:
        return None
    _, bp, strand, _ = mapped[0]
    return c, bp + 1, a if strand == "+" else a.translate(COMP), b if strand == "+" else b.translate(COMP)


def prepare():
    if (WORK / "inputs.pkl").exists():
        return load("inputs.pkl")
    panel = {"panel": str(PANEL), "samples": 489}
    assumptions = {**panel, "cis_p": 5e-8, "F_min": 10, "cis_half_window": 500000,
                   "ld_thresholds": [0.01, 0.001, 0.1], "seed": SEED}
    (WORK / "analysis_parameters.json").write_text(json.dumps(assumptions, indent=2))
    assays, instruments, drops, genes = legacy.get_iv()
    # Avoid pickling the legacy module name as a top-level dependency for CSV consumers.
    need38 = defaultdict(set)
    need19 = defaultdict(set)
    remap = {}
    lift = LiftOver(str(WORK / "hg38ToHg19.over.chain.gz"))
    for xs in instruments.values():
        for v in xs:
            need38[v.chrom].add(v.pos)
            mapped = convert(lift, v.chrom, v.pos, v.ea, v.oa)
            if mapped:
                need19[mapped[0]].add(mapped[1])
                remap[legacy.key38(v)] = mapped
    # dbSNP report gives GRCh37 43146511 and GRCh38 42572364 only after lookup.
    result = assays, instruments, drops, genes, need19, need38, remap
    dump("inputs.pkl", result)
    print("Assays", len(assays), "with cis", len(instruments), "sites", sum(map(len, need38.values())), flush=True)
    return result


def header_map(key, words):
    cols = [x.lower() for x in words]
    schema = ("finn" if "#chrom" in cols else "morris" if key == "Morris_UKB_original" else
              "zheng" if key.startswith("Zheng") else "medina" if key == "Medina_TB_original" else "modern")
    indexes = [cols.index(n) if n in cols else None for n in SCHEMAS[schema]]
    if indexes[7] is None:
        indexes[7] = next((cols.index(s) for s in ("rsid","snp") if s in cols), None)
    return indexes, schema


def scan(key, wanted, regions=None, extra_rs=()):
    """Return both SNP alleles and beta/SE. Coordinates retain the submitted build."""
    path = FILES[key]
    hits = defaultdict(list)
    regionhits = defaultdict(list)
    region_lookup = regions or {}
    wanted = {str(c).encode(): p for c, p in wanted.items()}
    rs_bytes = {r.encode() for r in extra_rs}
    fixed = sum(CASES[key]) if key in CASES else DEFAULT_N.get(key)
    with gzip.open(path, "rb") as source:
        header = source.readline().decode().split()
        idx, schema = header_map(key, header)
        chr_i, pos_i, _, _, _, _, _, rs_i, _, _ = idx
        for line in source:
            if schema == "medina":
                lead, _, _ = line.partition(b" ")
                if b":" not in lead:
                    lead = line.split(None,1)[0]
                marker = lead.split(b":",2)
                if len(marker) != 2:
                    continue
                c, p = marker
            else:
                prefix = line.split(b"\t", max(chr_i, pos_i)+1)
                if len(prefix) <= max(chr_i,pos_i):
                    continue
                c, p = prefix[chr_i], prefix[pos_i]
            c = c.removeprefix(b"chr")
            if not rs_bytes and c not in wanted and c not in region_lookup:
                continue
            if not p.isdigit():
                continue
            bp = int(p)
            exact = bp in wanted.get(c, ())
            matches = [g for lo, hi, g in region_lookup.get(c, {}).get(bp//100000, ()) if lo <= bp <= hi]
            if not exact and not matches:
                if not rs_bytes or rs_i is None:
                    continue
                if not any(s in line for s in rs_bytes):
                    continue
            fields = line.decode("ascii", errors="replace").split()
            def cell(i):
                return fields[i] if i is not None and i < len(fields) else ""
            a, b = cell(idx[2]).upper(), cell(idx[3]).upper()
            if a not in AB or b not in AB or a==b:
                continue
            effect, se, af, n, pvalue = (legacy.nums(cell(idx[j])) for j in (4,5,6,8,9))
            if effect is None or se is None or se <= 0:
                continue
            rs = cell(rs_i)
            chr_text = c.decode()
            data = (a,b,effect,se,af,rs,n if n is not None and n>2 else fixed,pvalue)
            if exact or rs_bytes.intersection(x.encode() for x in rs.split(",")):
                hits[chr_text,bp,pair(a,b)].append(data)
            for gene in matches:
                regionhits[gene].append((chr_text,bp,*data))
    return dict(hits), dict(regionhits)


def panel_snps(keys, windows=None):
    """Read BED dosages counting BIM A2. Keys are build 37 marker triples."""
    result = {}
    ranges = windows or {}
    for c in sorted({x[0] for x in keys} | set(ranges), key=lambda x:int(x) if x.isdigit() else 100):
        stem = PANEL / f"1000G.EUR.QC.{c}"
        if not stem.with_suffix(stem.suffix+".bed").exists():
            continue
        alt = str(stem)
        n = len(Path(alt+".fam").read_text().splitlines())
        row_size = (n+3)//4
        intervals = ranges.get(c, ())
        by_chr = {x[1:] for x in keys if x[0]==c}
        with open(alt+".bim") as bim, open(alt+".bed","rb") as bed:
            assert bed.read(3)==b"\x6c\x1b\x01"
            hits = set()
            for i,line in enumerate(bim):
                _, rs, _, pos, a, b = line.split()
                bp=int(pos)
                if a not in AB or b not in AB or a==b:
                    continue
                ab=pair(a,b)
                if (bp,ab) not in by_chr and not any(lo <= bp <= hi for lo,hi in intervals):
                    continue
                k=(c,bp,ab)
                if k in hits:
                    result.pop(k,None)
                    continue
                hits.add(k)
                bed.seek(3+i*row_size)
                val=np.frombuffer(bed.read(row_size), dtype=np.uint8)
                g=np.array([0,np.nan,1,2],dtype=np.float32)[((val[:,None] >> np.array([0,2,4,6])) & 3).ravel()[:n]]
                if np.isfinite(g).sum() >= .95*n and np.nanstd(g)>0:
                    result[k]=(rs,a,b,g)
    return result


def source_job(key):
    if (WORK / f"{key}.pkl").is_file():
        return key
    *_, need19, need38, _ = load("inputs.pkl")
    data, _ = scan(key, need38 if key in BUILD38 else need19, extra_rs=("rs2062305",))
    dump(f"{key}.pkl", data)
    print(key, len(data), flush=True)
    return key


def main():
    *_, remap = prepare()
    if not (WORK / "iv_panel.pkl").exists():
        keys = {(c,p,pair(a,b)) for c,p,a,b in remap.values()}
        dump("iv_panel.pkl",panel_snps(keys))
    with ProcessPoolExecutor(max_workers=5) as pool:
        list(pool.map(source_job, (*OUTCOMES,*THYROID,*[x for x in FILES if x.startswith("VIKING")])))


if __name__ == "__main__":
    main()
