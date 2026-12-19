"""Harmonized cis-MR engine with ordered exposure-allele liftOver mapping (GRCh38 -> GRCh37).

Keys hg38ToHg19 remapping strictly by ordered (chrom, pos, ea, oa) so every exposure instrument
retains its own strand-aware allele orientation across all GRCh38/GRCh37 outcomes and 1000G EUR dosages.
"""
from collections import Counter, defaultdict
import csv
import gzip
import hashlib
import math
import pickle
import sys
from pathlib import Path

import os
ROOT = Path(os.environ.get("PQTL_ROOT", str(Path(__file__).resolve().parents[1])))
OUT2 = ROOT / "outputs"
WORK2 = ROOT / "work"
WORK4 = ROOT / "work"
OUT7 = ROOT / "outputs"
WORK7 = OUT7 / "work"
TAB7 = OUT7 / "tables"
ZEN7 = TAB7 / "Zenodo_Archive"
LOCK7 = OUT7 / "manuscript_lock"
for d in (WORK7, TAB7, ZEN7, LOCK7):
    d.mkdir(parents=True, exist_ok=True)

sys.path[:0] = [
    str(WORK2),
    str(ROOT / "work" / "step2a"),
    str(ROOT / "work" / "step2a" / "pydeps"),
    str(ROOT / "work" / "stage3" / "pydeps"),
]

import numpy as np
from pyliftover import LiftOver
from scipy.stats import chi2, norm, t
import input_data as idata
import mr as legacy

SEED = 2026
LD_MODES = ((0.01, "MAIN"), (0.001, "STRICT_SENSITIVITY"), (0.10, "GENERALIZED_IVW"))
EBMD = "Chai_eBMD"
MORRIS = "Morris_UKB_original"
NEW_CASES = {
    "ST19_FRACT_FEMUR": (13567, 474493),
    "ST19_FRACT_LUMBAR_SPINE_PELVIS": (10032, 479948),
}
ALL_CASES = {**idata.CASES, **NEW_CASES}
idata.CASES.update(NEW_CASES)
BUILD38 = set(idata.BUILD38) | {"ST19_FRACT_FEMUR", "ST19_FRACT_LUMBAR_SPINE_PELVIS"}
DXA = tuple(idata.DXA)
FRACTURES = (
    "Morris_UKB_original",
    "ST19_FRACT_FEMUR",
    "ST19_FRACT_LUMBAR_SPINE_PELVIS",
    "OSTEOPOROSIS_FRACTURE_FG",
    "ST19_FRACT_FOREA",
    "Nethander_forearm",
)
ALL_OUTCOMES = (
    "Chai_eBMD",
    *DXA,
    *FRACTURES,
    "M13_OSTEOPOROSIS",
    *idata.NEG,
    *idata.THYROID,
)


def overlap_3class(platform, outcome):
    if platform == "Ferkingstad":
        if outcome in (
            EBMD, "Zheng_FN_DXA", "Zheng_LS_DXA", "Zheng_FA_DXA",
            MORRIS, "ST19_FRACT_FEMUR", "ST19_FRACT_LUMBAR_SPINE_PELVIS",
            "ST19_FRACT_FOREA", "OSTEOPOROSIS_FRACTURE_FG", "M13_OSTEOPOROSIS",
            "K11_APPENDACUT", "H8_CERUMEN", "E4_HYTHY_AI_STRICT",
        ):
            return "Confirmed_Independent"
        return "Partial_or_Unresolved_Overlap"
    elif platform == "Sun":
        if outcome in (
            "Zheng_FN_DXA", "Zheng_LS_DXA", "Zheng_FA_DXA",
            "ST19_FRACT_FEMUR", "ST19_FRACT_LUMBAR_SPINE_PELVIS",
            "ST19_FRACT_FOREA", "OSTEOPOROSIS_FRACTURE_FG", "M13_OSTEOPOROSIS",
            "K11_APPENDACUT", "H8_CERUMEN", "E4_HYTHY_AI_STRICT",
        ):
            return "Confirmed_Independent"
        if outcome in (EBMD, MORRIS, "Miao_FN_DXA", "Miao_LS_DXA", "Miao_TB_DXA", "Nethander_forearm"):
            return "Direct_UKB_Overlap"
        return "Partial_or_Unresolved_Overlap"
    return "Partial_or_Unresolved_Overlap"


def overlap_v2_style(platform, key):
    if key in (EBMD, MORRIS, "Nethander_forearm"):
        return "UKB_OVERLAP" if platform == "Sun" else "SOURCE_INDEPENDENT"
    if key.startswith("Miao"):
        return "UKB_OVERLAP_OR_GEFOS_REUSE" if platform == "Sun" else "GEFOS_OVERLAP_UNRESOLVED"
    if key == "Medina_TB_original":
        return "MULTI_ANCESTRY_COHORT_OVERLAP_UNRESOLVED"
    if key.startswith("Zheng"):
        return "SOURCE_INDEPENDENT"
    if key.startswith("Thyroid"):
        return "UKB_OVERLAP" if platform == "Sun" else "CHECK_META_COHORTS"
    return "SOURCE_INDEPENDENT"


def normalized(genotype):
    x = np.asarray(genotype, dtype=float)
    mean = np.nanmean(x)
    x = np.nan_to_num(x - mean, nan=0.0)
    n = np.linalg.norm(x)
    return x / n if n > 0 else x


def build_ordered_remap(instruments):
    """Build ORDERED GRCh38->GRCh37 coordinate + strand-aware allele dictionary keyed by (chrom, pos, ea, oa)."""
    lift = LiftOver(str(WORK2 / "hg38ToHg19.over.chain.gz"))
    remap_ord = {}
    for xs in instruments.values():
        for v in xs:
            okey = (v.chrom, v.pos, v.ea, v.oa)
            if okey not in remap_ord:
                mapped = idata.convert(lift, v.chrom, v.pos, v.ea, v.oa)
                if mapped:
                    remap_ord[okey] = mapped
    return remap_ord


def prepare_instruments(xs, panel, remap_ord):
    """Align 1000G EUR genotype dosage strictly to THIS instrument v's own lifted (ea_19, oa_19)."""
    out, seen = [], set()
    for v in sorted(xs, key=lambda v: (-v.lp, -v.f, v.chrom, v.pos, v.rs)):
        mapped = remap_ord.get((v.chrom, v.pos, v.ea, v.oa))
        if not mapped:
            continue
        c, p, a, b = mapped  # a=v's own hg19 effect allele, b=v's own hg19 other allele
        key = c, p, idata.pair(a, b)
        if key in seen or key not in panel:
            continue
        rs, bim_a, bim_b, g = panel[key]
        if (a, b) == (bim_b, bim_a):
            signed = g
        elif (a, b) == (bim_a, bim_b):
            signed = 2.0 - g
        else:
            continue
        if not rs.startswith("rs"):
            rs = v.rs if v.rs.startswith("rs") else ""
        seen.add(key)
        out.append((v, mapped, rs, normalized(signed)))
    return out


def clump(instruments, threshold):
    chosen = []
    for row in instruments:
        if all(float(row[3] @ prior[3]) ** 2 < threshold for prior in chosen):
            chosen.append(row)
    return chosen


def harmonize(v, a, b, record):
    ra, rb, by, sy, af, rs, ny, p = record
    pal = a.translate(idata.COMP) == b
    if (a, b) == (ra, rb):
        sign = 1
    elif (b, a) == (ra, rb):
        sign = -1
    elif not pal and (a.translate(idata.COMP), b.translate(idata.COMP)) == (ra, rb):
        sign = 1
    elif not pal and (b.translate(idata.COMP), a.translate(idata.COMP)) == (ra, rb):
        sign = -1
    else:
        return None, "ALLELE_MISMATCH"
    eaf = af if sign == 1 or af is None else 1.0 - af
    if pal and (eaf is None or abs(v.freq - eaf) > 0.10 or abs(v.freq - (1.0 - eaf)) < 0.15 or abs(v.freq - 0.5) < 0.08):
        return None, "AMBIGUOUS_PALINDROME"
    if eaf is not None and abs(v.freq - eaf) > 0.20:
        return None, "EAF_DISCORDANCE"
    return (sign * by, sy, eaf, rs, ny, p), ""


def find_match(row, data, build38):
    v, mapped, rs, _ = row
    # CRITICAL FIX: mapped holds v's OWN lifted (c, p19, ea_19, oa_19), never another platform's order
    c, p, a, b = (v.chrom, v.pos, v.ea, v.oa) if build38 else mapped
    original = data.get((c, p, idata.pair(a, b)), [])
    complemented = data.get((c, p, idata.pair(a.translate(idata.COMP), b.translate(idata.COMP))), []) if a.translate(idata.COMP) != b else []
    candidates = list(dict.fromkeys(original + complemented))
    if len(candidates) > 1:
        exact = [x for x in candidates if rs and rs in x[5].split(",")]
        candidates = exact if exact else candidates
    if len(candidates) != 1:
        return None, "OUTCOME_DUPLICATE" if candidates else "OUTCOME_MISSING"
    return harmonize(v, a, b, candidates[0])


def normal_p(z):
    return max(np.nextafter(0.0, 1.0), float(2.0 * norm.sf(abs(z))))


def steiger(x, sx, y, sy, ny, source, outcome):
    ne = idata.N_X[source]
    label = "QUANTITATIVE_Z_APPROXIMATION"
    if outcome in ALL_CASES:
        cases, controls = ALL_CASES[outcome]
        ny = np.repeat(4.0 / (1.0 / cases + 1.0 / controls), len(x))
        label = "BINARY_EFFECTIVE_N_SENSITIVITY"
    if not np.isfinite(ny).all() or np.min(ny) <= 3:
        return {"Steiger_status": "OUTCOME_N_UNAVAILABLE"}
    rx = min(float(np.sum(x * x / (x * x + (ne - 2) * sx * sx))), 1.0 - 1e-10)
    ry = min(float(np.sum(y * y / (y * y + (ny - 2) * sy * sy))), 1.0 - 1e-10)
    ny_eff = float(np.median(ny))
    z = (np.arctanh(np.sqrt(rx)) - np.arctanh(np.sqrt(ry))) / np.sqrt(1.0 / (ne - 3) + 1.0 / (ny_eff - 3))
    return {
        "Steiger_R2_X": rx,
        "Steiger_R2_Y": ry,
        "Steiger_direction": bool(rx > ry),
        "Steiger_P": normal_p(z),
        "Steiger_status": label,
    }


def estimate(used, source, outcome, correlated, run_seed, se_factor=1.0, robust=True):
    x = np.array([q[0][0].beta for q in used])
    sx = np.array([q[0][0].se * se_factor for q in used])
    y, sy, _, _, ny, _ = np.array([q[1] for q in used], dtype=object).T
    y, sy, ny = [np.array(v, dtype=float) for v in (y, sy, ny)]
    k = len(x)
    g = np.array([q[0][3] for q in used])
    r = g @ g.T
    covariance = sy[:, None] * r * sy if correlated else np.diag(sy ** 2)
    if not np.isfinite(covariance).all() or np.linalg.cond(r if correlated else np.eye(k)) > 1e8:
        return {"Status": "LD_MATRIX_RANK_FAILURE"}
    wx = np.linalg.solve(covariance, x)
    information = float(x @ wx)
    beta = float(wx @ y / information)
    residual = y - beta * x
    q = float(residual @ np.linalg.solve(covariance, residual))
    se = float(np.sqrt(max(q / (k - 1), 1.0) / information)) if k > 1 else float(1.0 / np.sqrt(information))
    method = "Wald ratio" if k == 1 else ("Generalized signed-LD multiplicative random-effects IVW" if correlated else "Multiplicative random-effects IVW")
    p = normal_p(beta / se)
    d = {
        "Status": "ESTIMATED",
        "Method": method,
        "Beta": beta,
        "SE": se,
        "P": p,
        "CI_LB": beta - 1.959964 * se,
        "CI_UB": beta + 1.959964 * se,
        "F_min": float(np.min((x / sx) ** 2)),
        "F_mean": float(np.mean((x / sx) ** 2)),
        "N_outcome_median": float(np.median(ny)) if np.isfinite(ny).all() else "",
        "LD_max_pairwise_r2": float(np.max(np.triu(r * r, 1))) if k > 1 else 0.0,
    }
    if k > 1:
        d.update(Cochran_Q=q, Q_df=k - 1, Q_P=float(chi2.sf(q, k - 1)))
    if not correlated or k == 1:
        d.update(steiger(x, sx, y, sy, ny, source, outcome))
    else:
        d["Steiger_status"] = "CORRELATED_MULTIVARIANT_STEIGER_NOT_ASSUMED"
    if robust and k >= 3 and not correlated:
        y2 = y * np.sign(x)
        x2 = np.abs(x)
        X = np.column_stack((np.ones(k), x2))
        Xw = X / sy[:, None]
        cross = Xw.T @ Xw
        if np.linalg.matrix_rank(cross) == 2:
            ix = np.linalg.inv(cross)
            coeff = ix @ Xw.T @ (y2 / sy)
            err = np.sqrt(np.diag(ix) * max(np.sum(((y2 - X @ coeff) / sy) ** 2) / (k - 2), 1))
            d.update(
                Egger_beta=coeff[1],
                Egger_SE=err[1],
                Egger_P=float(2 * t.sf(abs(coeff[1] / err[1]), k - 2)),
                Egger_intercept=coeff[0],
                Egger_intercept_P=float(2 * t.sf(abs(coeff[0] / err[0]), k - 2)),
            )
        rng = np.random.default_rng(run_seed)
        ax = rng.normal(x2, sx, (400, k))
        by = rng.normal(y2, sy, (400, k))
        med = legacy.weighted_median(y2 / x2, (x2 / sy) ** 2)
        medse = float(np.std(legacy.weighted_median(by / ax, (ax / sy) ** 2), ddof=1))
        if medse > 0:
            d.update(Weighted_Median_beta=med, Weighted_Median_SE=medse, Weighted_Median_P=normal_p(med / medse))
    return d


def bh(rows, field, p_field="P"):
    ordered = sorted((r for r in rows if p_field in r), key=lambda r: r[p_field])
    low = 1.0
    for i in range(len(ordered) - 1, -1, -1):
        row = ordered[i]
        low = min(low, len(ordered) * row[p_field] / (i + 1))
        row[field] = low
        row[field + "_N"] = len(ordered)


def write_tsv_gz(path, rows, cols=None):
    rows = list(rows)
    if cols is None:
        cols = list(dict.fromkeys(k for r in rows for k in r))
    part = path.with_suffix(path.suffix + ".part")
    with gzip.open(part, "wt", encoding="utf-8", newline="") as f:
        w = csv.DictWriter(f, cols, delimiter="\t", extrasaction="ignore")
        w.writeheader()
        w.writerows(rows)
    part.replace(path)


def run_all_mr():
    print("=== RUNNING FIXED mr_engine ACROSS ALL 21 OUTCOMES x 3 LD MODES ===", flush=True)
    with (WORK2 / "inputs.pkl").open("rb") as f:
        assays, instruments, drops, genes, need19, need38, _old_remap = pickle.load(f)
    with (WORK2 / "iv_panel.pkl").open("rb") as f:
        panel = pickle.load(f)
    with (WORK2 / "inference.pkl").open("rb") as f:
        _, old_pool, _ = pickle.load(f)

    remap_ord = build_ordered_remap(instruments)
    print(f"[REMAP ORDERED] {len(remap_ord):,} unique (chrom, pos, ea, oa) entries built cleanly.", flush=True)

    datasets = {}
    for name in ALL_OUTCOMES:
        p = WORK4 / f"{name}.pkl" if name in NEW_CASES else WORK2 / f"{name}.pkl"
        with p.open("rb") as f:
            datasets[name] = pickle.load(f)

    used_cache = {}
    rows = []
    strata = defaultdict(list)
    ready_by_slot = {}
    for slot, (gene, uniprot) in sorted(assays.items()):
        source, key = slot
        ready = prepare_instruments(instruments.get(slot, ()), panel, remap_ord)
        ready_by_slot[slot] = ready
        for cutoff, mode in LD_MODES:
            cl = clump(ready, cutoff)
            for outcome, data in datasets.items():
                is_case = outcome in ALL_CASES
                rec = {
                    "Exposure": source,
                    "Assay": key,
                    "Gene": gene,
                    "UniProt": uniprot,
                    "Outcome": outcome,
                    "LD_Mode": mode,
                    "LD_R2_Max": cutoff,
                    "Sample_Overlap": overlap_v2_style(source, outcome),
                    "Overlap_Category": overlap_3class(source, outcome),
                    "Effect_Unit": "log OR per 1-SD rank-inverse-normal plasma protein" if is_case else "SD BMD or trait per 1-SD rank-inverse-normal plasma protein",
                    "Cis_IV_Screened": len(instruments.get(slot, ())),
                    "EUR_LD_Matched": len(ready),
                    "N_Clumped": len(cl),
                }
                if is_case:
                    rec["Outcome_cases"], rec["Outcome_controls"] = ALL_CASES[outcome]
                if outcome in ("OSTEOPOROSIS_FRACTURE_FG", "ST19_FRACT_FOREA", "ST19_FRACT_FEMUR", "ST19_FRACT_LUMBAR_SPINE_PELVIS", "M13_OSTEOPOROSIS"):
                    rec["Replication_Unit"] = "FinnGen R13; one shared external cohort"
                elif outcome == "Nethander_forearm":
                    rec["Replication_Unit"] = "Phenotype sensitivity; includes UKB and FinnGen; no independent replication count"

                matched = []
                exclusions = Counter()
                is_b38 = outcome in BUILD38
                for instr in cl:
                    val, why = find_match(instr, data, is_b38)
                    if val is not None:
                        matched.append((instr, val))
                    else:
                        exclusions[why] += 1
                rec.update(
                    N_IV=len(matched),
                    IV_rsIDs=";".join(i[0][2] for i in matched),
                    IV_Source_IDs=";".join(i[0][0].rs for i in matched),
                    Missing_RSID=sum(not i[0][2] for i in matched),
                    Harmonization_Drops=";".join(f"{k}={v}" for k, v in sorted(exclusions.items())),
                )
                if matched:
                    seed = int.from_bytes(hashlib.sha256(f"{SEED}:{source}:{key}:{mode}:{outcome}".encode()).digest()[:4], "little")
                    rec.update(estimate(matched, source, outcome, mode == "GENERALIZED_IVW", seed))
                    if rec["Status"] == "ESTIMATED":
                        used_cache[(source, key, mode, outcome)] = [(i[0], i[2], v) for i, v in matched]
                        if source == "Ferkingstad" and mode == "MAIN":
                            rec["SE_minus_8_35pct_P"] = estimate(matched, source, outcome, False, seed, 0.9165, False)["P"]
                            rec["SE_plus_8_35pct_P"] = estimate(matched, source, outcome, False, seed, 1.0835, False)["P"]
                else:
                    rec["Status"] = "NO_HARMONIZED_IV" if cl else ("NO_LD_ELIGIBLE_IV" if instruments.get(slot) else "NO_ELIGIBLE_CIS_IV")
                rows.append(rec)
                strata[(source, mode, outcome)].append(rec)

    for grp in strata.values():
        bh(grp, "FDR")

    ms_main, ms_strict, ms_gen = {}, {}, {}
    est_counts = Counter()
    for r in rows:
        if r.get("Status") == "ESTIMATED":
            est_counts[(r["Exposure"], r["Outcome"], r["LD_Mode"])] += 1
        k = (r["Exposure"], r["Assay"], r["Outcome"])
        if r["LD_Mode"] == "MAIN":
            ms_main[k] = r
        elif r["LD_Mode"] == "STRICT_SENSITIVITY":
            ms_strict[k] = r
        elif r["LD_Mode"] == "GENERALIZED_IVW":
            ms_gen[k] = r

    # Recompute source-independent pool identically to legacy rule + BH within pool
    pool_set = set()
    for k, r in ms_main.items():
        other = ms_strict[k]
        if r.get("FDR", 1) < 0.05 and r["Sample_Overlap"] == "SOURCE_INDEPENDENT" and r["Outcome"] in (EBMD, *DXA):
            if "Beta" in other and r["Beta"] * other["Beta"] > 0:
                pool_set.add(k[:2])
    assert pool_set == old_pool, f"Pool diff: {pool_set ^ old_pool}"
    for (src, mode, out), grp in strata.items():
        bh([r for r in grp if (r["Exposure"], r["Assay"]) in pool_set], "Candidate_BH")

    total_est = sum(est_counts.values())
    print(f"[MR DONE] rows={len(rows):,}, estimated={total_est:,}, pool={len(pool_set)}", flush=True)

    mr_cols = list(dict.fromkeys(k for r in rows for k in r))
    write_tsv_gz(ZEN7 / "All_MR_Estimates.tsv.gz", rows, mr_cols)

    pkg = {
        "main": ms_main,
        "strict": ms_strict,
        "gen": ms_gen,
        "est_counts": dict(est_counts),
        "pool": pool_set,
        "total_rows": len(rows),
        "total_estimated": total_est,
    }
    with (WORK7 / "mr_main_gen.pkl").open("wb") as f:
        pickle.dump(pkg, f, protocol=5)
    return pkg, assays, instruments, panel, remap_ord, used_cache


if __name__ == "__main__":
    run_all_mr()
