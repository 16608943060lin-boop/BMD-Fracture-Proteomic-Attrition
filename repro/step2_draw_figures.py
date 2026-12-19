"""Step 2: Render all five clean initial-submission publication figures + Source_Data.csv
from outputs_final locked tables (zero version tags, zero debug text, portable PQTL_ROOT paths).
"""
import csv
import io
import json
import math
import os
import pickle
import sys
import zipfile
from collections import defaultdict
from pathlib import Path

ROOT = Path(os.environ.get("PQTL_ROOT", str(Path(__file__).resolve().parents[2])))
OUT_F = ROOT / "outputs_final"
WORK_F = OUT_F / "work"
TAB_F = OUT_F / "tables"
FIG_F = OUT_F / "figures"
LOCK_F = OUT_F / "manuscript_lock"
FIG_F.mkdir(parents=True, exist_ok=True)

MR_PKL = Path(os.environ.get("PQTL_MR_PKL", str(ROOT / "work" / "mr_main_gen.pkl")))
AUDIT_CSV = Path(os.environ.get("PQTL_VEP_AUDIT", str(ROOT / "data" / "pav_thyroid_audit.csv")))
COLOC_CSV = Path(os.environ.get("PQTL_COLOC_CSV", str(ROOT / "data" / "coloc.csv")))
TISSUE_CSV = Path(os.environ.get("PQTL_TISSUE_CSV", str(ROOT / "data" / "tissue_limma_descriptive.csv")))
QC_CSV = Path(os.environ.get("PQTL_QC_CSV", str(ROOT / "outputs" / "step2b_cohort_qc_and_models.csv")))
SCRNA1_CSV = Path(os.environ.get("PQTL_SCRNA1_CSV", str(ROOT / "outputs" / "step2c_scrna_niche_expression.csv")))
SCRNA2_CSV = Path(os.environ.get("PQTL_SCRNA2_CSV", str(ROOT / "data" / "atlas_expression.csv")))
HPA_ZIP = Path(os.environ.get("PQTL_HPA_ZIP", str(ROOT / "work" / "step2c" / "data" / "rna_tissue_consensus.tsv.zip")))

sys.path[:0] = [
    str(ROOT / "work" / "stage3"),
    str(ROOT / "work" / "stage3" / "pydeps"),
    str(ROOT / "repro"),
    str(ROOT / "work" / "step2a"),
]

import matplotlib as mpl
mpl.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
from matplotlib import font_manager
from matplotlib.axes import Axes
from matplotlib.lines import Line2D
from matplotlib.patches import Patch, Rectangle
from matplotlib.ticker import MaxNLocator

for fp in Path(r"C:\Windows\Fonts").glob("arial*.ttf"):
    font_manager.fontManager.addfont(str(fp))

RED = "#B74339"
BLUE = "#236483"
GRAY = "#727D83"
GOLD = "#AA680D"
TEAL = "#18796D"
INK = "#172C3A"
PURPLE = "#785B89"
GRID = "#DCE5EA"

DIR_MAP = mpl.colors.LinearSegmentedColormap.from_list("clinical direction", [BLUE, "#FFFFFF", RED])
EXPR_MAP = mpl.colors.LinearSegmentedColormap.from_list("expression level", ["#F5F1E7", "#CCA94F", "#6F4F0D"])

mpl.rcParams.update({
    "font.family": "Arial",
    "font.size": 8,
    "axes.labelsize": 8.5,
    "axes.titlesize": 9.5,
    "axes.titleweight": "bold",
    "axes.spines.top": False,
    "axes.spines.right": False,
    "axes.linewidth": 0.65,
    "axes.edgecolor": GRAY,
    "axes.labelcolor": INK,
    "text.color": INK,
    "xtick.color": INK,
    "ytick.color": INK,
    "xtick.labelsize": 7.5,
    "ytick.labelsize": 7.5,
    "legend.fontsize": 7.5,
    "figure.facecolor": "white",
    "savefig.facecolor": "white",
    "pdf.fonttype": 42,
    "ps.fonttype": 42,
    "axes.unicode_minus": False,
    "figure.dpi": 120,
})
np.random.seed(2026)

NAMES = (
    "Figure1_Study_Design_and_Calibration",
    "Figure2_Attrition_DXA_and_Fracture",
    "Figure3_CrossPlatform_PAV_Coloc_and_TNFSF11",
    "Figure4_Descriptive_Tissue_and_Marrow_Niche",
    "Figure5_Attrition_Matrix_and_Curation",
)

CONTROLS = ("SOST", "TNFSF11", "TNFRSF11B", "CTSK", "LRP5", "WNT16", "PTH", "PTH1R")
BROAD = (
    "Osteolineage", "Other_MSC", "Adipogenic_stroma", "Endothelial", "Vascular_smooth_muscle",
    "Monocyte_macrophage", "Myeloid_precursor", "Granulocyte", "Dendritic", "HSPC",
    "Erythroid_megakaryocytic", "T_cells", "B_cells", "Plasma_cells",
)
LABEL = {
    "Chai_eBMD": "Heel eBMD",
    "Zheng_FN_DXA": "Zheng FN DXA [Meas]",
    "Zheng_LS_DXA": "Zheng LS DXA [Meas]",
    "Zheng_FA_DXA": "Zheng FA DXA [Meas]",
    "Miao_FN_DXA": "Miao FN POP [Imp]",
    "Miao_LS_DXA": "Miao LS POP [Imp]",
    "Miao_TB_DXA": "Miao TB POP [Imp]",
    "Medina_TB_original": "Medina TB [Multi]",
    "Morris_UKB_original": "Morris general fracture",
    "ST19_FRACT_FEMUR": "FinnGen femur (S72)",
    "ST19_FRACT_LUMBAR_SPINE_PELVIS": "FinnGen lumbar (S32)",
    "ST19_FRACT_FOREA": "FinnGen forearm",
    "OSTEOPOROSIS_FRACTURE_FG": "FinnGen M80.0/M80.4",
    "M13_OSTEOPOROSIS": "FinnGen M13 osteoporosis",
    "Nethander_forearm": "Nethander forearm",
    "Thyroid_TSH": "TSH",
    "Thyroid_T4": "Free T4",
    "Thyroid_hypothyroidism": "Hypothyroidism",
    "E4_HYTHY_AI_STRICT": "FinnGen auto. hypothyroid",
}
FRAC_SET = {"Morris_UKB_original", "ST19_FRACT_FEMUR", "ST19_FRACT_LUMBAR_SPINE_PELVIS", "ST19_FRACT_FOREA", "OSTEOPOROSIS_FRACTURE_FG", "M13_OSTEOPOROSIS", "Nethander_forearm"}
THY_SET = {"Thyroid_TSH", "Thyroid_T4", "Thyroid_hypothyroidism", "E4_HYTHY_AI_STRICT"}


def read_csv(path):
    with Path(path).open(encoding="utf-8-sig", newline="") as f:
        return list(csv.DictReader(f))


def write_csv(path, rows):
    rows = list(rows)
    cols = list(dict.fromkeys(k for r in rows for k in r))
    part = Path(path).with_suffix(".csv.part")
    with part.open("w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, cols, extrasaction="ignore")
        w.writeheader()
        w.writerows(rows)
    part.replace(path)


def num(x):
    try:
        v = float(x)
        return v if math.isfinite(v) else None
    except (ValueError, TypeError):
        return None


def stat(r, k="P", default=1.0):
    v = num(r.get(k)) if r else None
    return default if v is None else v


def show(x, d=2):
    v = num(x)
    if v is None:
        return "NA"
    if abs(v) < 1e-3 and v != 0:
        return f"{v:.1e}".replace("e-0", "e-")
    return f"{v:.{d}g}" if abs(v) < 1 else f"{v:.{d}f}"


def mark(r, p="P", q="FDR"):
    if not r:
        return ""
    if stat(r, q) < 0.05:
        return "**"
    if stat(r, p) < 0.05:
        return "*"
    return ""


def figure(size, title, subtitle):
    f = plt.figure(figsize=size)
    f.text(0.055, 0.975, title, fontsize=15, fontweight="bold", va="top")
    f.text(0.055, 0.948, subtitle, fontsize=8.5, va="top", color=GRAY)
    return f


def panel(ax, title):
    ax.set_title(title, loc="left", pad=8, fontsize=9.5)


def note(fig, s):
    fig.text(0.055, 0.012, s, fontsize=7.3, color=GRAY, va="bottom", linespacing=1.35)


def grid(ax, axis="x"):
    ax.grid(axis=axis, color=GRID, lw=0.6)
    ax.set_axisbelow(True)
    ax.tick_params(length=2, pad=3)


def rect(ax, x, y, color, label, fg=INK, fontsize=7.1):
    ax.add_patch(Rectangle((x - 0.48, y - 0.44), 0.96, 0.88, fc=color, ec="white", lw=0.6))
    if label:
        ax.text(x, y, label, ha="center", va="center", color=fg, fontsize=fontsize, linespacing=1.12)


def matrix(ax, xlabels, ylabels, angle=0):
    ax.set_xlim(-0.5, len(xlabels) - 0.5)
    ax.set_ylim(len(ylabels) - 0.5, -0.5)
    ax.set_xticks(range(len(xlabels)), xlabels)
    ax.set_yticks(range(len(ylabels)), ylabels)
    ax.tick_params(length=0)
    for sp in ax.spines.values():
        sp.set_visible(False)
    for t in ax.get_xticklabels():
        t.set_rotation(angle)
        if angle:
            t.set_ha("right")


def direction_color(r, cat="bmd"):
    b = num(r.get("Beta")) if r else None
    if b is None or not mark(r) or cat == "other":
        return GRAY
    return RED if (b < 0 if cat == "bmd" else b > 0) else BLUE


def styl_legend(fig, y=0.048):
    legend = [
        Line2D([], [], marker="o", ls="", color=c, label=t)
        for c, t in (
            (RED, "Lower bone mass / higher fracture odds"),
            (BLUE, "Higher bone mass / lower fracture odds"),
            (GRAY, "Nonsignificant / direction unassigned"),
        )
    ]
    fig.legend(handles=legend, loc="lower left", bbox_to_anchor=(0.055, y), ncol=3, frameon=False, fontsize=7.8)


def stem(fig, i, rows):
    name = NAMES[i - 1]
    write_csv(FIG_F / f"{name}_Source_Data.csv", rows)
    for ax in fig.findobj(Axes):
        for art in ax.collections:
            if art.get_rasterized():
                art.set_rasterized(False)
    fig.canvas.draw()
    renderer = fig.canvas.get_renderer()
    outside = []
    texts = list(fig.texts)
    for ax in fig.axes:
        texts.extend([ax.title, ax._left_title, ax._right_title, ax.xaxis.label, ax.yaxis.label, *ax.texts])
        for axis in (ax.xaxis, ax.yaxis):
            lo, hi = sorted(axis.get_view_interval())
            texts.extend(t.label1 for t in axis.get_major_ticks() if lo - 1e-8 <= t.get_loc() <= hi + 1e-8)
        if ax.get_legend():
            texts.extend(ax.get_legend().get_texts())
    for t in texts:
        if t.get_visible() and t.get_text():
            b = t.get_window_extent(renderer)
            if min(b.x0, b.y0) < -3 or b.x1 > fig.bbox.x1 + 3 or b.y1 > fig.bbox.y1 + 3:
                outside.append(t.get_text())
    if outside:
        raise ValueError((name, outside))
    fig.savefig(FIG_F / f"{name}.pdf", metadata={"Title": name, "CreationDate": None, "ModDate": None})
    fig.savefig(FIG_F / f"{name}.png", dpi=300)
    plt.close(fig)
    print(f"[FIGURE SAVED] {name} (source_rows={len(rows)})", flush=True)


def forest(ax, rows, labels, kind, separate=True, showlabels=True, ylab_fs=7.5, ms_pt=3.7):
    ax.axvline(0, color="#A3ADB3", lw=0.8)
    ax.set_ylim(len(labels) - 0.5, -0.6)
    ax.set_yticks(range(len(labels)), labels if showlabels else [""] * len(labels))
    ax.tick_params(axis="y", length=0, labelsize=ylab_fs)
    vals = [abs(v) for _, r in rows for k in ("CI_LB", "CI_UB") if r and (v := num(r.get(k))) is not None]
    change = separate and len(vals) > 8 and max(vals) > 3.0 * max(0.001, float(np.quantile(vals, 0.80)))
    if change:
        lin = max(0.001, float(np.quantile(vals, 0.6)))
        ax.set_xscale("symlog", linthresh=lin, linscale=0.9)
    else:
        ax.xaxis.set_major_locator(MaxNLocator(3))
    for y, r in rows:
        cat = kind if isinstance(kind, str) else kind[y]
        color = direction_color(r, cat)
        if not r or num(r.get("Beta")) is None:
            ax.plot(0.02, y, marker="x", ms=4, color=GRAY, transform=ax.get_yaxis_transform(), clip_on=False)
            continue
        b, l, h = [float(r[k]) for k in ("Beta", "CI_LB", "CI_UB")]
        overlap = r.get("Overlap_Category", "") in ("Direct_UKB_Overlap", "Partial_or_Unresolved_Overlap")
        ax.errorbar(b, y, xerr=[[b - l], [h - b]], fmt="o", ms=ms_pt, capsize=1.6, lw=0.9,
                    color=color, mfc="white" if overlap else color, zorder=3)
        if fl := mark(r):
            ax.annotate(fl, (b, y), xytext=(2, 2.3), textcoords="offset points", color=color, fontsize=6.4)
    if change:
        lo, hi = ax.get_xlim()
        ticks = [z for z in (-100, -10, -1, -0.1, -0.01, 0, 0.01, 0.1, 1, 10, 100) if lo <= z <= hi and (not z or abs(z) >= 0.60 * lin)]
        ax.set_xticks(ticks, [f"{z:g}" for z in ticks])
    grid(ax)
    return change


class FinalData:
    def __init__(self):
        self.ranks = read_csv(WORK_F / "independent_gene_matrix.csv")
        self.rank = {r["Gene"]: r for r in self.ranks}
        with MR_PKL.open("rb") as f:
            mc = pickle.load(f)
        self.ms = mc["main"]
        self.gen = mc["gen"]
        self.locked = json.loads((LOCK_F / "locked_metrics.json").read_text(encoding="utf-8"))
        self.dxa7 = read_csv(TAB_F / "dxa_concordance_all7.csv")
        self.xp_sum = read_csv(TAB_F / "cross_platform_concordance.csv")
        self.xp_pairs = read_csv(TAB_F / "cross_platform_gene_pairs.csv")
        self.neg_perm = read_csv(TAB_F / "negctrl_window_and_ld_perm.csv")
        self.phewas = read_csv(TAB_F / "metabolic_phewas_audit.csv")
        self.phewas_by_g = {}
        for pr in self.phewas:
            self.phewas_by_g[(pr["Gene"], pr["Exposure"])] = pr
            if pr["Is_Representative"] == "True":
                self.phewas_by_g.setdefault((pr["Gene"], "REP"), pr)
        self.audit = read_csv(AUDIT_CSV)
        self.coloc = read_csv(COLOC_CSV)
        self.tissue = read_csv(TISSUE_CSV)
        self.tmap = {(r["Cohort"], r["Model"], r["Gene"]): r for r in self.tissue if r["Method"] == "limma empirical Bayes"}
        self.qc = read_csv(QC_CSV)
        self.atlas = {}
        for r in read_csv(SCRNA1_CSV) + read_csv(SCRNA2_CSV):
            if r["Dataset"] == "Full_atlas" and r["Record_Type"] in ("Group", "Overall"):
                self.atlas[(r["Gene"], r["Annotation_Level"], r["Group"])] = r
        self.coloc_index = defaultdict(list)
        for r in self.coloc:
            if r.get("PP.H4") and stat(r, "p12") == 1e-5:
                self.coloc_index[r["Gene"]].append(r)

    def mr(self, g, o, assay=None):
        rk = self.rank.get(g, {})
        src, key = assay or (rk.get("Exposure", ""), rk.get("Assay", ""))
        return self.ms.get((src, key, o), {})

    def assays(self, g):
        return sorted({(s, k) for (s, k, o), r in self.ms.items() if r.get("Gene") == g and r.get("Status") == "ESTIMATED"})

    def niche(self, g):
        groups = [self.atlas.get((g, "Broad_Lineage", x), {}) for x in BROAD]
        top = max(groups, key=lambda r: stat(r, "mean_lognorm", -1))
        if not top or stat(top, "pct_expressed", 0) < 1:
            return "Peak <1% or unavailable"
        return top["Group"].replace("_", " ")


def fig1(d):
    ot_ver = d.locked["ot_data_version"]
    f = figure((13.6, 9.5), "Study design and clinical benchmark calibration",
               "Five-gate robustness and attrition framework across 170 non-control source-independent proteins and 8 calibration controls")
    gs = f.add_gridspec(2, 1, left=0.14, right=0.97, bottom=0.145, top=0.90, height_ratios=[0.98, 1.48], hspace=0.32)
    a = f.add_subplot(gs[0])
    a.axis("off")
    panel(a, "A   Five-gate stress-testing workflow (non-control discovery pool n = 170; 8 controls excluded)")
    blocks = [
        ("Molecular exposures", "deCODE SomaScan (n = 35,559)\nUKB-PPP Olink (n = 34,557)\neQTLGen blood (n <= 31,684)\nVIKING SomaScan (n = 189–200)\nUnit: per 1-SD inverse-norm protein"),
        ("Outcomes & controls", "Heel eBMD (n = 448,010)\nPrimary DXA: Measured Zheng\nSensitivity DXA: Miao POP-GWAS\nMorris 53,184 | M13 11,704\nS72 (13.6k) | S32 (10k) | M80.0/4 (2.8k)\n1-Mb & LD-r2>=0.1 neg controls"),
        ("Five genetic gates", "G1: Measured Zheng (Primary Track)\nG2: Independent Morris BH\nG3: Signed-LD (>=2 IV; 1-IV=N/A)\nG4: Steiger + stratified PAV tier\nG5: 4-trait thyroid enum screen"),
        ("Parallel context (no tier weight)", f"12 expression cohorts (28 models)\n82,742 marrow cells (12 donors)\nOpen Targets {ot_ver} (31/170 + audit)\nExternal benchmarks (EFNA1, MEPE)"),
    ]
    out = []
    for i, (h, b) in enumerate(blocks):
        x = 0.005 + i * 0.25
        a.add_patch(Rectangle((x, 0.05), 0.228, 0.85, transform=a.transAxes, fc="#F0F4F5", ec="#98A9B3", lw=0.8))
        a.text(x + 0.012, 0.86, h, transform=a.transAxes, weight="bold", va="top", fontsize=8.4)
        a.text(x + 0.012, 0.72, b, transform=a.transAxes, va="top", linespacing=1.32, fontsize=6.9)
        if i < 2:
            a.annotate("", (x + 0.246, 0.48), (x + 0.23, 0.48), xycoords="axes fraction", arrowprops={"arrowstyle": "->", "color": GRAY})
        if i == 2:
            a.plot([x + 0.245, x + 0.245], [0.08, 0.86], color=GRAY, ls=":", transform=a.transAxes)
        out.append({"Panel": "A", "Heading": h, "Data": b})

    ax = f.add_subplot(gs[1])
    panel(ax, "B   Calibration matrix across eight prespecified skeletal controls (0/8 passed all 5 gates)")
    xs = [
        "Heel eBMD\nBoth platforms",
        "Measured DXA\nZheng (3 sites)",
        "ML-Imputed DXA\nMiao (Sens)",
        "Morris\ngeneral fracture",
        "Registry S72/S32\nfemur / lumbar",
        "Transiliac\nbiopsy (n=84)",
        "Monocytes\n(n=80)",
        "Marrow\n>=1% peak",
        "Approved\nbone axis",
    ]
    matrix(ax, xs, CONTROLS)
    for y, g in enumerate(CONTROLS):
        allpairs = d.assays(g)
        groups = [
            ("Heel_eBMD", ["Chai_eBMD"], "bmd"),
            ("Measured_Zheng", ["Zheng_FN_DXA", "Zheng_LS_DXA", "Zheng_FA_DXA"], "bmd"),
            ("ML_Imputed_Miao", ["Miao_FN_DXA", "Miao_LS_DXA", "Miao_TB_DXA"], "bmd"),
            ("Morris_Fracture", ["Morris_UKB_original"], "fracture"),
            ("FinnGen_Femur_Lumbar", ["ST19_FRACT_FEMUR", "ST19_FRACT_LUMBAR_SPINE_PELVIS"], "fracture"),
        ]
        for x, (cname, olist, kind) in enumerate(groups):
            ss = [d.mr(g, o, assay=aa) for aa in allpairs for o in olist]
            avail = [z for z in ss if num(z.get("Beta")) is not None]
            best = min(avail, key=lambda z: stat(z, "P"), default={})
            if g == "SOST" and x == 1:
                best = next((z for z in avail if z["Outcome"] == "Zheng_FN_DXA"), best)
            txt = f"q {show(best.get('FDR'), 2)}{mark(best)}" if best and stat(best, "FDR") < 0.05 else (f"P {show(best.get('P'), 2)}*" if best and stat(best, "P") < 0.05 else (f"P {show(best.get('P'), 2)}" if best else "No estimate"))
            if g == "SOST" and x in (1, 2) and best:
                txt = f"FN q {show(best.get('FDR'), 2)}**"
            if best and best.get("Overlap_Category") in ("Direct_UKB_Overlap", "Partial_or_Unresolved_Overlap"):
                txt += " [U]"
            if g == "TNFSF11" and x in (0, 1, 2):
                txt += "\n(paradox)"
            col = direction_color(best, kind)
            rect(ax, x, y, col if best and mark(best) else "#EDF1F2", txt, "white" if best and mark(best) else INK, 6.7)
            out.append({"Panel": "B", "Gene": g, "Column": cname, "Outcome": best.get("Outcome", ""), "Beta": best.get("Beta", ""), "P": best.get("P", ""), "FDR": best.get("FDR", ""), "Label": txt})

        tb = [d.tmap.get(("E-MEXP-1618", "Hip_T", g), {}), d.tmap.get(("GSE56815", "Low_vs_High_Adjust_Menopause", g), {})]
        for x, z in enumerate(tb, 5):
            lbl = "Endocrine\nexcluded" if x == 5 and g == "PTH" else (f"P {show(z.get('P'), 2)}{mark(z, q='BH_genome')}" if num(z.get("P")) is not None else "No estimate")
            rect(ax, x, y, "#DFE6E9" if z and mark(z, q="BH_genome") else "#EDF1F2", lbl, INK, 6.7)
            out.append({"Panel": "B", "Gene": g, "Column": xs[x].replace("\n", " "), "P": z.get("P", ""), "Label": lbl})

        rect(ax, 7, y, "#F5F0E6", d.niche(g).replace(" ", "\n", 1), INK, 6.7)
        app = {"SOST": "Romosozumab", "TNFSF11": "Denosumab", "PTH": "PTH1R axis", "PTH1R": "Teriparatide /\nabaloparatide"}.get(g, "—")
        rect(ax, 8, y, "#E8E4DB" if app != "—" else "#EDF1F2", app, INK, 6.7)

    styl_legend(f, y=0.052)
    note(f, "Effects per 1-SD rank-inverse-normalized plasma protein. * Nominal P < 0.05. ** Proteome-wide BH q < 0.05. [U] UKB or ML-imputation/GEFOS overlap.\nTNFSF11 displays paradoxical circulating RANKL direction. FinnGen M80.0/M80.4 pathological fracture (2,808 cases) is nested inside M13_OSTEOPOROSIS.")
    stem(f, 1, out)


def fig2(d):
    f = figure((17.6, 17.5), "DXA concordance, negative-control enrichment, three-track attrition, and clinical endpoints",
               "Non-control discovery pool (n = 170), parallel attrition tracks, Leave-One-Gate-Out ablation, and measured Zheng FN/LS DXA + FinnGen M80.0/M80.4")
    gs = f.add_gridspec(3, 1, left=0.19, right=0.975, bottom=0.085, top=0.905, height_ratios=[1.62, 0.92, 2.60], hspace=0.45)
    top = gs[0].subgridspec(1, 2, width_ratios=[1.15, 1.22], wspace=0.42)

    # Panel A Left: All 7 DXA concordance
    ax = f.add_subplot(top[0])
    panel(ax, "A   Heel eBMD vs all 7 DXA datasets (Measured Zheng vs ML-imputed)")
    labels = ("All estimable", "eBMD q < 0.05")
    strata = ("all_estimable", "eBMD_FDR_lt_0.05")
    ends = ("Zheng_FN_DXA", "Zheng_LS_DXA", "Zheng_FA_DXA", "Miao_FN_DXA", "Miao_LS_DXA", "Miao_TB_DXA", "Medina_TB_original")
    keys = [(s, e) for s in ("Ferkingstad", "Sun") for e in ends]
    matrix(ax, labels, [("deCODE" if s == "Ferkingstad" else "UKB-PPP") + "  " + LABEL[e] for s, e in keys])
    ax.tick_params(axis="y", labelsize=6.9)
    out = []
    for y, (s, e) in enumerate(keys):
        for x, st in enumerate(strata):
            r = next(z for z in d.dxa7 if (z["Exposure"], z["Outcome"], z["Stratum"]) == (s, e, st))
            rate = float(r["Direction_consistent_fraction"])
            lbl = f"{rate:.0%}  r={float(r['Pearson_r']):.2f} / rho={float(r['Spearman_rho']):.2f}  n={r['N_assays']}"
            fc = EXPR_MAP(0.05 + 0.42 * rate) if e.startswith("Zheng") else ("#E5EEF2" if e.startswith("Miao") else "#EDEBF2")
            rect(ax, x, y, fc, lbl, INK, 6.8)
            out.append({"Panel": "A_DXA7", **r})
        if y in (2, 5, 6, 9, 12):
            ax.axhline(y + 0.5, color=INK if y == 6 else "#9EB0B9", lw=1.0 if y == 6 else 0.65, ls="-" if y == 6 else "--")
    dxa_leg = [
        Patch(fc=EXPR_MAP(0.32), ec="white", label="Measured DXA (Zheng, Primary)"),
        Patch(fc="#E5EEF2", ec="#AEBBC1", label="ML-imputed POP-GWAS (Miao, Sens. only)"),
        Patch(fc="#EDEBF2", ec="#AEBBC1", label="Multi-ancestry Sensitivity (Medina)"),
    ]
    ax.legend(handles=dxa_leg, loc="upper left", bbox_to_anchor=(-0.08, -0.17), ncol=3, frameon=False, fontsize=6.5)
    ax.set_xlabel("Sign agreement, Pearson r / Spearman rho, assay pairs", fontsize=7.1, labelpad=4)

    # Panel A Right: Negative controls including ALL 4 significant UKB-PPP vs cerumen contrasts!
    an = f.add_subplot(top[1])
    panel(an, "Negative-control clustering (1-Mb & LD-r2>=0.1; bootstrap MDD 6.0–11.6 pp)")
    pick_pairs = [
        ("Ferkingstad", "Morris_UKB_original", "K11_APPENDACUT", "deCODE Morris vs appendicitis"),
        ("Ferkingstad", "ST19_FRACT_FEMUR", "K11_APPENDACUT", "deCODE Femur (S72) vs appendicitis"),
        ("Ferkingstad", "ST19_FRACT_LUMBAR_SPINE_PELVIS", "K11_APPENDACUT", "deCODE Lumbar (S32) vs appendicitis"),
        ("Ferkingstad", "ST19_FRACT_FOREA", "K11_APPENDACUT", "deCODE Forearm vs appendicitis"),
        ("Ferkingstad", "Morris_UKB_original", "H8_CERUMEN", "deCODE Morris vs cerumen"),
        ("Ferkingstad", "ST19_FRACT_FEMUR", "H8_CERUMEN", "deCODE Femur (S72) vs cerumen"),
        ("Sun", "Morris_UKB_original", "K11_APPENDACUT", "UKB-PPP Morris vs appendicitis"),
        ("Sun", "Morris_UKB_original", "H8_CERUMEN", "UKB-PPP Morris vs cerumen*"),
        ("Sun", "ST19_FRACT_FEMUR", "H8_CERUMEN", "UKB-PPP Femur (S72) vs cerumen*"),
        ("Sun", "ST19_FRACT_LUMBAR_SPINE_PELVIS", "H8_CERUMEN", "UKB-PPP Lumbar (S32) vs cerumen*"),
        ("Sun", "ST19_FRACT_FOREA", "H8_CERUMEN", "UKB-PPP Forearm vs cerumen*"),
    ]
    yls = []
    for i, (src, frac, neg, ylbl) in enumerate(pick_pairs):
        rw = next(z for z in d.neg_perm if z["Clustering_Method"] == "1Mb_Genomic_Window" and z["Exposure"] == src and z["Outcome"] == frac and z["Negative_endpoint"] == neg and z["Threshold"] == "Nominal")
        rl = next(z for z in d.neg_perm if z["Clustering_Method"] == "EUR_LD_r2_ge_0.1" and z["Exposure"] == src and z["Outcome"] == frac and z["Negative_endpoint"] == neg and z["Threshold"] == "Nominal")
        yls.append(ylbl)
        v, w = float(rw["Fracture_Pass_Rate"]), float(rw["Neg_Pass_Rate"])
        an.plot([v, w], [i, i], color="#AEBBC1", lw=1.0)
        an.scatter(v, i - 0.08, s=32, c=BLUE, zorder=3)
        an.scatter(w, i + 0.08, s=26, c=GOLD, marker="s", zorder=3)
        an.text(0.228, i, f"{rw['N_Fracture_Pass_Genes']} vs {rw['N_Neg_Pass_Genes']}/{rw['N_Unique_Genes']} | win q={show(rw['Global_BH_q'], 2)} | LD q={show(rl['Global_BH_q'], 2)}", va="center", fontsize=6.5)
        out.append({"Panel": "A_NegCtrlWindow", **rw})
        out.append({"Panel": "A_NegCtrlLD01", **rl})
    an.set(yticks=range(len(yls)), yticklabels=yls, ylim=(len(yls) - 0.45, -0.55), xlim=(0, 0.72))
    an.set_xticks([0, 0.05, 0.1, 0.15, 0.2])
    an.xaxis.set_major_formatter(mpl.ticker.PercentFormatter(1))
    grid(an)
    an.legend(handles=[Line2D([], [], color=c, marker=m, ls="", label=t) for c, m, t in ((BLUE, "o", "Fracture endpoint"), (GOLD, "s", "Negative control"))],
              loc="upper left", bbox_to_anchor=(0, -0.10), ncol=2, frameon=False, fontsize=7.0)

    # Panel B: Redesigned 3-Branch Parallel Layout (NO misleading serial chain!)
    ax = f.add_subplot(gs[1])
    ax.axis("off")
    panel(ax, "B   Three-track candidate attrition architecture (starting from non-control pool n = 170; 8 controls excluded)")
    # Root box on left
    ax.add_patch(Rectangle((0.005, 0.22), 0.175, 0.58, transform=ax.transAxes, fc="#E5EFF2", ec=INK, lw=1.0))
    ax.text(0.0925, 0.65, "170 non-control genes", ha="center", va="center", weight="bold", fontsize=9.2, transform=ax.transAxes)
    ax.text(0.0925, 0.44, "168 deCODE + 2 UKB-PPP\n(CFHR2, F13B; DXA-only)\nMAIN r2<0.01 FDR<0.05 &\nSTRICT r2<0.001 same sign\n[8 controls excluded]", ha="center", va="center", fontsize=6.5, transform=ax.transAxes, linespacing=1.28)

    tracks = [
        (0.24, 0.68, 0.30, "#FCEAEA", RED,
         "Track 1 · Strict Five-Gate Conjunction",
         "0 / 170 survivors  |  0 / 8 controls\nLeave-One-Gate-Out (Table S1c):\n• Drop G5 -> PLEKHA1 (thyroid gBH=0.044)\n• Drop G3+G4 -> LRP4 (1-IV missense rs2306029)\n• 4-baseline: Conv=164 | +Coloc=6 | +noPAV=95"),
        (0.24, 0.345, 0.30, "#D8E8E4", TEAL,
         "Track 2 · Nominal Measured-DXA Exploratory",
         "Post-hoc 1-IV: RSPO3 (WHRadjBMI 2e-293)\nTier 2 (n=7; 5 eBMD-disc. + JAG1/PTHLH):\n• IBSP, CFL2, SMOC2, NID2, ADAMTSL2\n• Flagged (n=7): SPP1, HBZ, DPEP1, etc.\n• POP-GWAS only: CBL (measured DXA null)"),
        (0.24, 0.01, 0.30, "#FBE5CB", GOLD,
         "Track 3 · Unscreened & External Audits",
         "S72/S32 FDR hits (outside pool, n=5):\n• APOE (rs429358 e4), HEXIM1/2 (17q21.31),\n  GRN (AD/hypo), CD14 (BMD paradox)\nExternal UKB-PPP blind spots (Table S1d):\n• EFNA1 (forearm q=1.7e-6), MEPE (q=1.2e-3)"),
    ]
    for x0, y0, h, fc, ec, title_t, body_t in tracks:
        ax.add_patch(Rectangle((x0, y0), 0.355, h, transform=ax.transAxes, fc=fc, ec=ec, lw=0.85))
        ax.text(x0 + 0.012, y0 + h - 0.018, title_t, transform=ax.transAxes, weight="bold", va="top", fontsize=7.2, color=INK)
        ax.text(x0 + 0.012, y0 + h - 0.072, body_t, transform=ax.transAxes, va="top", fontsize=5.85, color=INK, linespacing=1.16)
        ax.annotate("", (x0 - 0.002, y0 + h / 2), (0.183, 0.51), xycoords="axes fraction",
                    arrowprops={"arrowstyle": "->", "color": ec, "lw": 1.0})

    # Compact Leave-One-Gate-Out Attrition Breakdown Box on right
    ax.add_patch(Rectangle((0.625, 0.04), 0.365, 0.90, transform=ax.transAxes, fc="#F5F7F8", ec="#98A9B3", lw=0.8))
    ax.text(0.640, 0.90, "Four-Category Attrition Partition (Table S1c)", transform=ax.transAxes, weight="bold", va="top", fontsize=7.7)
    part_txt = (
        "Discovery Pool (n = 170 non-control):\n"
        "  • No eligible cis-IV (eBMD):        1 (JAG1, LS-FDR only)\n"
        "  • Incomplete screen (<4 thyroid):   3 (AKR1C4, CASP3, LRP10)\n"
        "  • Bias / pleiotropy flagged:      112 (69 PAV, 64 thyroid, overlap)\n"
        "  • Statistically unmet (G1/G2/G3):  54 (145 eBMD 1-IV overall)\n\n"
        "Calibration Controls (n = 8, excluded from pool):\n"
        "  • No eligible cis-IV:               5 (CTSK, LRP5, WNT16, PTH, PTH1R)\n"
        "  • Missing eBMD / <4 thyroid:        1 (SOST)\n"
        "  • Bias / thyroid flagged:           2 (TNFSF11, TNFRSF11B)\n"
        "  • Statistically unmet:              0"
    )
    ax.text(0.640, 0.80, part_txt, transform=ax.transAxes, va="top", fontsize=6.45, family="DejaVu Sans Mono", linespacing=1.34)
    out.append({"Panel": "B_ThreeTrack", "Pool_Size": 170, "Controls_Excluded": 8, "Five_Gate_Survivors": 0})

    # Panel C: Clinically focused 8-column Forest Plot (INCLUDES Zheng LS DXA & FinnGen M80.0/M80.4!)
    sub = gs[2].subgridspec(1, 8, wspace=0.22)
    genes_cand = [
        "RSPO3", "LRP4", "MGP", "C9", "NQO1",
        "IBSP", "CFL2", "SMOC2", "NID2", "ADAMTSL2", "CBL",
        "SPP1", "HBZ", "DPEP1",
        "PLEKHA1", "NME4", "PTHLH",
    ]
    genes_audit = ["APOE", "HEXIM1", "GRN", "CD14"]
    genes_ctrl = ["SOST", "TNFSF11"]
    genes = [*genes_cand, *genes_audit, *genes_ctrl]
    sep1 = len(genes_cand) - 0.5
    sep2 = len(genes_cand) + len(genes_audit) - 0.5

    ylabels = []
    for g in genes:
        tag_s = {
            "RSPO3": " [Post-hoc]",
            "LRP4": " [PAV-driv]",
            "IBSP": " [T2/M13-q]",
            "CFL2": " [T2]",
            "SMOC2": " [T2]",
            "NID2": " [T2/WHR]",
            "ADAMTSL2": " [T2/S72+]",
            "CBL": " [POP-only]",
            "SPP1": " [XP-opp]",
            "PTHLH": " [FN-only]",
            "HBZ": " [LD/Frac]",
            "DPEP1": " [LD-unst]",
            "PLEKHA1": " [LS-FDR]",
            "NME4": " [LS-FDR]",
            "APOE": " [Site-FDR]",
            "HEXIM1": " [Site-FDR]",
            "GRN": " [Site-FDR]",
            "CD14": " [Paradox]",
            "SOST": " [Ctrl/U]",
            "TNFSF11": " [Ctrl/U]",
        }.get(g, "")
        ylabels.append(g + tag_s)

    forest_outs = (
        "Chai_eBMD",
        "Zheng_FN_DXA",
        "Zheng_LS_DXA",
        "Morris_UKB_original",
        "ST19_FRACT_FEMUR",
        "ST19_FRACT_LUMBAR_SPINE_PELVIS",
        "OSTEOPOROSIS_FRACTURE_FG",
        "M13_OSTEOPOROSIS",
    )
    forest_titles = (
        "Heel eBMD",
        "Zheng FN DXA\n(Primary)",
        "Zheng LS DXA\n(Secondary)",
        "Morris general\nfracture",
        "FinnGen femur\n(S72)",
        "FinnGen lumbar\n(S32)",
        "FinnGen M80.0/\nM80.4 pathol.",
        "FinnGen M13\nosteoporosis",
    )
    for i, o in enumerate(forest_outs):
        ax = f.add_subplot(sub[i])
        panel(ax, ("C   " if i == 0 else "") + forest_titles[i])
        rows = [(j, d.mr(g, o)) for j, g in enumerate(genes)]
        for hl, fc in (("SPP1", "#FCEAEA"), ("ADAMTSL2", "#FFF6E5"), ("PTHLH", "#FFF3D9"), ("HBZ", "#F0F4F5"), ("DPEP1", "#F0F4F5"), ("APOE", "#F5EEF7"), ("HEXIM1", "#F5EEF7"), ("GRN", "#F5EEF7"), ("CD14", "#F5EEF7"), ("SOST", "#E8F0F6"), ("TNFSF11", "#E8F0F6")):
            j = genes.index(hl)
            ax.axhspan(j - 0.48, j + 0.48, fc=fc, zorder=-2)
        ax.axhline(sep1, color=PURPLE, lw=1.2, ls="-", zorder=2)
        ax.axhline(sep2, color=BLUE, lw=1.2, ls="-", zorder=2)
        if i == 0:
            ax.text(-1.05, 0.25, "POOL\nCANDIDATES", ha="right", va="top", fontsize=6.0, weight="bold", color=INK, transform=ax.get_yaxis_transform(), clip_on=False)
            ax.text(-1.05, sep1 + 0.35, "SITE-FRACTURE\nAUDIT", ha="right", va="top", fontsize=6.0, weight="bold", color=PURPLE, transform=ax.get_yaxis_transform(), clip_on=False)
            ax.text(-1.05, sep2 + 0.35, "CALIBRATION\nCONTROLS", ha="right", va="top", fontsize=6.0, weight="bold", color=BLUE, transform=ax.get_yaxis_transform(), clip_on=False)
        for j, r in rows:
            out.append({"Panel": "C_Forest", "Gene": genes[j], "Outcome": o, **(r if r else {})})
        nl = forest(ax, rows, ylabels, "fracture" if o in FRAC_SET else "bmd", showlabels=(i == 0), ylab_fs=7.5, ms_pt=3.7)
        ax.set_xlabel(("log OR" if o in FRAC_SET else "beta") + (" (symlog)" if nl else ""), fontsize=7.0)

    styl_legend(f, y=0.042)
    note(f, "Effects per 1-SD rank-inverse-normalized plasma protein (LD r2 < 0.01). Open points = UKB overlap; × = unavailable. * P < 0.05; ** proteome-wide BH q < 0.05.\n*In Panel A right, UKB-PPP is FDR-significant vs impacted cerumen across 4/5 endpoints (Morris, S72, S32, forearm) yet null vs acute appendicitis. Miao POP-GWAS forest is in Table S2.")
    stem(f, 2, out)


def fig3(d):
    f = figure((14.2, 13.4), "Variant-level auditing, cross-platform agreement, and colocalization",
               "TNFSF11 allele alignment, dual-layer colocalization, exposure-defined Fmax 1:1 agreement (with Same-SNP 98/89 split), and TPST2 nullity")
    gs = f.add_gridspec(3, 1, left=0.20, right=0.97, top=0.91, bottom=0.115, height_ratios=[1.05, 1.15, 1.55], hspace=0.40)

    a = f.add_subplot(gs[0])
    panel(a, "A   rs2062305-A (TNFSF11) across protein, skeletal, and transcript studies")
    out = []
    sel = [r for r in d.audit if r["Audit_Type"] == "TNFSF11_DIRECTION"]
    order = [
        ("Sun", "TNFSF11", "", "UKB-PPP circulating RANKL"),
        ("", "TNFSF11", "VIKING_TNFSF11_GCST90442309", "VIKING circulating RANKL"),
        ("", "TNFSF11", "Chai_eBMD", "Heel eBMD"),
        ("", "TNFSF11", "Zheng_LS_DXA", "Zheng lumbar DXA"),
        ("", "TNFSF11", "Miao_LS_DXA", "Miao lumbar DXA"),
        ("", "TNFSF11", "Morris_UKB_original", "Morris fracture"),
        ("eQTLGen_Blood_mRNA", "TNFSF11", "", "eQTLGen TNFSF11"),
        ("eQTLGen_Blood_mRNA", "AKAP11", "", "eQTLGen AKAP11"),
        ("GTEx_v8_mRNA", "AKAP11", "Esophagus_Muscularis", "GTEx AKAP11 (esophageal muscle)"),
    ]
    for i, (s, g, o, lbl) in enumerate(order):
        r = next(x for x in sel if (x["Exposure"], x["Gene"], x["Outcome"]) == (s, g, o))
        z = num(r.get("Z_A"))
        est = num(r.get("Beta_A"))
        se = num(r.get("SE"))
        if z is None and se:
            z = est / se
        if z is None and stat(r) < 1:
            from scipy.stats import norm
            z = float(np.sign(est) * norm.isf(stat(r) / 2))
        a.hlines(i, min(0, z), max(0, z), color="#B8C3C7", lw=1.2)
        clr = RED if i in (2, 3, 4, 5) and stat(r) < 0.05 else GRAY
        a.scatter(z, i, color=clr, s=34, zorder=3)
        a.annotate(f"z={show(z, 3)}", (z, i), xytext=(4, 1), textcoords="offset points", fontsize=7)
        out.append({"Panel": "A_TNFSF11", **r, "Plotted_Z": z})
    a.axvline(0, color=GRAY, lw=0.65)
    a.set(yticks=range(len(order)), yticklabels=[v[3] for v in order], ylim=(len(order) - 0.5, -0.5), xlim=(-19, 7.5), xlabel="Signed association z-score for allele A")
    grid(a)

    mid = gs[1].subgridspec(1, 2, wspace=0.56, width_ratios=[1, 1.13])
    interests = ("RSPO3", "PLEKHA1", "MGP", "JAG1", "LRIG1", "TPST2", "SERPING1")
    for j, layer in enumerate(("VIKING_Protein_Exploratory", "eQTLGen_Blood_mRNA")):
        ax = f.add_subplot(mid[j])
        panel(ax, "B   VIKING protein (RSPO3 n = 199)" if j == 0 else "eQTLGen whole-blood RNA")
        groups = []
        for g in interests:
            vals = [r for r in d.coloc if r["Gene"] == g and r["Exposure_Layer"] == layer and stat(r, "p12") == 1e-5 and r["Method"] == "coloc.abf" and r.get("PP.H4")]
            if g == "RSPO3":
                pick = [r for r in vals if r["Outcome"] in ("Chai_eBMD", "Morris_UKB_original", "Nethander_forearm", "ST19_FRACT_FOREA")]
            elif g in ("PLEKHA1", "MGP", "JAG1") and any(r["Outcome"] == "Morris_UKB_original" for r in vals):
                pick = [r for r in vals if r["Outcome"] == "Morris_UKB_original"][:1]
            else:
                pick = sorted(vals, key=lambda r: -stat(r, "PP.H4", 0))[:1]
            if not pick and j == 1:
                groups.append((g, "", {}, []))
            for ab in pick:
                rs = [r for r in d.coloc if r["Gene"] == g and r["Exposure_Assay"] == ab["Exposure_Assay"] and r["Outcome"] == ab["Outcome"] and stat(r, "p12") == 1e-5 and r["Method"] == "coloc.susie"]
                if any(r["LD_Analysis"] == "LEAD_FULL_MATCHED_LD" for r in rs):
                    rs = [r for r in rs if r["LD_Analysis"] == "LEAD_FULL_MATCHED_LD"]
                groups.append((g, ab["Outcome"], ab, rs))
        ylab = []
        for y, (g, o, ab, sus) in enumerate(groups):
            ylab.append(f"{g} · {LABEL.get(o, o)}" if o else g)
            if ab:
                ax.scatter(float(ab["PP.H4"]), y - 0.12, fc="#926335", s=24)
                out.append({"Panel": "B_Coloc", **ab})
            srt = sorted(sus, key=lambda r: -stat(r, "PP.H4", 0))
            for ii, r in enumerate(srt):
                if r.get("PP.H4"):
                    ax.scatter(float(r["PP.H4"]), y + 0.12 if not ii else y + 0.28, marker="D" if not ii else "^",
                               facecolors="white" if not ii else BLUE, edgecolors=INK if not ii else BLUE, s=18 if not ii else 11)
                out.append({"Panel": "B_Coloc", **r})
            if sus and not any(r.get("PP.H4") for r in sus):
                ax.text(0.02, y + 0.16, "No credible set", va="center", fontsize=6.2, color=GRAY)
            if not ab:
                ax.text(0.03, y, "No regional estimate", va="center", fontsize=6.8, color=GRAY)
        ax.axvline(0.8, ls="--", color=GRAY, lw=0.9)
        ax.set(xlim=(-0.015, 1.04), ylim=(len(groups) - 0.48, -0.55), yticks=range(len(groups)), yticklabels=ylab, xlabel="Shared-signal posterior probability (PP.H4)")
        ax.tick_params(axis="y", labelsize=6.8)
        grid(ax)
        if j == 1:
            ax.legend(handles=[Line2D([], [], ls="", marker="o", color="#926335", label="ABF"),
                               Line2D([], [], ls="", marker="D", mfc="white", color=INK, label="CS1"),
                               Line2D([], [], ls="", marker="^", color=BLUE, label="CS2+")],
                      loc="lower right", bbox_to_anchor=(1, 1.02), frameon=False, ncol=3, fontsize=7)

    # Panel C Left: Exposure-defined Fmax 1:1 agreement on Zheng FN DXA (NO debug words!)
    bottom = gs[2].subgridspec(1, 2, wspace=0.42, width_ratios=[1.15, 1.25])
    ax_xp = f.add_subplot(bottom[0])
    panel(ax_xp, "C   Exposure-defined cross-platform agreement (Zheng FN DXA)")
    fn_pairs = [r for r in d.xp_pairs if r["Outcome"] == "Zheng_FN_DXA"]
    sig_pairs = [r for r in fn_pairs if num(r.get("deCODE_eBMD_FDR")) is not None and num(r["deCODE_eBMD_FDR"]) < 0.05]
    bg_pairs = [r for r in fn_pairs if r not in sig_pairs]
    ax_xp.axhline(0, color="#A3ADB3", lw=0.7)
    ax_xp.axvline(0, color="#A3ADB3", lw=0.7)
    ax_xp.scatter([float(r["deCODE_Beta"]) for r in bg_pairs], [float(r["UKB_Beta"]) for r in bg_pairs], s=8, color="#C5CFD4", alpha=0.65, label=f"Other Fmax-matched ({len(bg_pairs)})")
    same_sig = [r for r in sig_pairs if r["Same_Sign"] == "True"]
    opp_sig = [r for r in sig_pairs if r["Same_Sign"] == "False"]
    ax_xp.scatter([float(r["deCODE_Beta"]) for r in same_sig], [float(r["UKB_Beta"]) for r in same_sig], s=26, color=BLUE, alpha=0.85, label=f"deCODE eBMD FDR<0.05 same ({len(same_sig)})")
    ax_xp.scatter([float(r["deCODE_Beta"]) for r in opp_sig], [float(r["UKB_Beta"]) for r in opp_sig], s=34, color=RED, marker="D", zorder=4, label=f"deCODE eBMD FDR<0.05 opposite ({len(opp_sig)})")

    for r in opp_sig:
        gx, gy = float(r["deCODE_Beta"]), float(r["UKB_Beta"])
        if r["Gene"] in ("SPP1", "ANGPTL4", "OSMR", "QPCT"):
            off = {"SPP1": (16, 22), "ANGPTL4": (18, -14), "OSMR": (-16, 16), "QPCT": (-18, -14)}[r["Gene"]]
            lbl = "SPP1\n(opposite)" if r["Gene"] == "SPP1" else r["Gene"]
            ax_xp.annotate(lbl, (gx, gy), xytext=off, textcoords="offset points",
                           ha="left" if off[0] > 0 else "right", va="center",
                           fontsize=6.6, color=RED if r["Gene"] == "SPP1" else INK,
                           weight="bold" if r["Gene"] == "SPP1" else "normal",
                           arrowprops=dict(arrowstyle="-", color=RED if r["Gene"] == "SPP1" else GRAY, lw=0.5))
    for r in same_sig:
        if r["Gene"] in ("RSPO3", "LRP4", "MGP", "NID2", "ART4", "TNFRSF11B"):
            gx, gy = float(r["deCODE_Beta"]), float(r["UKB_Beta"])
            off = {"NID2": (24, -18), "RSPO3": (-40, -30), "MGP": (8, 8)}.get(r["Gene"], (6, 4))
            ax_xp.annotate(r["Gene"], (gx, gy), xytext=off, textcoords="offset points",
                           ha="right" if off[0] < 0 else "left",
                           fontsize=6.5, color=TEAL if r["Gene"] == "NID2" else INK,
                           weight="bold" if r["Gene"] == "NID2" else "normal",
                           arrowprops=dict(arrowstyle="-", color=TEAL if r["Gene"] == "NID2" else GRAY, lw=0.45) if r["Gene"] in ("NID2", "RSPO3") else None)

    ux_fn = next(r for r in d.xp_sum if r["Outcome"] == "Zheng_FN_DXA" and r["Matching_Stratum"] == "Exposure_Fmax_1to1_All")
    s1 = d.locked["same_snp_zheng_fn_strict_1iv"]
    s2 = d.locked["same_snp_zheng_fn_extra_iv"]
    dist_fn = next(r for r in d.xp_sum if r["Outcome"] == "Zheng_FN_DXA" and r["Matching_Stratum"] == "Exposure_Fmax_Distinct_SNP")
    box_txt = (
        f"All Fmax 1:1 (n={ux_fn['N_Pairs']}): {float(ux_fn['Direction_Concordance']):.1%} [{float(ux_fn['Concordance_95CI_LB']):.1%}–{float(ux_fn['Concordance_95CI_UB']):.1%}], r={float(ux_fn['Pearson_r']):.2f}\n"
        f"Strict 1-IV same SNP: {s1['same']}/{s1['n']} ({s1['same']/s1['n']:.1%}) | Extra-IV: {s2['same']}/{s2['n']} ({s2['same']/s2['n']:.1%})\n"
        f"Distinct SNP (n={dist_fn['N_Pairs']}): {float(dist_fn['Direction_Concordance']):.1%}, r={float(dist_fn['Pearson_r']):.2f}"
    )
    ax_xp.text(0.03, 0.96, box_txt, transform=ax_xp.transAxes, va="top", fontsize=5.8,
               bbox=dict(boxstyle="round,pad=0.3", fc="white", ec=GRID, alpha=0.92))
    ax_xp.set(xlabel="deCODE SomaScan beta (per 1-SD rank-inverse-normalized protein)",
              ylabel="UKB-PPP Olink beta (per 1-SD rank-inverse-normalized protein)", xlim=(-0.65, 0.65), ylim=(-0.65, 0.65))
    ax_xp.legend(loc="lower right", frameon=True, facecolor="white", edgecolor=GRID, fontsize=6.2)
    grid(ax_xp, "both")
    out.extend({"Panel": "C_CrossPlatform_ZhengFN", **r} for r in fn_pairs)

    ax_tp = f.add_subplot(bottom[1])
    panel(ax_tp, "TPST2 (rs2283824): null DXA & major fractures, no detected thyroid signal")
    ends = (
        "Chai_eBMD", "Zheng_FN_DXA", "Zheng_LS_DXA", "Miao_FN_DXA", "Miao_LS_DXA", "Miao_TB_DXA",
        "Morris_UKB_original", "ST19_FRACT_FEMUR", "ST19_FRACT_LUMBAR_SPINE_PELVIS", "ST19_FRACT_FOREA", "OSTEOPOROSIS_FRACTURE_FG",
        "Thyroid_TSH", "Thyroid_T4", "Thyroid_hypothyroidism", "E4_HYTHY_AI_STRICT",
    )
    rr = [(i, d.mr("TPST2", o)) for i, o in enumerate(ends)]
    for i, r in rr:
        out.append({"Panel": "C_TPST2", "Outcome": ends[i], "Gene": "TPST2", **(r if r else {})})
    forest(ax_tp, rr, [LABEL[o] for o in ends], ["other" if o in THY_SET else "fracture" if o in FRAC_SET else "bmd" for o in ends])
    ax_tp.set_xlabel("MR beta or log OR per 1-SD protein (95% CI; symlog)")

    note(f, "A: Allele A signed z-scores. B: coloc.abf vs coloc.susie at p12 = 1e-5; RSPO3 used unthinned full matched LD (no SuSiE credible set).\nC: Left: Zheng FN DXA Fmax 1:1 agreement (Cochran Q reflects shared outcome GWAS positive covariance; see Table S3 for distinct-SNP sensitivity). Right: TPST2 null DXA/fracture.")
    stem(f, 3, out)


def fig4(d):
    f = figure((13.6, 16.5), "Transiliac, peripheral, and bone marrow niche expression (no tier weight)",
               "Independent cohort limma models, 82,742-cell marrow atlas, and liver-enriched comparators")
    gs = f.add_gridspec(3, 1, left=0.16, right=0.93, top=0.905, bottom=0.09, height_ratios=[1.28, 1.15, 0.92], hspace=0.48)

    core29 = [
        "RSPO3", "IBSP", "SPP1", "SMOC2", "CBL", "HBZ", "COL6A3", "DPEP1", "KLC1",
        "LRP4", "MGP", "C9", "ART4", "NQO1", "PLEKHA1", "PTHLH", "TPST2",
        "TGFB2", "SOST", "TNFSF11", "DKK1", "ECM1", "C1S", "SERPING1", "MBL2",
        "TNFRSF11B", "CTSK", "LRP5", "WNT16", "PTH1R",
    ]
    genes = tuple(dict.fromkeys([*core29, "VTN", "CFB", "SERPINF2"]))
    out = []

    ax = f.add_subplot(gs[0])
    panel(ax, "A   Independent limma models across 12 human cohorts (RSPO3 shows 4 nominal opposing cells in E-MEXP-1618)")
    models = list(dict.fromkeys((r["Cohort"], r["Model"]) for r in d.qc))
    names = [
        ("E-MEXP" if c.startswith("E-") else c.replace("GSE", "")) + "\n" +
        m.replace("Low_vs_High", "L/H").replace("Adjust", "adj").replace("_", " ").replace("menopause", "meno").replace("Femoral", "FN").replace("Lumbar", "LS")
        for c, m in models
    ]
    matrix(ax, names, genes, angle=0)
    ax.tick_params(axis="x", labelsize=6.2)
    ax.tick_params(axis="y", labelsize=6.5)
    for tick in ax.get_xticklabels():
        tick.set_rotation(55)
        tick.set_ha("right")
    for x, (c, m) in enumerate(models):
        for y, g in enumerate(genes):
            r = d.tmap.get((c, m, g), {})
            b = num(r.get("Beta_or_Log2FC"))
            txt = mark(r, q="BH_genome") if b is not None else "×"
            clr = (
                "#E4E8EA" if b is None
                else "#F3F4F4" if not txt
                else DIR_MAP(0.5 + 0.49 * np.clip((b if c != "E-MEXP-1618" or "WHO" in m else -b) / 0.7, -1, 1))
            )
            rect(ax, x, y, clr, txt, INK, 6.5)
            out.append({"Panel": "A_Limma", "Cohort": c, "Model": m, "Gene": g, "Beta": b if b is not None else "", "P": r.get("P", ""), "BH_genome": r.get("BH_genome", "")})
    cax = ax.inset_axes([1.018, 0.12, 0.017, 0.68])
    sm = mpl.cm.ScalarMappable(norm=mpl.colors.Normalize(-0.7, 0.7), cmap=DIR_MAP)
    f.colorbar(sm, cax=cax, label="Signed expression beta", extend="both")
    ax.set_xlabel("GSE156508: OA comparator   ·   GSE276529: glucocorticoid-induced osteoporosis (GIOP)")

    sub = gs[1].subgridspec(1, 2, width_ratios=[14, 1.5], wspace=0.09)
    ax = f.add_subplot(sub[0])
    panel(ax, "B   Bone marrow scRNA-seq across 14 broad lineages (GSE253355, 82,742 cells)")
    matrix(ax, [x.replace("_", " ") for x in BROAD], genes, angle=50)
    ax.tick_params(axis="x", labelsize=6.8)
    ax.tick_params(axis="y", labelsize=6.5)
    ta = f.add_subplot(sub[1], sharey=ax)
    panel(ta, "Tau")
    ta.set_xlim(0, 1.05)
    ta.tick_params(axis="y", labelleft=False, length=0)
    vmax = max(stat(d.atlas.get((g, "Broad_Lineage", q), {}), "mean_lognorm", 0) for g in genes for q in BROAD) or 1
    pnorm = mpl.colors.PowerNorm(0.45, 0, vmax)
    for i, g in enumerate(genes):
        for j, q in enumerate(BROAD):
            r = d.atlas.get((g, "Broad_Lineage", q), {})
            p = num(r.get("pct_expressed"))
            if p is None:
                ax.scatter(j, i, s=7, color=GRAY, marker="x")
            elif p == 0:
                ax.scatter(j, i, s=6, edgecolors=GRAY, facecolors="white", linewidths=0.6)
            else:
                ax.scatter(j, i, s=6 + 26 * np.sqrt(p / 100), color=EXPR_MAP(pnorm(float(r["mean_lognorm"]))), edgecolors="#B4914F", linewidths=0.2)
            out.append({"Panel": "B_Marrow", "Gene": g, "Group": q, "pct_expressed": r.get("pct_expressed", ""), "mean_lognorm": r.get("mean_lognorm", ""), "Tau": r.get("Tau", "")})
        tv = num(d.atlas.get((g, "Broad_Lineage", BROAD[0]), {}).get("Tau"))
        if tv is not None:
            ta.barh(i, tv, height=0.65, color="#988151")
    ax.legend(handles=[Line2D([], [], ls="", marker="o", color="#AF8A47", ms=5, label="Detected"),
                       Line2D([], [], ls="", marker="o", color=GRAY, mfc="white", ms=4, label="Measured zero"),
                       Line2D([], [], ls="", marker="x", ms=5, color=GRAY, label="RNA feature absent")],
              ncol=3, loc="lower right", bbox_to_anchor=(0.99, 1.015), frameon=False, fontsize=7)
    cb = ta.inset_axes([0.12, -0.21, 0.85, 0.055])
    f.colorbar(mpl.cm.ScalarMappable(norm=pnorm, cmap=EXPR_MAP), cax=cb, orientation="horizontal").set_label("Mean log RNA")

    ac = f.add_subplot(gs[2])
    panel(ac, "C   Marrow RNA-positive cells vs HPA liver RNA (harmonized panel + liver comparators VTN, CFB, SERPINF2)")
    with zipfile.ZipFile(HPA_ZIP) as z:
        hpa = {r["Gene name"]: float(r["nTPM"]) for r in csv.DictReader(io.TextIOWrapper(z.open(z.namelist()[0])), delimiter="\t") if r["Tissue"] == "liver"}

    both = {"C1S", "SERPING1"}
    liver = {"SERPINF2", "VTN", "C9", "CFB", "MBL2"}
    bone = {"IBSP", "RSPO3", "TGFB2", "SOST"}
    pal = {"Liver + marrow": "#8A6115", "Liver-enriched": "#A74B7D", "Skeletal / stromal": "#19746D", "Other / multiple": "#5E617E"}
    offsets = {
        "CTSK": (-7, -9), "COL6A3": (7, 4), "PTHLH": (7, 9), "DKK1": (6, -9), "WNT16": (-7, 7),
        "TGFB2": (-6, -10), "DPEP1": (6, 8), "LRP4": (6, 3), "SOST": (6, -5), "IBSP": (6, 3),
        "SPP1": (6, -6), "PTH1R": (6, 6), "KLC1": (6, -6), "TNFSF11": (-8, -9), "SMOC2": (7, -10),
        "NQO1": (7, 7), "RSPO3": (7, 4), "C1S": (-8, 8), "SERPING1": (-6, -10), "MGP": (-6, 8),
        "CBL": (-7, 1), "ART4": (5, -9), "ECM1": (5, 5), "HBZ": (6, -7),
        "VTN": (9, 2), "CFB": (12, 8), "SERPINF2": (-10, -10), "C9": (7, -6),
    }
    missing = []
    for g in genes:
        ov = d.atlas.get((g, "Overall", "All"), {})
        x = num(ov.get("pct_expressed"))
        h = hpa.get(g)
        grp = "Liver + marrow" if g in both else ("Liver-enriched" if g in liver else ("Skeletal / stromal" if g in bone else "Other / multiple"))
        out.append({"Panel": "C_MarrowLiver", "Gene": g, "pct_expressed": x if x is not None else "", "HPA_liver_nTPM": h, "Liver_log10": math.log10(h + 0.1) if h is not None else "", "Origin_class": grp})
        if h is None or x is None:
            missing.append(f"{g} ({h:.1f} nTPM)" if h is not None else g)
            continue
        y = math.log10(h + 0.1)
        ac.scatter(x, y, s=32, color=pal[grp], zorder=3)
        txt = g + (f" ({h:,.1f})" if g in both or g in ("VTN", "CFB", "SERPINF2") else "")
        dx, dy = offsets.get(g, (6, 4))
        ac.annotate(txt, (x, y), xytext=(dx, dy), textcoords="offset points", ha="left" if dx > 0 else "right", va="center", fontsize=7.0, arrowprops=dict(arrowstyle="-", color=GRAY, lw=0.4))
    if missing:
        ac.text(0.99, 0.035, "Marrow RNA absent: " + "; ".join(missing), ha="right", transform=ac.transAxes, color=GRAY, fontsize=7.5)
    grid(ac, "both")
    ac.set_xlabel("Marrow RNA-positive cells (%, square-root scale)")
    ac.set_ylabel("Liver log10(nTPM + 0.1)")
    ac.set_xscale("function", functions=(lambda x: np.sign(x) * np.sqrt(np.abs(x)), lambda y: y * np.abs(y)))
    ac.set_xlim(0, 39)
    ac.set_xticks([0, 0.25, 1, 2, 4, 6, 9, 12, 16, 20, 25, 30, 35], ["0", "0.25", "1", "2", "4", "6", "9", "12", "16", "20", "25", "30", "35"])
    ac.set_ylim(-1.45, 4.15)
    ac.legend(handles=[Line2D([], [], marker="o", ls="", color=c, label=l) for l, c in pal.items()], loc="lower right", bbox_to_anchor=(0.995, 0.09), frameon=False, ncol=2, fontsize=7)
    note(f, "A: * P < 0.05, ** genome-wide BH q < 0.05; × indicates probe absent on array OR excluded due to 0% cohort detection. Red = higher in lower-bone-mass contrast (RSPO3 shows 4 nominal correlated cells in E-MEXP-1618, all BH > 0.60).\nB: 82,742 marrow cells (12 donors); atlas lacks separate mature osteocyte/osteoclast/adipocyte clusters. C: All 33 genes plotted; liver comparators VTN, CFB, SERPINF2 included. No genetic tier weight.")
    stem(f, 4, out)


def format_metab_neuro_cell(g, r, phewas_by_g):
    if g == "GRN":
        return "Neuro/AD"
    if g == "PLEKHA1":
        return "Anthro/CAD"
    if g == "APOE":
        return "WHR+Lip/AD"
    pr = phewas_by_g.get((g, r["Exposure"])) or phewas_by_g.get((g, "REP"))
    if not pr:
        return "Not scr."
    dom_short = []
    specs = [
        ("WHR_Adiposity", "WHR"),
        ("BMI", "BMI"),
        ("Anthropometry_Skeletal", "Ht"),
        ("SHBG_SexHormone", "SHBG"),
        ("eGFR_Kidney", "eGFR"),
        ("T2D_Glycemic", "T2D"),
        ("Lipids", "CAD" if "coronary" in pr.get("Lipids_Trait", "").lower() else "Lip"),
        ("Neuro_AD", "AD"),
    ]
    for dom, tag in specs:
        pv = num(pr.get(f"{dom}_P"))
        if pv is not None and pv < 5e-8:
            dom_short.append((pv, tag))
    if not dom_short:
        return "None"
    dom_short.sort(key=lambda x: x[0])
    return "/".join(t for _, t in dom_short[:2])


def fig5(d):
    ot_ver = d.locked["ot_data_version"]
    f = figure((17.0, 18.2), "Five-gate candidate-attrition matrix, Open Targets screening, and supplementary pharmacology curation",
               "Strict enum Gate 5, Gate 3 = N/A (1-IV), single-source PAV, and unresolved causal loci marked Not assigned")
    gs = f.add_gridspec(2, 1, left=0.115, right=0.975, top=0.90, bottom=0.085, height_ratios=[0.96, 2.75], hspace=0.22)

    a = f.add_subplot(gs[0])
    panel(a, f"A   Supplementary expert curation of clinical maturity and safety (not a validated target score; Open Targets {ot_ver})")
    pharma = ("PTH", "PTH1R", "SOST", "TNFSF11", "CTSK", "TGFB2", "TPST2", "RSPO3", "SPP1", "DPEP1", "C1S", "CFL2")
    by = defaultdict(list)
    out = []
    for g in pharma:
        r = d.rank[g]
        x, y = num(r.get("Clinical_Maturity_0_to_4")), num(r.get("Safety_Evidence_0_to_4"))
        if x is not None and y is not None:
            by[(x, y)].append(g)
    for (x, y), gs_list in sorted(by.items()):
        span = 0.72 if len(gs_list) >= 4 else 0.42
        yspread = np.linspace(-span, span, len(gs_list)) if len(gs_list) > 1 else (0.0,)
        for g, dy in zip(gs_list, yspread):
            r = d.rank[g]
            if g == "SPP1":
                color, shape, ok = GOLD, "D", False
            elif g == "RSPO3":
                color, shape, ok = GRAY, "D", False
            elif g == "SOST":
                color, shape, ok = RED, "o", True
            elif g in ("PTH", "PTH1R"):
                color, shape, ok = BLUE, "o", True
            else:
                ok = bool(r.get("Direction_Aligned_Direct_MOA", ""))
                color = RED if g in ("CFL2", "DPEP1", "C1S") else GRAY
                shape = "o" if ok else ("s" if r.get("Direction_Opposing_Direct_MOA") else "D")
            lv = num(r.get("LOEUF"))
            a.scatter(x, y + dy, s=36 + (32 / (0.4 + lv) if lv is not None else 0), marker=shape,
                      facecolors=color if ok else "white", edgecolors=color, linewidths=1.3, zorder=4)
            lbl_map = {
                "TNFSF11": "circulating paradox (denosumab)", "PTH": "approved receptor axis", "PTH1R": "approved receptor axis",
                "C1S": "infection warning", "TGFB2": "pan-TGF-beta trial; aortic warning",
                "RSPO3": "not assigned (Wnt tumor; WHR 2e-293)", "TPST2": "mouse hypothyroidism & infertility",
                "SPP1": "cross-platform opposite", "CFL2": "inhibition hypothesis (no molecule)",
            }
            lbl = g + (" · " + lbl_map[g] if g in lbl_map else "")
            left = g in ("TGFB2", "SPP1")
            a.annotate(lbl, (x, y + dy), xytext=(-8 if left else 8, 0), textcoords="offset points", ha="right" if left else "left", va="center", fontsize=7.1)
            out.append({"Panel": "A_Pharma", "Gene": g, "Maturity": x, "Safety": y + dy, "Status": r["Linear_MR_Direction_and_Curated_Status"]})
    a.set(xlabel="Clinical maturity (0–4, supplementary curation only)", ylabel="Safety evidence strength (0–4)", xticks=range(5), yticks=range(5), xlim=(-0.3, 5.55), ylim=(-0.55, 5.05))
    grid(a, "both")
    a.legend(handles=[
        Line2D([], [], marker="o", ls="", color=RED, label="Approved inhibition / hypothesis"),
        Line2D([], [], marker="o", ls="", color=BLUE, label="Approved receptor axis"),
        Line2D([], [], marker="D", ls="", color=GOLD, mfc="white", label="Cross-platform opposite (SPP1)"),
        Line2D([], [], marker="D", ls="", color=GRAY, mfc="white", label="Not assigned / unresolved (incl. RSPO3)"),
        Line2D([], [], marker="s", ls="", color=INK, mfc="white", label="Opposing clinical mode"),
    ], loc="lower left", frameon=False, ncol=3, fontsize=7.0)

    b = f.add_subplot(gs[1])
    panel(b, f"B   Measured-DXA attrition matrix (170 non-control pool + audit + 8 controls; Open Targets {ot_ver} selective coverage)")
    site_audit_genes = ["APOE", "HEXIM1", "HEXIM2", "GRN", "CD14"]
    genes = [
        "LRP4", "RSPO3", "MGP", "C9", "NQO1",
        "IBSP", "CFL2", "SMOC2", "NID2", "ADAMTSL2", "CBL",
        "SPP1", "HBZ", "DPEP1",
        "COL6A3", "TNFRSF19", "KLC1", "SCGB3A1", "LUM", "ARHGAP25",
        "ART4", "PLEKHA1", "NME4", "PTHLH", "TPST2",
        "TGFB2", "C1S", "DKK1", "ECM1",
        *site_audit_genes,
        *CONTROLS,
    ]
    cols = (
        "G1-M\nZheng", "POP\nSens", "G2\nMorris", "M13\nOsteop", "G3\nLD stab", "G4\nSteiger", "PAV\nRisk", "G5\nThyroid", "Metab\n/Neuro",
        "Classification", "Colocalization / Caveat", "Curated status", "Marrow\n>=1% peak",
    )
    ws = [0.58, 0.46, 0.50, 0.72, 0.76, 0.48, 0.70, 0.54, 0.80, 1.56, 2.65, 2.38, 1.38]
    edges = np.cumsum([0, *ws])
    b.set_xlim(0, edges[-1])
    b.set_ylim(len(genes) - 0.4, -0.55)
    b.set_yticks(range(len(genes)), genes)
    b.set_xticks((edges[:-1] + edges[1:]) / 2, cols)
    b.tick_params(length=0, labelsize=6.5)
    for sp in b.spines.values():
        sp.set_visible(False)

    def fmt_g3(r):
        v = r.get("Gate3_Both_LD_Stable", "")
        if v == "Not_Applicable_Single_IV":
            return "N/A (1-IV)"
        if v == "Not_Applicable_No_IV":
            return "No-IV"
        if v == "True":
            return "Pass"
        if r.get("Gate3_eBMD_LD_Stable") == "False":
            return "eBMD-No"
        return "eOnly"

    def fmt_pav(r):
        pt = r.get("PAV_Risk_Tier", "")
        if pt == "Clean":
            return "Clean"
        if pt == "Neighbor_Coding_or_Splice":
            return "Neighbor"
        if pt == "Target_Gene_PAV_HighRisk":
            return "Target-PAV"
        return "e4-PAV" if r["Gene"] == "APOE" else "NA"

    tmap_short = {
        "PAV_Driven_Signal": "PAV-Driven (Orthog.)",
        "PostHoc_Exploratory_Locus": "Post-Hoc Expl. (1-IV)",
        "Exploratory_PAV_Measured_Nom": "Expl·PAV",
        "Morris_Only_PAV": "Morris·PAV",
        "Tier2_Nominal_Measured_DXA": "Nominal Expl. (T2)",
        "Tier2_Flagged": "T2·Flag",
        "POPGWAS_Sensitivity_Only": "POP-Sens only",
        "Pool_Flagged": "Pool·Flag",
        "Pool_Unreplicated": "Pool (Unrep)",
    }

    for y, g in enumerate(genes):
        r = d.rank[g]
        in_pool = r["In_NonControl_Pool_170"] == "True"
        is_ctrl = g in CONTROLS
        is_sa = g in site_audit_genes

        m13r = d.mr(g, "M13_OSTEOPOROSIS")
        m13_p, m13_q, m13_b = num(m13r.get("P")), num(m13r.get("FDR")), num(m13r.get("Beta"))
        if m13_p is None:
            m13_cell = "—"
        elif m13_q is not None and m13_q < 0.05:
            m13_cell = f"q={show(m13_q, 2)}" + ("(+)" if m13_b > 0 else "(-)")
        elif m13_p < 0.05:
            m13_cell = f"P={show(m13_p, 2)}" + ("(+)" if m13_b > 0 else "(-)")
        else:
            m13_cell = "No"

        met_cell = format_metab_neuro_cell(g, r, d.phewas_by_g)
        pav = "e4-PAV" if g == "APOE" else fmt_pav(r)
        g3 = fmt_g3(r)
        g5 = "Incomp." if r["Gate5_Thyroid_Screen"] == "Incomplete_Screen" else ("Pass*" if g == "APOE" else r["Gate5_Thyroid_Screen"])

        if is_ctrl:
            g5_ctrl = "N/A (<4)" if g == "SOST" else ("—" if r["eBMD_N_IV"] == "0" else g5)
            g_cells = ["—", "—", "—", m13_cell, "N/A (1-IV)" if g == "SOST" else "—", "—", "—", g5_ctrl, "—"]
            tier_lbl = "Calibration"
        elif is_sa:
            g1m = "Nom(FN)" if r["Measured_Zheng_Sites_Nom"] == "FN" else "No"
            pop_s = "Yes" if r["Miao_POPGWAS_Sensitivity"] == "All5_GlobalBH_Pass" else "No"
            g_cells = [g1m, pop_s, "No", m13_cell, "N/A (1-IV)", "No" if g == "CD14" else "Pass", pav, g5, met_cell]
            tier_lbl = "Site-FDR Audit"
        elif not in_pool:
            g_cells = ["—", "—", "Out", m13_cell, g3 if g3 != "eOnly" else "—", "—", pav, g5, met_cell]
            tier_lbl = "Outside pool"
        else:
            sites = r.get("Measured_Zheng_Sites_Nom", "None")
            g1m = "FDR" if r["Gate1_Measured_Zheng_FDR"] == "True" else (f"Nom({sites})" if sites != "None" else "No")
            pop_s = "Yes" if r["Miao_POPGWAS_Sensitivity"] == "All5_GlobalBH_Pass" else "No"
            g2 = "Pass" if r["Gate2_Morris_Indep_BH"] == "True" else "No"
            g4s = "Pass" if r["Gate4_Steiger_Pass"] == "True" else "No"
            g_cells = [g1m, pop_s, g2, m13_cell, g3, g4s, pav, g5, met_cell]
            tier_lbl = tmap_short.get(r["Tier"], r["Tier"])

        co = [z for z in d.coloc_index[g] if z["Method"] == "coloc.abf" and stat(z, "PP.H4", 0) >= 0.8]
        co.sort(key=lambda z: (z["Outcome"] != "Morris_UKB_original", -float(z["PP.H4"])))
        chosen = co[:1]
        coloc_lbl = "—" if not chosen else (("VIKING" if chosen[0]["Exposure_Layer"].startswith("VIKING") else "Blood") + " / " + LABEL.get(chosen[0]["Outcome"], chosen[0]["Outcome"]) + f" {float(chosen[0]['PP.H4']):.2f}")
        if g == "RSPO3":
            coloc_lbl = "1-IV Wald; VIKING ABF 0.94; SuSiE No CS; WHR 2e-293"
        elif g == "LRP4":
            coloc_lbl = "1-IV rs2306029; no-PAV -> rs4752946 FN P=0.112"
        elif g == "APOE":
            coloc_lbl = "Femur q=0.025 (UKB e4 TSH P=1.1e-7; M13 P=0.017)"
        elif g in ("HEXIM1", "HEXIM2"):
            coloc_lbl = "17q21.31 shared cis pair (r2=0.9545, TSH~1e-9)"
        elif g == "GRN":
            coloc_lbl = "LD-indep (r2<=0.012); AD P=6.7e-19; Hypo P=7.6e-4"
        elif g == "CD14":
            coloc_lbl = "Lumbar q=0.012/0.029 vs low BMD paradox; Neighbor PAV"

        dtxt = r["Linear_MR_Direction_and_Curated_Status"]
        if g == "HBZ":
            dtxt = "Not assigned (LD-unstable / opp. femur)"
        elif g == "PTHLH":
            dtxt = "Not assigned (FN-only; LS/FA opp. NS)"
        elif g == "ADAMTSL2":
            dtxt = "Not assigned (opp. femur S72 P=0.047)"
        elif g == "NID2":
            dtxt = "Not assigned (WHRadjBMI P=7e-9)"
        elif g == "IBSP":
            dtxt = "Spillover / PK barrier (unassigned)"
        elif len(dtxt) > 39:
            dtxt = dtxt.replace("Not assigned — unresolved causal mechanism", "Not assigned — unresolved")

        if g in (site_audit_genes[0], CONTROLS[0]):
            b.axhline(y - 0.5, lw=1.25, c=PURPLE if g == site_audit_genes[0] else BLUE)

        vals = [*g_cells, tier_lbl, coloc_lbl, dtxt, d.niche(g)]
        for x, lbl in enumerate(vals):
            if x < 9:
                if x == 3:
                    if lbl.startswith("q=") and "(-)" in lbl:
                        bg = "#D8E8E4"
                    elif "(+)" in lbl:
                        bg = "#FCEAEA"
                    elif lbl.startswith("P="):
                        bg = "#F9F0D9"
                    else:
                        bg = "#ECECED" if lbl == "No" else "#F4F5F5"
                elif lbl in ("Yes", "Pass", "FDR", "Clean", "None") or lbl.startswith("Nom"):
                    bg = "#D8E8E4" if not lbl.startswith("Nom") else "#F9F0D9"
                elif lbl in ("Pass*", "eOnly", "Neighbor") or any(k in lbl for k in ("eGFR", "CAD", "Lip", "Ht", "BMI")):
                    bg = "#F9F0D9"
                elif lbl in ("N/A (1-IV)", "N/A (<4)", "Incomp.", "Not scr.", "—"):
                    bg = "#EDF1F2"
                elif lbl in ("No", "Fail", "Out", "eBMD-No", "Target-PAV", "e4-PAV") or any(k in lbl for k in ("WHR", "AD", "T2D")):
                    bg = "#FBE5CB" if (lbl in ("Fail", "Target-PAV", "e4-PAV", "eBMD-No") or any(k in lbl for k in ("WHR", "AD"))) else "#ECECED"
                else:
                    bg = "#F4F5F5"
            elif is_ctrl:
                bg = "#D9E8F2"
            elif is_sa:
                bg = "#EFE6F2"
            elif x == 9 and ("Flag" in lbl or "PAV" in lbl or "Post-Hoc" in lbl or "POP-Sens" in lbl):
                bg = "#FBE5CB"
            else:
                bg = "#F2EFE7" if x == 9 else "#F2F5F6"
            b.add_patch(Rectangle((edges[x] + 0.015, y - 0.43), ws[x] - 0.03, 0.86, fc=bg, ec="white"))
            b.text((edges[x] + edges[x + 1]) / 2, y, lbl, ha="center", va="center", fontsize=5.65)
        out.append({"Panel": "B_Matrix", "Gene": g, "Tier": tier_lbl, "Gates": " | ".join(g_cells), "Coloc": coloc_lbl, "Status": dtxt, "Marrow": d.niche(g)})

    note(f, f"A: Supplementary expert curation only (LRP4 excluded; RSPO3 unassigned). Area scales inversely with LOEUF. B: Gate 5 computed with strict enum matching; Gate 3 = N/A (1-IV) on N_IV=1.\nSingle-source PAV (HEXIM2/CD14 = Neighbor); Metab/Neuro shows top GWS flags by smallest P (31/170 pool genes screened + audit loci). *APOE: deCODE Pass (minP=0.376), UKB e4 TSH P=1.09e-7.")
    stem(f, 5, out)


def main():
    d = FinalData()
    for i, job in enumerate((fig1, fig2, fig3, fig4, fig5), 1):
        if len(sys.argv) == 1 or str(i) in sys.argv[1:]:
            job(d)


if __name__ == "__main__":
    main()
