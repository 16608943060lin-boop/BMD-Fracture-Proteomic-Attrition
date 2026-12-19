from collections import Counter, defaultdict
from dataclasses import dataclass
from pathlib import Path
import csv, gzip, hashlib, json, math, re, sys, tarfile, shutil

from download import ROOT, DATA, PROBE, OUTCOMES, FINN, CONTROLS, SEED, path_for
sys.path.insert(0,str(ROOT/"pydeps"))
import numpy as np
from scipy.special import ndtri_exp
from scipy.stats import norm, chi2, t
from pyliftover import LiftOver
from openpyxl import load_workbook

BUILD=ROOT/"derived"
BUILD.mkdir(exist_ok=True)
OUT=ROOT.parent.parent/"outputs"
N={"eBMD":448010,"Sun":34557,"Ferkingstad":35559}
CASE_CONTROL=dict(zip(FINN,((11704,471012),(2808,368412),(2326,279267))))
COMP=dict(zip("ACGT","TGCA"))
CIS_WINDOW=500_000
LOGP_LIMIT=-math.log10(5e-8)

def verified(key):
    f=PROBE/(key+".json")
    return f.exists() and json.loads(f.read_text(encoding="utf8")).get("state")=="VERIFIED" and path_for(key).exists()

def csv_out(path, records, cols=None):
    records=list(records)
    cols=cols or list(dict.fromkeys(k for r in records for k in r))
    with path.open("w",encoding="utf-8-sig",newline="") as f:
        writer=csv.DictWriter(f,cols,restval="NOT_AVAILABLE")
        writer.writeheader()
        writer.writerows(records)

def nums(x):
    try:
        val=float(x)
        return val if math.isfinite(val) else None
    except (ValueError,TypeError):
        return None

def chrom(x):
    return str(x).removeprefix("chr").replace("23","X") if str(x) in ("23","chr23") else str(x).removeprefix("chr")

def annotate():
    genes=defaultdict(list)
    with gzip.open(path_for("GTF"),"rt",encoding="utf8") as f:
        for line in f:
            parts=line.split("\t")
            if len(parts)<9 or parts[2]!="gene" or parts[0] not in {*(str(i) for i in range(1,23)),"X","Y"}:
                continue
            anno=dict(re.findall(r'(\w+) "([^"]+)"',parts[8]))
            genes[anno.get("gene_name")].append((parts[0],int(parts[3] if parts[6]=="+" else parts[4]),anno["gene_id"]))
    return {key:v[0] for key,v in genes.items() if len(v)==1}

@dataclass(frozen=True)
class IV:
    rs: str
    chrom: str
    pos: int
    ea: str
    oa: str
    beta: float
    se: float
    lp: float
    freq: float
    hg19: int=0

    @property
    def f(self):
        return (self.beta/self.se)**2


def get_iv():
    genes=annotate()
    lift=LiftOver(str(path_for("chain")))
    assays={}
    instruments=defaultdict(list)
    drops=defaultdict(Counter)
    reconstruction=[]
    for source,sheet,start in (("Sun","ST9",6),("Ferkingstad","ST02",4)):
        with path_for(source).open("rb") as f:
            w=load_workbook(f,read_only=True,data_only=True)
            if source=="Sun":
                for r in w["ST3"].iter_rows(min_row=4,values_only=True):
                    if r[0] and r[4]: assays[source,str(r[0])]=(str(r[4]),str(r[5]))
            else:
                for r in w["ST01"].iter_rows(min_row=4,values_only=True):
                    if r[0] and str(r[5]).strip().lower()=="yes" and str(r[7]).lower()=="human":
                        assays[source,str(r[0])]=(str(r[3]),str(r[6]))
            for r in w[sheet].iter_rows(min_row=start,values_only=True):
                if source=="Sun":
                    if not r[7]: continue
                    key=(source,str(r[7]))
                    c=chrom(r[1]); pos=nums(r[2]); rs=str(r[10])
                    if key not in assays:
                        target=str(r[7]).split(":")[0]
                        assays[key]=(target,str(r[9]))
                    is_cis=str(r[19]).lower().strip()=="cis" and str(r[20]).strip().upper()==assays[key][0].upper()
                    var=str(r[0]).split(":")
                    if len(var)>=4:
                        hg19=nums(var[1]) or 0
                        oa,ea=var[2:4]
                    else:
                        hg19=0
                        oa=ea=""
                    b,se,lp,freq=map(nums,(r[12],r[13],r[14],r[11]))
                else:
                    if not r[9]: continue
                    key=(source,str(r[9]))
                    if key not in assays: continue
                    c=chrom(r[13]); pos=nums(r[14]); rs=str(r[10]); hg19=0
                    is_cis=str(r[21]).strip().lower()=="cis" and str(r[2]).strip().upper()==assays[key][0].upper()
                    ea=str(r[17]); oa=str(r[18])
                    b,lp,maf=map(nums,(r[26],r[28],r[20]))
                    freq=maf/100 if maf is not None else None
                    se=None
                    if is_cis and b is not None and b!=0 and lp is not None and lp>0:
                        z=-ndtri_exp(-lp*math.log(10)-math.log(2))
                        se=abs(b)/z
                        z_min=-ndtri_exp(-max(lp-.005,1e-15)*math.log(10)-math.log(2))
                        z_max=-ndtri_exp(-(lp+.005)*math.log(10)-math.log(2))
                        lo=max(0,abs(b)-.005)/z_max
                        hi=(abs(b)+.005)/z_min
                        reconstruction.append((key[1],assays[key][0],rs,b,lp,se,lo,hi))
                log=drops[key]
                log["source_associations"]+=1
                if not is_cis:
                    log["not_source_cis"]+=1
                    continue
                gene=assays[key][0]
                g=genes.get(gene)
                if not g or not pos:
                    log["tss_or_coordinate_missing"]+=1
                    continue
                if c!=g[0] or abs(pos-g[1])>CIS_WINDOW:
                    log["outside_500kb"]+=1
                    continue
                ea,oa=ea.upper(),oa.upper()
                if ea not in COMP or oa not in COMP or ea==oa:
                    log["non_biallelic_snv"]+=1
                    continue
                if source=="Sun":
                    loc=lift.convert_coordinate("chr"+c,int(hg19)-1) if hg19 else None
                    if not loc or len(loc)!=1 or chrom(loc[0][0])!=c or loc[0][1]+1!=int(pos):
                        log["hg19_hg38_coordinate_discordant"]+=1
                        continue
                    if loc[0][2]=="-":
                        ea,oa=COMP[ea],COMP[oa]
                if None in (b,se,lp,freq) or not 0<freq<1 or se<=0 or b==0:
                    log["invalid_statistics"]+=1
                    continue
                if lp<=LOGP_LIMIT:
                    log["p_threshold"]+=1
                    continue
                v=IV(rs,c,int(pos),ea,oa,b,se,lp,freq,int(hg19))
                if v.f<10:
                    log["f_lt_10"]+=1
                    continue
                instruments[key].append(v)
    rows=[dict(zip(("assay","gene","rsid","reported_beta","reported_log10p","reconstructed_se","rounding_se_low","rounding_se_high"),r)) for r in reconstruction]
    rng=np.random.default_rng(SEED)
    picked=np.sort(rng.choice(len(rows),min(25,len(rows)),replace=False))
    for i in picked:
        row=rows[i]
        check=-float(norm.logsf(abs(row["reported_beta"]/row["reconstructed_se"]))+math.log(2))/math.log(10)
        row["round_trip_abs_error_log10p"]=abs(check-row["reported_log10p"])
        assert row["round_trip_abs_error_log10p"]<1e-8
    csv_out(PROBE/"decode_se_rounding_check.csv",[rows[i] for i in picked])
    return assays,instruments,drops,genes


def extract_panel():
    path=DATA/"EUR"
    for suffix in ("bed","bim","fam"):
        if not path.with_suffix("."+suffix).exists(): break
    else: return path
    found=set()
    with tarfile.open(path_for("EUR"),"r|gz") as tar:
        for m in tar:
            name=Path(m.name).name
            if name in ("EUR.bed","EUR.bim","EUR.fam"):
                with tar.extractfile(m) as src, (DATA/name).open("wb") as dest:
                    shutil.copyfileobj(src,dest,4<<20)
                found.add(name)
                if len(found)==3: break
    if len(found)!=3:
        raise ValueError("EUR.bed/bim/fam were not found in the published archive")
    return path

def allele_key(a,b):
    return "".join(sorted((a,b)))

def key38(v):
    return v.chrom,v.pos,allele_key(v.ea,v.oa)

def panel_prefixes():
    if verified("EUR_LDSC"):
        target=DATA/"EUR_LDSC"
        target.mkdir(exist_ok=True)
        if len(list(target.glob("*.bed")))!=22 or len(list(target.glob("*.bim")))!=22 or len(list(target.glob("*.fam")))!=22:
            with tarfile.open(path_for("EUR_LDSC"),"r|gz") as tar:
                for m in tar:
                    name=Path(m.name).name
                    if m.isfile() and re.fullmatch(r"1000G\.EUR\.QC\.\d+\.(?:bed|bim|fam)",name):
                        tmp=target/(name+".part")
                        with tar.extractfile(m) as src, tmp.open("wb") as out:
                            shutil.copyfileobj(src,out,4<<20)
                        if tmp.stat().st_size!=m.size: raise IOError("Incomplete EUR panel member")
                        tmp.replace(target/name)
        return "S-LDSC 1000 Genomes Phase 3 EUR, GRCh37 (Gazal/Finucane archive)",sorted(target.glob("*.bim"))
    return "MRC IEU 1kg.v3 EUR, Phase 3, GRCh37",[extract_panel().with_suffix(".bim")]

def load_ld(picks):
    picks=list(picks)
    panel_label, bims=panel_prefixes()
    lift=LiftOver(str(path_for("chain")))
    needrs={v.rs for v in picks if v.rs.startswith("rs")}
    need19={(v.chrom,v.hg19,allele_key(v.ea,v.oa)) for v in picks if v.hg19}
    need38={key38(v) for v in picks}
    index={}
    sample_sets=set()
    checks={}
    for bim in bims:
        hits=defaultdict(list)
        with bim.with_suffix(".fam").open() as f:
            samples=tuple(line.split()[1] for line in f)
        sample_sets.add(samples)
        n=len(samples)
        row_size=(n+3)//4
        with bim.open() as f:
            for i,line in enumerate(f):
                c,rs,_,bp,a,b=line.split()
                a,b=a.upper(),b.upper()
                if a not in COMP or b not in COMP or a==b: continue
                c=chrom(c); bp=int(bp)
                pair=allele_key(a,b)
                if rs in needrs or (c,bp,pair) in need19:
                    g=lift.convert_coordinate("chr"+c,bp-1)
                    if g is None or len(g)!=1: continue
                    new_c,new_bp,strand,_=g[0]
                    if strand=="-":
                        pair=allele_key(COMP[a],COMP[b])
                    k=chrom(new_c),new_bp+1,pair
                    if k in need38:
                        hits[k].append((i,rs))
        bed=bim.with_suffix(".bed")
        if bed.stat().st_size!=3+(i+1)*row_size: raise IOError("BED size mismatches BIM/FAM")
        with bed.open("rb") as f:
            if f.read(3)!=b"\x6c\x1b\x01": raise ValueError("SNP-major BED expected")
            for key,h in hits.items():
                if len(h)!=1: continue
                i0,rs=h[0]
                f.seek(3+i0*row_size)
                codes=np.frombuffer(f.read(row_size),dtype=np.uint8)
                calls=((codes[:,None]>>np.array([0,2,4,6],dtype=np.uint8))&3).ravel()[:n]
                g=np.array([0,np.nan,1,2])[calls]
                if np.sum(np.isfinite(g))>=int(.95*n) and np.nanstd(g)>0:
                    index[key]=(g,rs)
        for ext in ("bim","bed","fam"):
            file=bim.with_suffix("."+ext)
            with file.open("rb") as f:
                checks[file.name]=hashlib.file_digest(f,"md5").hexdigest()
    if len(sample_sets)!=1: raise ValueError("EUR panel sample identities differ across chromosomes")
    (PROBE/"EUR_panel.json").write_text(json.dumps({"label":panel_label,
        "individuals":n,"usable_requested_sites":len(index),"requested_unique_sites":len(need38),
        "file_md5":checks},indent=2))
    return index

def ld_r2(a,b):
    ok=np.isfinite(a)&np.isfinite(b)
    return np.corrcoef(a[ok],b[ok])[0,1]**2 if np.sum(ok)>10 else float("nan")

def clump(iv,index,threshold):
    out=[]
    excluded=Counter()
    seen=set()
    for v in sorted(iv,key=lambda v:(-v.lp,-v.f,v.chrom,v.pos,v.rs)):
        k=key38(v)
        if k in seen:
            excluded["duplicate_iv"]+=1
            continue
        seen.add(k)
        if k not in index:
            excluded["absent_eur_ld_reference"]+=1
            continue
        nearby=[w for w in out if w.chrom==v.chrom and abs(w.pos-v.pos)<=1_000_000]
        if any(not math.isfinite(val) or val>=threshold for val in (ld_r2(index[k][0],index[key38(w)][0]) for w in nearby)):
            excluded["ld_removed"]+=1
        else:
            out.append(v)
    return out,excluded

def read_outcome(outcome, wanted):
    sample_cache=json.loads((PROBE/(outcome+".json")).read_text())
    tag=hashlib.sha256(json.dumps([sample_cache["md5"],{k:sorted(v) for k,v in wanted.items()}],sort_keys=True).encode()).hexdigest()[:14]
    cache=BUILD/(f"{outcome}_{tag}_IVs.json")
    if cache.exists():
        return {tuple(k):v for k,v in json.loads(cache.read_text())}
    result=defaultdict(list)
    wanted={k.encode():v for k,v in wanted.items()}
    with gzip.open(path_for(outcome),"rb") as f:
        f.readline()
        for line in f:
            parts=line.split(b"\t",2)
            targets=wanted.get(parts[0])
            if not targets: continue
            bp=int(parts[1])
            if bp not in targets: continue
            c=parts[0].decode()
            x=line.decode().rstrip("\n").split("\t")
            if outcome=="eBMD":
                a,b,eff,se,af,rs,n=x[2],x[3],x[4],x[5],x[6],x[9],x[12]
                ac=au=None
            else:
                a,b,eff,se,af,rs,n=x[3],x[2],x[8],x[9],x[10],x[4],sum(CASE_CONTROL[outcome])
                ac,au=map(nums,x[11:13])
            if a not in COMP or b not in COMP or a==b:
                continue
            eff,se,af,n=map(nums,(eff,se,af,n))
            if None in (eff,se,af,n) or se<=0 or n<=2 or not 0<af<1: continue
            key=(c,bp,allele_key(a,b))
            result[key].append((a,b,eff,se,af,rs,n,ac,au))
    cache.write_text(json.dumps(list(result.items())),encoding="utf8")
    return result

def align(v,x):
    a,b,by,sy,af,_,ny,*cc=x
    sign=1 if (a,b)==(v.ea,v.oa) else -1 if (b,a)==(v.ea,v.oa) else 0
    if not sign: return None,"allele_mismatch"
    aligned_af=af if sign>0 else 1-af
    if COMP[v.ea]==v.oa and (abs(v.freq-aligned_af)>.1 or abs(v.freq-(1-aligned_af))<.15 or abs(v.freq-.5)<.08):
        return None,"palindromic_ambiguous"
    if abs(v.freq-aligned_af)>.20:
        return None,"frequency_discordant"
    ac,au=cc if cc else (None,None)
    if sign<0:
        ac=1-ac if ac is not None else None
        au=1-au if au is not None else None
    return (v.beta,v.se,sign*by,sy,ny,v.freq,aligned_af,ac,au),""

def weighted_median(values, weights):
    j=np.argsort(values,axis=-1)
    x=np.take_along_axis(values,j,axis=-1)
    w=np.take_along_axis(weights,j,axis=-1)
    p=(np.cumsum(w,axis=-1)-w/2)/np.sum(w,axis=-1,keepdims=True)
    if x.ndim==1: return np.interp(.5,p,x)
    return np.array([np.interp(.5,a,b) for a,b in zip(p,x)])

def p_normal(q):
    return max(float(2*norm.sf(abs(q))),np.nextafter(0.,1.))

def steiger(ax,by,sx,sy,ny,nx,outcome,py,ac,au):
    rx=np.sum(ax**2/(ax**2+(nx-2)*sx**2))
    robust={}
    if outcome=="eBMD":
        ry=np.sum(by**2/(by**2+(ny-2)*sy**2))
        ny_used=float(np.median(ny))
        scale="quantitative_R2_z"
    else:
        cases,controls=CASE_CONTROL[outcome]
        ny_used=4/(1/cases+1/controls)
        if np.all(np.isfinite(ac)) and np.all(np.isfinite(au)):
            for prevalence,tag in ((.01,"01"),(.05,"05"),(.10,"10")):
                af=prevalence*ac+(1-prevalence)*au
                var=by**2*af*(1-af)
                ry=np.sum(var/(var+math.pi**2/3))
                robust[f"Steiger_R2_Y_prevalence_{tag}"]=ry
                robust[f"Steiger_direction_prevalence_{tag}"]=bool(rx>ry)
            scale="Lee-logit liability, assumed prevalence 0.10; 0.01/0.05 sensitivity"
        else:
            ry=np.sum(by**2/(by**2+(ny_used-2)*sy**2))
            scale="binary_effective_N_approximation"
    rx,ry=np.clip([rx,ry],0,1-1e-10)
    z=(np.arctanh(np.sqrt(rx))-np.arctanh(np.sqrt(ry)))/np.sqrt(1/(nx-3)+1/(ny_used-3))
    return dict(Steiger_R2_X=rx,Steiger_R2_Y=ry,Steiger_direction=bool(rx>ry),Steiger_P=p_normal(z),Steiger_scale=scale,**robust)

def mr(vs, outcome, source, seed):
    a,sx,b,sy,ny,px,py,ac,au=np.array(vs,dtype=float).T
    s=np.sign(a)
    a=a*s; b=b*s
    k=len(a)
    weights=1/sy**2
    if k==1:
        est=b[0]/a[0]; se=sy[0]/a[0]; method="Wald ratio (first-order SE)"
    else:
        est=np.sum(weights*a*b)/np.sum(weights*a*a)
        se0=1/np.sqrt(np.sum(weights*a*a))
        q=np.sum(weights*(b-est*a)**2)
        se=se0*math.sqrt(max(q/(k-1),1))
        method="IVW multiplicative random effects"
    r=dict(Method=method,Beta=est,SE=se,CI_LB=est-1.95996398454*se,CI_UB=est+1.95996398454*se,
           P=p_normal(est/se),F_min=float(np.min((a/sx)**2)),F_mean=float(np.mean((a/sx)**2)))
    if k>1:
        r.update(Cochran_Q=q,Q_df=k-1,Q_P=float(chi2.sf(q,k-1)))
    if k>=3:
        design=np.column_stack((np.ones(k),a))
        cross=design.T@(design*weights[:,None])
        try:
            inv=np.linalg.inv(cross)
            fit=inv@(design.T@(weights*b))
            sd=np.sqrt(np.diag(inv)*max(np.sum(weights*(b-design@fit)**2)/(k-2),1))
            r.update(Egger_beta=fit[1],Egger_SE=sd[1],Egger_P=float(2*t.sf(abs(fit[1]/sd[1]),k-2)),
                     Egger_intercept=fit[0],Egger_intercept_P=float(2*t.sf(abs(fit[0]/sd[0]),k-2)))
        except np.linalg.LinAlgError: pass
        med=weighted_median(b/a,(a/sy)**2)
        rng=np.random.default_rng(seed)
        ab=rng.normal(a,sx,(1000,k))
        bb=rng.normal(b,sy,(1000,k))
        medse=np.std(weighted_median(bb/ab,(ab/sy)**2),ddof=1)
        r.update(Weighted_Median_beta=med,Weighted_Median_SE=medse,Weighted_Median_P=p_normal(med/medse))
    r.update(steiger(a,b,sx,sy,ny,N[source],outcome,py,ac,au))
    return r

def bh(results):
    groups=defaultdict(list)
    for r in results:
        if "P" in r:
            groups[r["Exposure"],r["Outcome"],r["LD_R2_Max"]].append(r)
    for values in groups.values():
        ordered=sorted(values,key=lambda x:(x["P"],x["Assay"]))
        q=1.
        for i in range(len(ordered)-1,-1,-1):
            row=ordered[i]
            q=min(q,len(ordered)*row["P"]/(i+1))
            row.update(FDR=q,P_rank=i+1,BH_tests=len(ordered))

def full_results(assays, iv, drops, ld, outcomes):
    results=[]
    used={}
    for (source,assay),(gene,uni) in sorted(assays.items()):
        label=(source,assay)
        for threshold in (.1,.01):
            cl,ex=clump(iv[label],ld,threshold)
            for outcome in OUTCOMES:
                ol=outcomes.get(outcome)
                r=dict(Exposure=source,Assay=assay,Gene=gene,UniProt=uni,Outcome=outcome,LD_R2_Max=threshold,
                    Sample_Overlap="UKB overlap sensitivity" if source=="Sun" and outcome=="eBMD" else "independent cohorts by source",
                    Source_Associations=drops[label]["source_associations"],N_Post_Cis_P_F=len(iv[label]),N_Post_LD=len(cl),
                    Instrument_Drops=json.dumps(dict(drops[label]+ex),separators=(",",":")))
                if ol is None:
                    r.update(Status="OUTCOME_UNAVAILABLE")
                else:
                    aligned=[]; log=Counter(); ids=[]
                    for v in cl:
                        h=ol.get(key38(v),[])
                        if len(h)!=1:
                            log["outcome_duplicate" if h else "outcome_variant_missing"]+=1
                            continue
                        match,why=align(v,h[0])
                        if match is None:
                            log[why]+=1
                            continue
                        aligned.append(match)
                        ids.append(ld[key38(v)][1])
                        used[source,assay,outcome,threshold,ids[-1]]=(match,v)
                    n=len(aligned)
                    r.update(N_IV=n,IVs=";".join(ids) or "NOT_AVAILABLE",Harmonization_Drops=json.dumps(dict(log),separators=(",",":")),
                        Status="ESTIMATED" if n else "NO_HARMONIZED_IV" if cl else "NO_LD_ELIGIBLE_IV" if iv[label] else "NO_ELIGIBLE_CIS_IV")
                    if n:
                        seed=int.from_bytes(hashlib.sha256(repr((SEED,source,assay,outcome,threshold)).encode()).digest()[:4],"little")
                        r.update(mr(aligned,outcome,source,seed))
                results.append(r)
    bh(results)
    return results,used

def dxa_directional_lookup(used,rows):
    focus={f[-1] for f in used if f[2]=="eBMD" and f[3]==.1}
    direction={}
    for name in ("FN_DXA","LS_DXA"):
        if not verified(name): continue
        matches=defaultdict(list)
        with gzip.open(path_for(name),"rb") as f:
            f.readline()
            wanted={v.encode() for v in focus}
            for line in f:
                rsid=line.split(b"\t",1)[0]
                if rsid not in wanted: continue
                parts=line.decode().rstrip("\n").split("\t")
                matches[parts[0]].append(parts[1:])
        direction[name]=matches
    summary=defaultdict(Counter)
    records=[]
    for (source,assay,outcome,d,rs),(data,v) in used.items():
        if outcome!="eBMD" or d!=.1: continue
        for name,matches in direction.items():
            found=matches.get(rs,[])
            if len(found)!=1 or COMP[v.ea]==v.oa: continue
            a,b,p,sign,freq=found[0]
            if sign not in ("+","-"): continue
            a,b=a.upper(),b.upper()
            if a not in COMP or b not in COMP: continue
            if (a,b) not in ((v.ea,v.oa),(v.oa,v.ea)):
                a,b=COMP[a],COMP[b]
            if (a,b) not in ((v.ea,v.oa),(v.oa,v.ea)): continue
            aligned=(1 if sign=="+" else -1)*(1 if a==v.ea else -1)
            concordant=bool(data[2]*aligned>0)
            summary[source,assay][name+"_N"]+=1
            summary[source,assay][name+"_Direction_concordant"]+=concordant
            records.append(dict(Exposure=source,Assay=assay,IV=rs,DXA_Outcome=name,
                                DXA_sign_effect_allele=aligned,Original_DXA_P=p,
                                Consistent_with_eBMD=concordant))
    for r in rows:
        if r["Outcome"]=="eBMD" and r["LD_R2_Max"]==.1:
            r.update(dict(summary[r["Exposure"],r["Assay"]]))
    if records: csv_out(PROBE/"dxa_direction_lookup.csv",records)

def classify(all_rows, iv):
    main=[r for r in all_rows if r["LD_R2_Max"]==.1 and r["Status"]=="ESTIMATED"]
    table={(r["Exposure"],r["Assay"],r["Outcome"]):r for r in main}
    classes1=[]
    gene_assays=defaultdict(set)
    for r in main:
        key=(r["Exposure"],r["Assay"])
        if r["Outcome"]=="eBMD":
            gene_assays[r["Gene"],r["Exposure"]].add(key)
        if r["Outcome"]!="eBMD" or r["FDR"]>=.05: continue
        compatible=[]
        for endpoint in FINN:
            o=table.get((*key,endpoint))
            if o and o["Beta"]*r["Beta"]<0 and (o["P"]<.05 or o["FDR"]<.1):
                compatible.append(endpoint)
        if compatible:
            r["Class_I"]=";".join(compatible)
            classes1.append(r)
    classes2=[]
    for gene in {k[0] for k in gene_assays}:
        best=[]
        for source in ("Sun","Ferkingstad"):
            choices=gene_assays.get((gene,source),set())
            if not choices: break
            bestkey=min(choices,key=lambda k:(-max(v.lp for v in iv[k]),k[1]))
            best.append(table[(*bestkey,"eBMD")])
        if len(best)==2 and all(r["FDR"]<.01 for r in best) and best[0]["Beta"]*best[1]["Beta"]>0:
            for r in best:r["Class_II"]="YES"
            classes2.append((max(r["FDR"] for r in best),gene,best))
    return sorted(classes1,key=lambda r:(r["Exposure"]!="Ferkingstad",r["FDR"],r["Gene"])),sorted(classes2)

def main():
    assays,ivs,drops,genes=get_iv()
    print("assays",len(assays),"eligible",sum(map(len,ivs.values())),"genes",len(genes),flush=True)
    if "--instruments-only" in sys.argv:
        print([(k,v) for k,v in assays.items() if v[0] in CONTROLS],flush=True)
        return
    if not verified("EUR") and not verified("EUR_LDSC") and not (DATA/"EUR.bim").exists(): raise ValueError("The EUR LD panel has not been verified")
    ld=load_ld(v for group in ivs.values() for v in group)
    wanted=defaultdict(set)
    for c,pos,_ in ld:
        wanted[c].add(pos)
    from concurrent.futures import ProcessPoolExecutor
    available=[o for o in OUTCOMES if verified(o)]
    outcomes={}
    with ProcessPoolExecutor(max_workers=4) as pool:
        for outcome,result in zip(available,pool.map(read_outcome,available,[wanted]*len(available))):
            outcomes[outcome]=result
            print(outcome,"matched sites",len(result),flush=True)
    all_rows,used=full_results(assays,ivs,drops,ld,outcomes)
    dxa_directional_lookup(used,all_rows)
    i,ii=classify(all_rows,ivs)
    csv_out(OUT/"step2a_cis_mr_full_results.csv",all_rows)
    controls=[]
    for symbol in CONTROLS:
        for source in ("Sun","Ferkingstad"):
            group=[r for r in all_rows if r["Gene"]==symbol and r["Exposure"]==source and r["LD_R2_Max"]==.1]
            controls.extend(group or [dict(Gene=symbol,Exposure=source,Outcome=x,Status="NOT_ASSAYED_OR_NOT_INCLUDED") for x in OUTCOMES])
    csv_out(BUILD/"protein_controls.csv",controls)
    csv_out(PROBE/"mr_instruments_used.csv",(
        dict(Exposure=a,Assay=b,Outcome=c,LD_threshold=d,LD_rsid=e,Beta_X=x[0],SE_X=x[1],Beta_Y=x[2],SE_Y=x[3],N_Y=x[4],EAF_X=x[5],EAF_Y=x[6])
        for (a,b,c,d,e),(x,v) in used.items()))
    (BUILD/"classes.json").write_text(json.dumps({"class_i":i,"class_ii":ii,"genes":{g:genes[g] for g in genes if g in set(CONTROLS)|{r["Gene"] for r in i}|{r[1] for r in ii}}},indent=2,default=lambda x:x.item()),encoding="utf8")
    print("MR done",len(all_rows),"Class I",len(i),"Class II",len(ii),flush=True)

if __name__=="__main__": main()
