from pathlib import Path
import hashlib, json
import numpy as np
import pandas as pd
from scipy import stats
import matplotlib.pyplot as plt

BASE = Path(__file__).resolve().parent.parent / '6. multiple-test' / '6. multiple-test'
DATA = BASE / "data" / "leukemia.csv"
OUT = Path(__file__).parent / "golub_analysis_outputs"
OUT.mkdir(exist_ok=True)
META = ["sample_id", "original_split", "diagnosis"]
METHODS = ["raw", "bonferroni", "bh"]

def adjust(p):
    p = np.asarray(p, float); m = len(p)
    order = np.argsort(p, kind="stable"); ranks = np.arange(1, m + 1)
    q = np.minimum.accumulate((p[order] * m / ranks)[::-1])[::-1]
    bh = np.empty(m); bh[order] = np.minimum(q, 1)
    return pd.DataFrame({"raw": p, "bonferroni": np.minimum(m*p, 1), "bh": bh})

def welch(df, probes=None):
    probes = probes or [c for c in df.columns if c not in META]
    a = df.loc[df.diagnosis.eq("AML"), probes].to_numpy(float)
    b = df.loc[df.diagnosis.eq("ALL"), probes].to_numpy(float)
    t = stats.ttest_ind(a, b, axis=0, equal_var=False)
    ci = t.confidence_interval(.95)
    delta = a.mean(0) - b.mean(0)
    pooled = np.sqrt(((len(a)-1)*a.var(0,ddof=1)+(len(b)-1)*b.var(0,ddof=1))/(len(a)+len(b)-2))
    out = pd.DataFrame({"probe": probes, "n_AML": len(a), "n_ALL": len(b),
        "mean_AML":a.mean(0),"mean_ALL":b.mean(0),"delta_AML_minus_ALL":delta,
        "ci95_low":ci.low,"ci95_high":ci.high,"cohen_d":delta/pooled})
    return pd.concat([out, adjust(t.pvalue)], axis=1)

def simulate(repeats=1000, seed=42, delta=0, signals=0, m=1000, n_all=27, n_aml=11):
    rng=np.random.default_rng(seed); truth=np.arange(m)<signals; rows=[]
    for run in range(repeats):
        a=rng.normal(size=(n_aml,m)); b=rng.normal(size=(n_all,m)); a[:,truth]+=delta
        p=stats.ttest_ind(a,b,axis=0,equal_var=True).pvalue; adj=adjust(p)
        for method in METHODS:
            rej=adj[method].to_numpy()<=.05; r=int(rej.sum()); v=int((rej & ~truth).sum()); s=int((rej&truth).sum())
            rows.append(dict(run=run,method=method,R=r,V=v,S=s,FDP=v/max(r,1),any_false=int(v>0),power=s/signals if signals else np.nan))
    return pd.DataFrame(rows)

def sim_summary(x):
    out=[]
    for method,d in x.groupby('method',sort=False):
        out.append(dict(method=method,repeats=len(d),mean_R=d.R.mean(),sd_R=d.R.std(),mean_V=d.V.mean(),
            FWER_estimate=d.any_false.mean(),FDR_estimate=d.FDP.mean(),mean_power=d.power.mean()))
    return pd.DataFrame(out)

def main():
    df=pd.read_csv(DATA); assert df.shape==(72,7132); assert hashlib.sha256(DATA.read_bytes()).hexdigest()=="915bce00295ac470f6bd970a4032730a170a080642a5da53ab0bcb0545156f19"
    x=df.drop(columns=META)
    assert np.isfinite(x.to_numpy()).all() and df.sample_id.is_unique and x.columns.is_unique
    assert not (x.std()==0).any()
    np.testing.assert_allclose(adjust(np.array([.001,.02,.04,.5])).bh,[.004,.04,.05333333333333333,.5])
    (OUT/'dataset-summary.json').write_text(json.dumps({'shape':df.shape,'sha256':hashlib.sha256(DATA.read_bytes()).hexdigest(),'split_diagnosis':pd.crosstab(df.original_split,df.diagnosis).to_dict()},indent=2),encoding='utf-8')
    train=df[df.original_split.eq('train')]; test=df[df.original_split.eq('test')]
    disc=welch(train); disc.to_csv(OUT/'discovery.csv',index=False)
    np.testing.assert_allclose(disc.bh,stats.false_discovery_control(disc.raw,method='bh'))
    counts={m:int((disc[m]<=.05).sum()) for m in METHODS}; pd.DataFrame([counts]).to_csv(OUT/'discovery_counts.csv',index=False)
    top20=disc.sort_values(['raw','probe']).head(20).copy(); wrong=adjust(top20.raw); top20['WRONG_bh_after_selecting_top20']=wrong.bh.to_numpy(); top20['WRONG_bonf_after_selecting_top20']=wrong.bonferroni.to_numpy(); top20.to_csv(OUT/'selection-bias.csv',index=False)
    chosen=disc[disc.bh<=.05].sort_values(['raw','probe']).head(10); chosen[['probe','delta_AML_minus_ALL']].rename(columns={'delta_AML_minus_ALL':'discovery_delta'}).to_csv(OUT/'locked-candidates.csv',index=False)
    rep=welch(test,chosen.probe.tolist()).merge(chosen[['probe','delta_AML_minus_ALL']].rename(columns={'delta_AML_minus_ALL':'discovery_delta'}),on='probe'); rep['same_direction']=np.sign(rep.delta_AML_minus_ALL)==np.sign(rep.discovery_delta); rep['replicated']=(rep.bonferroni<=.05)&rep.same_direction; rep.to_csv(OUT/'replication.csv',index=False)
    # Notebook simulations
    null=simulate(); null.to_csv(OUT/'simulation-all-null.csv',index=False); sim_summary(null).to_csv(OUT/'null-summary.csv',index=False)
    sig=[]
    for delta,label in [(1.0,'signal_1.0'),(.5,'signal_0.5')]:
        z=simulate(delta=delta,signals=100); z.to_csv(OUT/f'simulation-{label}.csv',index=False); q=sim_summary(z); q.insert(0,'scenario',label); sig.append(q)
    pd.concat(sig).to_csv(OUT/'signal-summary.csv',index=False)
    # Additional reproducible analyses: effect-size ranking, held-out sign concordance, PCA separation.
    disc['abs_d']=disc.cohen_d.abs(); disc.sort_values(['abs_d','probe'],ascending=[False,True]).head(50).to_csv(OUT/'top_effect_sizes.csv',index=False)
    x=df[[c for c in df.columns if c not in META]].to_numpy(float); x=(x-x.mean(0))/x.std(0,ddof=1); u,s,v=np.linalg.svd(x,full_matrices=False); pca=pd.DataFrame({'sample_id':df.sample_id,'diagnosis':df.diagnosis,'split':df.original_split,'PC1':u[:,0]*s[0],'PC2':u[:,1]*s[1]}); pca.to_csv(OUT/'pca_coordinates.csv',index=False)
    # Figures
    plt.figure(figsize=(6,3.5)); plt.hist(disc.raw,bins=np.linspace(0,1,31),color='#287f8e'); plt.xlabel('Raw p-value'); plt.ylabel('Probe count'); plt.title('Discovery family (n=7,129 probes)'); plt.tight_layout(); plt.savefig(OUT/'discovery-p-values.png',dpi=180); plt.close()
    plt.figure(figsize=(5,4)); colors=np.where(pca.diagnosis.eq('AML'),'#c44e52','#4c72b0'); plt.scatter(pca.PC1,pca.PC2,c=colors,s=28,alpha=.85); plt.xlabel('PC1'); plt.ylabel('PC2'); plt.title('Standardised expression PCA'); plt.tight_layout(); plt.savefig(OUT/'pca.png',dpi=180); plt.close()
    plt.figure(figsize=(7,4)); r=rep.sort_values('delta_AML_minus_ALL'); plt.errorbar(np.arange(len(r)),r.delta_AML_minus_ALL,yerr=[r.delta_AML_minus_ALL-r.ci95_low,r.ci95_high-r.delta_AML_minus_ALL],fmt='o',color='#287f8e'); plt.axhline(0,color='k',lw=.7); plt.xticks(np.arange(len(r)),r.probe,rotation=75,ha='right',fontsize=7); plt.ylabel('AML − ALL expression (95% CI)'); plt.title('Locked candidates in held-out test set'); plt.tight_layout(); plt.savefig(OUT/'replication-effects.png',dpi=180); plt.close()
    print(json.dumps({'counts':counts,'replicated':int(rep.replicated.sum()),'candidates':len(chosen),'out':str(OUT)},indent=2))

if __name__=='__main__': main()
