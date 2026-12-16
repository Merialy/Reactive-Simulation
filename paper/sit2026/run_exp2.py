import sys, json, time, math
import os; sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', '..'))
import numpy as np
from multiprocessing import Pool
from simulation.priority_simulator import PriorityQueueSimulation
from simulation.analytic import approximations
from simulation.replications import t_quantile_975
DGRID=[round(0.4+0.1*i,1) for i in range(19)]
def one(task):
    params, seed = task
    sim=PriorityQueueSimulation(seed=seed); cap={}
    orig=sim._calculate_job_statistics
    def wrap(i_start,i_end,cnt2,t_start,t_end,arr1,arr2,sp1,sp2,ep1,ep2,ss1,ss2,es1,es2,D1,D2):
        sl=slice(i_start,i_end+1); cap['soj1']=(es1[sl]-arr1[sl])
        return orig(i_start,i_end,cnt2,t_start,t_end,arr1,arr2,sp1,sp2,ep1,ep2,ss1,ss2,es1,es2,D1,D2)
    sim._calculate_job_statistics=wrap
    r=sim.run_simulation_priority2_full(**params)
    s=cap['soj1']
    r={str(k):float(v) for k,v in r.items()}
    r['pgrid']=[float((s>d).mean()) for d in DGRID]
    r['p95']=float(np.percentile(s,95)); r['p99']=float(np.percentile(s,99))
    return r
def summ(vals):
    v=np.asarray(vals,float); R=len(v); m=float(v.mean())
    ci=float(t_quantile_975(R-1)*v.std(ddof=1)/math.sqrt(R)) if R>1 else 0.0
    return m,ci
def batch(plist,R,seed=42,pool=None):
    tasks=[(p,seed+r) for p in plist for r in range(R)]
    out=pool.map(one,tasks,chunksize=1)
    res=[]
    for i,p in enumerate(plist):
        runs=out[i*R:(i+1)*R]
        d={'params':p,'R':R}
        for k in runs[0]:
            if k=='pgrid':
                d['pgrid']=[summ([r['pgrid'][j] for r in runs]) for j in range(len(DGRID))]
            else:
                d[k]=summ([r[k] for r in runs])
        d['max_over_runs']={k:max(r[k] for r in runs) for k in ('9','10','q0_max','qs_max','qh_max')}
        res.append(d)
    return res
if __name__=='__main__':
    base=dict(lambda1=1.0,s1=0.002,s2=0.5,N=100000,D1=1.0,lambda2=2.0,s2b=0.1,D2=0.2)
    R=10; out={'DGRID':DGRID}; t0=time.time()
    with Pool(2) as pool:
        s2s=[round(x,2) for x in np.arange(0.30,0.751,0.05)]
        out['E1']=batch([dict(base,s2=s) for s in s2s],R,pool=pool)
        for d in out['E1']: d['approx']=approximations(d['params'])
        print('E1',time.time()-t0,flush=True)
        out['E2']=batch([dict(base,s2=s) for s in (0.3,0.5,0.7)],R,pool=pool)
        print('E2',time.time()-t0,flush=True)
        out['E3']=batch([dict(base,s1=1e-6,s2=s,lambda2=0.0) for s in (0.3,0.5,0.7,0.9)],R,pool=pool)
        print('E3',time.time()-t0,flush=True)
        lams=[0.5,1,2,5,10,20,50]
        out['E4']=batch([dict(base,lambda1=l,s2=round(0.496/l-0.002,6),N=int(max(100000,20000*l))) for l in lams],R,pool=pool)
        print('E4',time.time()-t0,flush=True)
        out['E5']=batch([dict(base,s2=0.75,N=n) for n in (20000,50000,100000,200000)],R,pool=pool)
        print('E5',time.time()-t0,flush=True)
        out['E6']=batch([dict(base,s2=s,warmup=w) for s in (0.7,0.75) for w in (0.05,0.10,0.20)],R,pool=pool)
        print('E6',time.time()-t0,flush=True)
    json.dump(out,open('results2.json','w'),indent=1)
