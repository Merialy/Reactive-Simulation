import sys,json; import os; sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', '..'))
import numpy as np
from multiprocessing import Pool
from simulation.priority_simulator import PriorityQueueSimulation
def one(task):
    s2,seed=task
    sim=PriorityQueueSimulation(seed=seed); cap={}
    o1=sim._calculate_job_statistics; o2=sim._calculate_time_averages
    def w1(i_start,i_end,cnt2,t_start,t_end,arr1,arr2,sp1,sp2,ep1,ep2,ss1,ss2,es1,es2,D1,D2):
        sl=slice(i_start,i_end+1); a=arr1[sl]; sp=sp1[sl]
        # arrival of event i while event i-1 still pending (waiting in Q0, ISR not started)
        cap['merge']=float(np.mean(a[1:]<sp[:-1]))
        return o1(i_start,i_end,cnt2,t_start,t_end,arr1,arr2,sp1,sp2,ep1,ep2,ss1,ss2,es1,es2,D1,D2)
    def w2(ev_t,ev_pq,ev_q1,ev_q2,b1,b2,b3,t_start,t_end):
        t=np.asarray(ev_t); q=np.asarray(ev_q1)
        dt=np.clip(np.minimum(t[1:],t_end)-np.maximum(t[:-1],t_start),0,None)
        tot=dt.sum(); cap['tail']={b:float(dt[q[:-1]>=b].sum()/tot) for b in range(0,121)}
        return o2(ev_t,ev_pq,ev_q1,ev_q2,b1,b2,b3,t_start,t_end)
    sim._calculate_job_statistics=w1; sim._calculate_time_averages=w2
    sim.run_simulation_priority2_full(1.0,0.002,s2,100000,1.0,2.0,0.1,0.2)
    return cap
with Pool(2) as p:
    for s2 in (0.3,0.5,0.7):
        caps=p.map(one,[(s2,42+r) for r in range(10)])
        merge=np.mean([c['merge'] for c in caps])
        tail={b:np.mean([c['tail'][b] for c in caps]) for b in range(121)}
        b3=min(b for b in tail if tail[b]<=1e-3); b2=min(b for b in tail if tail[b]<=1e-2)
        print(s2,'merge frac',merge,'b(1e-2)',b2-1,'b(1e-3)',b3-1, 'P(Q>=b3)',tail[b3])
