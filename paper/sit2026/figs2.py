import json, math
import matplotlib; matplotlib.use('Agg')
import matplotlib.pyplot as plt, matplotlib.ticker as mt
plt.rcParams.update({'font.family':'Liberation Sans','font.size':8,'axes.linewidth':0.6,
  'xtick.major.width':0.6,'ytick.major.width':0.6,'lines.linewidth':1.0,'mathtext.fontset':'custom',
  'mathtext.rm':'Liberation Sans','mathtext.it':'Liberation Sans:italic'})
CM=1/2.54
d=json.load(open('results2.json')); G=d['DGRID']
fmt=mt.FuncFormatter(lambda x,p:('%g'%x).replace('.',','))
e1=d['E1']; s2=[r['params']['s2'] for r in e1]
U=[r['params']['lambda1']*(r['params']['s1']+r['params']['s2'])+r['params']['lambda2']*(r['params']['s1']+r['params']['s2b']) for r in e1]
fig,(ax,bx)=plt.subplots(1,2,figsize=(17*CM,6.6*CM))
ax.errorbar(s2,[r['4'][0] for r in e1],yerr=[r['4'][1] for r in e1],fmt='o-',c='k',ms=2.5,capsize=1.5,label='моделювання (± 95 % ДІ)')
for k,ls,m,lab in (('approx1','--','s','наближення 1'),('approx2','-.','^','наближення 2'),('approx3',':','v','наближення 3')):
    ax.plot(s2,[r['approx'][k] for r in e1],ls=ls,marker=m,c='0.35',ms=2.5,mfc='white',label=lab)
ax.set_yscale('log'); ax.set_xlabel('$s_2$, мс\nа'); ax.set_ylabel('$\\overline{T}_S$, мс')
ax.xaxis.set_major_formatter(fmt); ax.yaxis.set_major_formatter(fmt)
ax2=ax.twiny(); ax2.set_xlim(ax.get_xlim()); ax2.set_xticks(s2[::2]); ax2.set_xticklabels([('%.2f'%u).replace('.',',') for u in U[::2]]); ax2.set_xlabel('U',labelpad=2)
ax.legend(frameon=False,fontsize=7,loc='upper left'); ax.grid(alpha=0.3,lw=0.4,which='both')
for e,m in zip(d['E2'],('o','s','^')):
    s=e['params']['s2']; T=e['4'][0]
    P=[max(p[0],1e-5) for p in e['pgrid']]; lo=[max(p[0]-p[1],1e-5) for p in e['pgrid']]; hi=[p[0]+p[1] for p in e['pgrid']]
    bx.plot(G,P,marker=m,c='k',ms=2.5,label='$s_2$ = %s мс'%('%g'%s).replace('.',','))
    bx.fill_between(G,lo,hi,color='0.8',lw=0)
    bx.plot(G,[math.exp(-x/T) for x in G],ls='--',c='0.5',lw=0.8)
bx.plot([],[],ls='--',c='0.5',label='$e^{-D_1/\\overline{T}_S}$')
bx.axhline(0.05,c='k',lw=0.5,ls=':'); bx.text(0.42,0.056,'p = 0,05',ha='left',fontsize=7)
bx.set_yscale('log'); bx.set_ylim(5e-5,1.5); bx.set_xlabel('$D_1$, мс\nб'); bx.set_ylabel('$P_{miss}$ (МРЧ)'); bx.xaxis.set_major_formatter(fmt)
bx.legend(frameon=False,fontsize=7,loc='lower left'); bx.grid(alpha=0.3,lw=0.4,which='both')
fig.tight_layout(w_pad=1.5)
fig.savefig('fig4ab.png',dpi=600,bbox_inches='tight'); plt.close(fig)
