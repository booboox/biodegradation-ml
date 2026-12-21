from pathlib import Path
import pandas as pd
import matplotlib.pyplot as plt
import argparse
parser = argparse.ArgumentParser()
parser.add_argument('--input', type=Path, required=True)
parser.add_argument('--out', type=Path, required=True)
args = parser.parse_args()
p=args.input / 'permutation_importance.csv'
df=pd.read_csv(p)
fig,axs=plt.subplots(1,2,figsize=(14,7),sharex=False)
colors={'LR':'#2b5a91','RF':'#00877e'}
for ax,model,title in zip(axs,['LR','RF'],['Logistic regression','Random forest']):
    d=df[df.model==model].sort_values('mean').tail(10)
    ax.barh(d.feature,d['mean'],xerr=[d['mean']-d['low'],d['high']-d['mean']],color=colors[model],alpha=.9,capsize=3)
    ax.set_title(title,fontsize=15,fontweight='bold')
    ax.set_xlabel('Permutation importance (AP decrease)')
    ax.grid(axis='x',alpha=.25)
    ax.set_axisbelow(True)
fig.suptitle('Leakage-safe held-out permutation importance',fontsize=18,fontweight='bold')
fig.tight_layout()
out=args.out / '05_feature_importance.png'
out.parent.mkdir(parents=True,exist_ok=True)
fig.savefig(out,dpi=180,bbox_inches='tight')
print(out)
