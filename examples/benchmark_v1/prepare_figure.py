"""Create the benchmark's fixed synthetic data figure (no external assets)."""
from pathlib import Path
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt

if __name__ == '__main__':
    x=[1,2,3,4];fig,ax=plt.subplots(figsize=(5.4,3.0))
    ax.plot(x,[100*n/80 for n in (42,56,65,48)],marker='o',label='Fixed reservation')
    ax.plot(x,[100*n/80 for n in (48,64,70,54)],marker='s',label='Timeout release')
    ax.set(xlabel='Time slot',ylabel='Utilization (%)',xticks=x,ylim=(0,100))
    ax.legend(frameon=False,loc='lower right');ax.grid(axis='y',alpha=.25);fig.tight_layout()
    fig.savefig(Path(__file__).with_name('trend.png'),dpi=240);plt.close(fig)
