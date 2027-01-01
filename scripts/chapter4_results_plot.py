"""读取已完成的真实数据计算结果，绘制逐村删除核查图；不重新抽样或拟造观测。"""
from pathlib import Path
import csv
import hashlib
import json

from chapter3_analysis import set_plot_style
from paper_presentation import COLORS
import matplotlib.pyplot as plt

BASE=Path(__file__).resolve().parents[1]
OUT=BASE/'第四章分析'


def main():
    OUT.mkdir(exist_ok=True)
    source=BASE/'第三章分析/计算结果.json'
    result=json.loads(source.read_text(encoding='utf-8'))
    data=BASE/'data/清流县疫情小班_分析数据.csv'
    assert hashlib.sha256(data.read_bytes()).hexdigest()==result['input_csv_sha256']
    all_results=sorted(result['diagnostics']['leave_one_cluster_out'],key=lambda r:r['omitted_cluster'])
    assert len(all_results)==52 and len({r['omitted_cluster'] for r in all_results})==52
    main_coefficient=result['regression']['town_adjusted']['coefficients'][1]['coefficient']
    rows=[{'delete_index':i+1,'omitted_cluster':r['omitted_cluster'],
           'removed_records':335-r['remaining_n'],'remaining_records':r['remaining_n'],
           'new_coefficient_mu':r['coefficient'],'change_from_full_mu':r['coefficient']-main_coefficient}
          for i,r in enumerate(all_results)]
    with (OUT/'逐村删除系数核对.csv').open('w',encoding='utf-8-sig',newline='') as f:
        w=csv.DictWriter(f,fieldnames=list(rows[0]));w.writeheader();w.writerows(rows)
    set_plot_style()
    fig,ax=plt.subplots(figsize=(8.4,3.8))
    xs=[r['delete_index'] for r in rows];ys=[r['new_coefficient_mu'] for r in rows]
    ax.scatter(xs,ys,s=23,color=COLORS['blue'],alpha=.85,label='删除一个村/工区后的点估计')
    ax.axhline(main_coefficient,color=COLORS['coral'],ls='--',lw=1.5,label=f'完整资料估计：{main_coefficient:.3f}亩')
    ax.axhline(0,color=COLORS['gray'],ls=':',lw=1.2,label='零差异参考线')
    low=min(rows,key=lambda r:r['new_coefficient_mu']);high=max(rows,key=lambda r:r['new_coefficient_mu'])
    for r,dy in [(low,-21),(high,12)]:
        x=r['delete_index'];y=r['new_coefficient_mu']
        ax.scatter([x],[y],s=48,facecolors='white',edgecolors=COLORS['teal'],linewidths=1.5,zorder=4)
        ax.annotate(f'{y:.3f}',(x,y),xytext=(0,dy),textcoords='offset points',ha='center',fontsize=9,color=COLORS['navy'])
    ax.set(xlabel='删除的村/工区序号（按编码排序，非时间顺序）',
           ylabel='乡镇调整后的新增系数（亩）',xlim=(0,53),ylim=(min(ys)-1.2,max(ys)+2))
    ax.set_xticks([1,10,20,30,40,52])
    ax.legend(frameon=False,fontsize=8.5,loc='upper left',ncol=1)
    fig.tight_layout()
    fig.savefig(OUT/'图4-1_逐村删除敏感性_Python.png',dpi=300,bbox_inches='tight',facecolor='white')
    plt.close(fig)
    summary={'source_result_json':str(source),'input_csv_sha256':result['input_csv_sha256'],
             'full_coefficient_mu':main_coefficient,'deletions':len(rows),
             'min_result':low,'max_result':high,
             'negative_estimates':sum(x<0 for x in ys),'nonnegative_estimates':sum(x>=0 for x in ys),
             'interpretation':'逐村删除的点估计核查；不是重复抽样覆盖率或置信区间。'}
    (OUT/'结果图表核对.json').write_text(json.dumps(summary,ensure_ascii=False,indent=2),encoding='utf-8')
    print(json.dumps(summary,ensure_ascii=False,indent=2))


if __name__=='__main__':main()
