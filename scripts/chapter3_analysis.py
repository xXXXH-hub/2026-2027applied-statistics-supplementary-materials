"""第三章真实数据分析与Python图表。运行：python chapter3_analysis.py。

只读取原有CSV，不改动观测值。结果写入../第三章分析。
使用CSV标准库、NumPy、SciPy、Matplotlib；OLS及村级CR1按公式显式实现。
"""
from __future__ import annotations

import csv
import hashlib
import importlib.util
import json
import platform
import sys
from datetime import datetime
from pathlib import Path

# 本机现有Python 3.10具有绘图/统计库，但缺少两项纯Python依赖。
# 仅在缺失时借用随附运行环境的纯Python依赖，不安装包、不改动全局环境。
if any(importlib.util.find_spec(n) is None for n in ('packaging', 'dateutil')):
    bundled = Path.home()/'.cache/codex-runtimes/codex-primary-runtime/dependencies/python/Lib/site-packages'
    if bundled.exists():
        sys.path.append(str(bundled))

import numpy as np
import scipy
from scipy import stats
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from matplotlib import font_manager
from matplotlib.patches import FancyBboxPatch
from paper_presentation import COLORS

BASE = Path(__file__).resolve().parents[1]
INPUT = BASE/'data'/'清流县疫情小班_分析数据.csv'
OUT = BASE/'第三章分析'
FIG = OUT/'图表'
SEED = 20261226
ALPHA = .05
SAMPLE_N = {'新增': 37, '结转': 63}
GROUPS = ['新增', '结转']
TOWNS = ['余朋乡','沙芜乡','赖坊镇','李家乡','灵地镇','田源乡','嵩口镇','长校镇']
SOURCE = 'https://www.fjql.gov.cn/zfxxgkzl/zfxxgkml/fggzhgfxwj/202408/t20240814_2050698.htm'


def write_csv(name, rows):
    if not rows:
        return
    with (OUT/name).open('w', encoding='utf-8-sig', newline='') as f:
        w = csv.DictWriter(f, fieldnames=list(rows[0]))
        w.writeheader()
        w.writerows(rows)


def summary(label, values):
    a = np.asarray(values, dtype=float)
    q1, med, q3 = np.quantile(a, [.25,.5,.75], method='linear')
    return dict(group=label, n=len(a), total=float(a.sum()), mean=float(a.mean()),
                variance=float(a.var(ddof=1)), sd=float(a.std(ddof=1)), median=float(med),
                q1=float(q1), q3=float(q3), minimum=float(a.min()), maximum=float(a.max()),
                cv=float(a.std(ddof=1)/a.mean()), skew=float(stats.skew(a, bias=False)))


def make_design(rows, adjusted):
    present = [t for t in TOWNS if any(r['township']==t for r in rows)]
    names = ['const', 'is_new']
    columns = [np.ones(len(rows)), np.array([r['is_new'] for r in rows])]
    if adjusted:
        for t in present[1:]:
            names.append('town:'+t)
            columns.append(np.array([float(r['township']==t) for r in rows]))
    return np.column_stack(columns), names, present[0]


def ols(rows, adjusted, detailed=True):
    X, names, reference = make_design(rows, adjusted)
    y = np.array([r['plot_area_mu'] for r in rows])
    n, k = X.shape
    beta, _, rank, _ = np.linalg.lstsq(X, y, rcond=None)
    if rank != k:
        raise ValueError('回归设计矩阵不满秩；请检查分组与乡镇构成')
    if not detailed:
        return float(beta[1])
    inverse = np.linalg.inv(X.T@X)
    fitted = X@beta
    resid = y-fitted
    mse = float(resid@resid/(n-k))
    cov_ordinary = mse*inverse
    cluster = np.array([r['cluster_id'] for r in rows])
    unique_clusters = sorted(set(cluster))
    g = len(unique_clusters)
    # CR1 = G/(G-1)*(n-1)/(n-k)*(X'X)^-1 * sum(s_g s_g') * (X'X)^-1
    meat = np.zeros((k,k))
    for c in unique_clusters:
        mask = cluster == c
        score = X[mask].T@resid[mask]
        meat += np.outer(score, score)
    correction = g/(g-1)*(n-1)/(n-k)
    cov_cluster = correction*inverse@meat@inverse
    se_ordinary = np.sqrt(np.maximum(np.diag(cov_ordinary), 0))
    se_cluster = np.sqrt(np.maximum(np.diag(cov_cluster), 0))
    result = []
    for j, name in enumerate(names):
        so, sc = float(se_ordinary[j]), float(se_cluster[j])
        ordinary_critical = float(stats.t.ppf(1-ALPHA/2, n-k))
        cluster_critical = float(stats.t.ppf(1-ALPHA/2, g-1))
        result.append(dict(term=name, coefficient=float(beta[j]), se_ordinary=so,
                           p_ordinary=float(2*stats.t.sf(abs(beta[j]/so),n-k)),
                           ci_ordinary_low=float(beta[j]-ordinary_critical*so),
                           ci_ordinary_high=float(beta[j]+ordinary_critical*so),
                           se_cluster=sc, p_cluster=float(2*stats.t.sf(abs(beta[j]/sc),g-1)),
                           ci_cluster_low=float(beta[j]-cluster_critical*sc),
                           ci_cluster_high=float(beta[j]+cluster_critical*sc)))
    leverage = np.sum((X@inverse)*X, axis=1)
    student = resid/np.sqrt(mse*(1-leverage))
    cook = resid**2/(k*mse)*leverage/(1-leverage)**2
    diagnostics = [dict(record_id=r['record_id'], group=r['group'], township=r['township'],
                        cluster_id=r['cluster_id'], observed=float(y[i]), fitted=float(fitted[i]),
                        residual=float(resid[i]), leverage=float(leverage[i]),
                        studentized_internal=float(student[i]), cooks_d=float(cook[i]),
                        flag_residual=bool(abs(student[i])>3), flag_leverage=bool(leverage[i]>2*k/n),
                        flag_cook=bool(cook[i]>4/n)) for i,r in enumerate(rows)]
    return dict(n=n, k=k, residual_df=n-k, cluster_count=g, cluster_df=g-1,
                reference_town=reference, cr1_correction=correction, coefficients=result,
                r_squared=float(1-resid@resid/np.sum((y-y.mean())**2)), mse=mse,
                condition_number=float(np.linalg.cond(X)), diagnostics=diagnostics)


def set_plot_style():
    preferred = Path('C:/Windows/Fonts/msyh.ttc')
    if preferred.exists():
        font_manager.fontManager.addfont(str(preferred))
        family = font_manager.FontProperties(fname=str(preferred)).get_name()
    else:
        family = 'DejaVu Sans'
    plt.rcParams.update({'font.family':family, 'axes.unicode_minus':False,
                         'font.size':10, 'axes.titlesize':11, 'axes.labelsize':10,
                         'xtick.labelsize':9, 'ytick.labelsize':9,
                         'figure.facecolor':'white', 'text.color':COLORS['ink'],
                         'axes.labelcolor':COLORS['ink'], 'axes.edgecolor':COLORS['gray'],
                         'xtick.color':COLORS['ink'], 'ytick.color':COLORS['ink'],
                         'axes.spines.top':False,
                         'axes.spines.right':False, 'savefig.facecolor':'white'})


def save(fig, filename):
    fig.savefig(FIG/filename, dpi=300, bbox_inches='tight')
    plt.close(fig)


def make_plots(records, grouped, result):
    set_plot_style()
    fig, ax = plt.subplots(figsize=(9,4.7))
    ax.set_xlim(0,10);ax.set_ylim(0,5);ax.axis('off')
    def box(x,y,w,h,text,tone='navy',fill='pale_blue'):
        ax.add_patch(FancyBboxPatch((x,y),w,h,boxstyle='round,pad=0.08',facecolor=COLORS[fill],edgecolor=COLORS[tone],linewidth=1.2))
        ax.text(x+w/2,y+h/2,text,ha='center',va='center',fontsize=10,linespacing=1.6,color=COLORS['ink'])
    def arrow(a,b):ax.annotate('',xy=b,xytext=a,arrowprops=dict(arrowstyle='->',color=COLORS['navy'],lw=1.2))
    box(2.25,4.12,5.5,.63,'335条真实地块记录：面积、疫情类别、乡镇、村/工区')
    box(2.25,3.13,5.5,.62,'输入核对、变量定义与描述统计')
    arrow((5,4.1),(5,3.78))
    box(.22,1.81,4.25,.82,'抽样估计分支：新增37条、结转63条\n层内简单随机不放回抽样','teal','pale_teal')
    box(5.52,1.81,4.25,.82,'分组分析分支：使用完整335条\n均值差、Welch检验、乡镇调整回归','coral','pale_coral')
    arrow((3.6,3.11),(2.35,2.65));arrow((6.4,3.11),(7.65,2.65))
    box(.22,.58,4.25,.76,'估计总面积、标准误和区间\n用完整清单合计核验误差','teal','pale_teal')
    box(5.52,.58,4.25,.76,'模型诊断、村级CR1与逐村删除核查\n区分描述事实与模型推断','coral','pale_coral')
    arrow((2.35,1.79),(2.35,1.37));arrow((7.65,1.79),(7.65,1.37))
    save(fig,'图3-1_研究技术路线_Python.png')

    fig, axes = plt.subplots(1,2,figsize=(9,3.6),gridspec_kw={'width_ratios':[1.35,1]})
    bins = np.arange(0,351,25)
    for group, color, style in [('新增',COLORS['coral'],'-'),('结转',COLORS['teal'],'--')]:
        axes[0].hist(grouped[group], bins=bins, weights=np.full(len(grouped[group]),1/len(grouped[group])),
                     histtype='step',linewidth=1.7,linestyle=style,color=color,label=f'{group}（n={len(grouped[group])}）')
    axes[0].set(xlabel='地块面积（亩）',ylabel='组内记录比例',title='相同组距，按各组样本量标准化')
    axes[0].legend(frameon=False,fontsize=9)
    axes[0].yaxis.set_major_formatter(matplotlib.ticker.PercentFormatter(1))
    boxes=axes[1].boxplot([grouped[g] for g in GROUPS],tick_labels=GROUPS,patch_artist=True,
                    medianprops=dict(color=COLORS['navy'],linewidth=1.7),
                    whiskerprops=dict(color=COLORS['navy']),capprops=dict(color=COLORS['navy']),
                    flierprops=dict(marker='o',markersize=3,markerfacecolor='white',markeredgecolor=COLORS['navy']))
    for patch,key in zip(boxes['boxes'],['coral','teal']):patch.set_facecolor(COLORS[key]);patch.set_alpha(.32);patch.set_edgecolor(COLORS[key])
    axes[1].set(ylabel='地块面积（亩）',title='箱线图：中位数、四分位距与须外值',ylim=(0,365))
    fig.tight_layout(w_pad=2)
    save(fig,'图3-2_面积分布与箱线图_Python.png')

    fig, axes = plt.subplots(1,2,figsize=(9,3.5),gridspec_kw={'width_ratios':[1,1.35]})
    xx=np.arange(2);width=.32
    pop=[len(grouped[g]) for g in GROUPS];sample=[SAMPLE_N[g] for g in GROUPS]
    axes[0].bar(xx-width/2,pop,width,color=[COLORS['pale_coral'],COLORS['pale_teal']],edgecolor=COLORS['navy'],label='登记总体（浅色）')
    axes[0].bar(xx+width/2,sample,width,color=[COLORS['coral'],COLORS['teal']],edgecolor=COLORS['navy'],label='抽中记录（实色）')
    for i in range(2):
        axes[0].text(i-width/2,pop[i]+3,str(pop[i]),ha='center',fontsize=9)
        axes[0].text(i+width/2,sample[i]+3,str(sample[i]),ha='center',fontsize=9)
    axes[0].set_xticks(xx,GROUPS);axes[0].set(ylabel='地块数量（个）',ylim=(0,245),title='预先固定的分层样本量')
    axes[0].legend(frameon=False,fontsize=9)
    s=result['sampling']
    axes[1].errorbar([s['estimate']],[0],xerr=[[s['estimate']-s['ci_low']],[s['ci_high']-s['estimate']]],
                     fmt='o',color=COLORS['blue'],capsize=6,elinewidth=1.5)
    axes[1].axvline(s['benchmark_total'],color=COLORS['navy'],ls='--',lw=1.4,label='完整清单合计')
    axes[1].set(yticks=[],xlabel='登记总面积（亩）',title='一次真实抽样的估计值与近似95%区间',ylim=(-.8,.8))
    axes[1].text(s['estimate'],.25,f"估计 {s['estimate']:,.2f}",ha='center',fontsize=9)
    axes[1].legend(frameon=False,fontsize=9,loc='lower left')
    axes[1].ticklabel_format(axis='x',style='plain',useOffset=False)
    fig.tight_layout(w_pad=2)
    save(fig,'图3-3_分层抽样与总量估计_Python.png')

    w=result['welch'];m1=result['regression']['unadjusted']['coefficients'][1];m2=result['regression']['town_adjusted']['coefficients'][1]
    items=[('未调整：Welch（独立假设）',w['difference'],w['ci_low'],w['ci_high']),
           ('未调整：村级CR1',m1['coefficient'],m1['ci_cluster_low'],m1['ci_cluster_high']),
           ('乡镇调整：村级CR1',m2['coefficient'],m2['ci_cluster_low'],m2['ci_cluster_high'])]
    fig,ax=plt.subplots(figsize=(8.3,3.1))
    for i,(_,b,lo,hi) in enumerate(items):
        color=[COLORS['blue'],COLORS['teal'],COLORS['coral']][i]
        ax.errorbar(b,i,xerr=[[b-lo],[hi-b]],fmt=['o','s','D'][i],color=color,capsize=5,
                    markerfacecolor='white' if i<2 else color)
        ax.annotate(f'{b:.3f}',(b,i),xytext=(0,10),textcoords='offset points',ha='center',fontsize=9)
    ax.axvline(0,color=COLORS['gray'],ls='--',lw=1)
    ax.set_yticks(range(3),[x[0] for x in items]);ax.invert_yaxis()
    ax.set(xlabel='新增减结转的面积差／新增系数（亩），附95%模型区间',ylim=(2.5,-.6))
    fig.tight_layout()
    save(fig,'图3-5_均值差与乡镇调整_Python.png')

    dd=result['regression']['town_adjusted']['diagnostics']
    fitted=np.array([d['fitted'] for d in dd]);res=np.array([d['residual'] for d in dd])
    fig,axes=plt.subplots(1,2,figsize=(9,3.6))
    axes[0].scatter(fitted,res,s=12,facecolors='none',edgecolors=COLORS['teal'],linewidths=.7)
    axes[0].axhline(0,color=COLORS['coral'],ls='--',lw=1)
    axes[0].set(xlabel='乡镇调整模型拟合值（亩）',ylabel='残差（亩）',title='残差与拟合值')
    (theory,ordered),(slope,intercept,_)=stats.probplot(res,dist='norm')
    axes[1].scatter(theory,ordered,s=10,facecolors='none',edgecolors=COLORS['coral'],linewidths=.7)
    axes[1].plot(theory,intercept+slope*theory,color=COLORS['navy'],ls='--',lw=1)
    axes[1].set(xlabel='标准正态理论分位数',ylabel='有序残差（亩）',title='残差正态Q-Q图')
    fig.tight_layout(w_pad=2)
    save(fig,'图3-6_回归诊断_Python.png')


def main():
    OUT.mkdir(exist_ok=True);FIG.mkdir(exist_ok=True)
    with INPUT.open(encoding='utf-8-sig',newline='') as f:
        records=list(csv.DictReader(f))
    for i,r in enumerate(records):
        r['plot_area_mu']=float(r['plot_area_mu']);r['is_new']=int(r['is_new'])
        r['source_pdf_page']=int(r['source_pdf_page']);r['input_excel_row']=i+2
    records.sort(key=lambda r:r['record_id'])
    assert len(records)==335 and len({r['record_id'] for r in records})==335
    assert all(r['plot_area_mu']>0 and r['group'] in GROUPS and r['township'] in TOWNS for r in records)
    assert all(r['is_new']==int(r['group']=='新增') for r in records)
    grouped={g:np.array([r['plot_area_mu'] for r in records if r['group']==g]) for g in GROUPS}
    assert [len(grouped[g]) for g in GROUPS]==[125,210]
    descriptors=[summary(g,grouped[g]) for g in GROUPS]+[summary('全部',[r['plot_area_mu'] for r in records])]

    rng=np.random.Generator(np.random.PCG64(SEED))
    selected=[];strata=[]
    for group in GROUPS:
        population=[r for r in records if r['group']==group]
        chosen_index=np.sort(rng.choice(len(population),size=SAMPLE_N[group],replace=False))
        chosen=[population[int(i)] for i in chosen_index]
        values=np.array([r['plot_area_mu'] for r in chosen]);N=len(population);n=len(chosen)
        variance=float(values.var(ddof=1))
        strata.append(dict(group=group,N=N,n=n,mean=float(values.mean()),variance=variance,
                           sampling_fraction=n/N,weight=N/n,total_estimate=float(N*values.mean()),
                           variance_contribution=float(N*N*(1-n/N)*variance/n)))
        for r in chosen:
            selected.append(dict(sample_order=len(selected)+1,record_id=r['record_id'],group=group,
                                 input_excel_row=r['input_excel_row'],plot_area_mu=r['plot_area_mu'],
                                 weight=N/n,township=r['township'],cluster_id=r['cluster_id'],
                                 source_pdf_page=r['source_pdf_page']))
    estimate=sum(h['total_estimate'] for h in strata)
    estimated_var=sum(h['variance_contribution'] for h in strata)
    se=float(np.sqrt(estimated_var));z=float(stats.norm.ppf(1-ALPHA/2))
    benchmark=float(sum(r['plot_area_mu'] for r in records))
    sampling=dict(seed=SEED,rng='NumPy Generator(PCG64)',sort_before_draw='record_id ascending; 新增 then 结转',
                  strata=strata,estimate=estimate,estimated_variance=estimated_var,se=se,z_critical=z,
                  ci_low=estimate-z*se,ci_high=estimate+z*se,benchmark_total=benchmark,
                  signed_relative_error=(estimate-benchmark)/benchmark,
                  absolute_relative_error=abs(estimate-benchmark)/benchmark,
                  covers_benchmark=bool(estimate-z*se<=benchmark<=estimate+z*se),selected=selected)

    a,b=(grouped[g] for g in GROUPS);n1,n0=len(a),len(b)
    v1,v0=float(a.var(ddof=1)),float(b.var(ddof=1));difference=float(a.mean()-b.mean())
    sed=float(np.sqrt(v1/n1+v0/n0))
    df=float((v1/n1+v0/n0)**2/((v1/n1)**2/(n1-1)+(v0/n0)**2/(n0-1)))
    test=stats.ttest_ind(a,b,equal_var=False,alternative='two-sided',nan_policy='raise')
    critical=float(stats.t.ppf(1-ALPHA/2,df))
    assert np.isclose(float(test.statistic),difference/sed) and np.isclose(float(test.df),df)
    welch=dict(difference=difference,se=sed,df=df,t=float(test.statistic),p=float(test.pvalue),
               t_critical=critical,ci_low=difference-critical*sed,ci_high=difference+critical*sed)
    m1=ols(records,False);m2=ols(records,True)
    # 二元自变量回归的斜率必须等于新增减结转的清单均值差。
    assert np.isclose(m1['coefficients'][1]['coefficient'],difference,atol=1e-10)
    direct=stats.linregress([r['is_new'] for r in records],[r['plot_area_mu'] for r in records])
    assert np.isclose(direct.slope,m1['coefficients'][1]['coefficient'])
    # FWL复核：先分别对乡镇去均值，再以去均值后的变量计算新增系数。
    yd=[];xd=[]
    for t in TOWNS:
        rr=[r for r in records if r['township']==t]
        yy=np.array([r['plot_area_mu'] for r in rr]);xx=np.array([r['is_new'] for r in rr])
        yd.extend(yy-yy.mean());xd.extend(xx-xx.mean())
    fwl=float(np.dot(xd,yd)/np.dot(xd,xd))
    assert np.isclose(fwl,m2['coefficients'][1]['coefficient'],atol=1e-10)
    loov=[]
    for c in sorted({r['cluster_id'] for r in records}):
        remain=[r for r in records if r['cluster_id']!=c]
        coefficient=ols(remain,True,detailed=False)
        loov.append(dict(omitted_cluster=c,remaining_n=len(remain),coefficient=coefficient))
    diag_groups=[]
    for g in GROUPS:
        sw=stats.shapiro(grouped[g])
        diag_groups.append(dict(group=g,shapiro_w=float(sw.statistic),shapiro_p=float(sw.pvalue)))
    lev=stats.levene(a,b,center='median')
    cross=[]
    for t in TOWNS:
        item={'township':t}
        for g,prefix in [('新增','new'),('结转','carryover')]:
            vals=[r['plot_area_mu'] for r in records if r['township']==t and r['group']==g]
            item[prefix+'_n']=len(vals);item[prefix+'_sum']=float(sum(vals))
            item[prefix+'_mean']=float(np.mean(vals)) if vals else None
        cross.append(item)
    result=dict(protocol=dict(alpha=ALPHA,confidence=1-ALPHA,seed=SEED,sample_n=SAMPLE_N,
                              population_n=335,town_reference=TOWNS[0],group_direction='新增减结转',
                              sampling_scope='登记清单有限总体',inference_scope='模型假设下的探索性分析'),
                software=dict(python=sys.version.split()[0],numpy=np.__version__,scipy=scipy.__version__,
                              matplotlib=matplotlib.__version__,platform=platform.platform()),
                created_at=datetime.now().astimezone().isoformat(),source_url=SOURCE,
                input_csv_sha256=hashlib.sha256(INPUT.read_bytes()).hexdigest(),
                records=records,descriptors=descriptors,sampling=sampling,welch=welch,
                regression=dict(unadjusted=m1,town_adjusted=m2,fwl_coefficient=fwl),
                diagnostics=dict(group_normality=diag_groups,levene_statistic=float(lev.statistic),
                                 levene_p=float(lev.pvalue),leave_one_cluster_out=loov,
                                 loov_min=min(v['coefficient'] for v in loov),
                                 loov_max=max(v['coefficient'] for v in loov)),town_cross=cross)
    (OUT/'计算结果.json').write_text(json.dumps(result,ensure_ascii=False,indent=2,allow_nan=False),encoding='utf-8')
    write_csv('固定种子抽样记录.csv',selected)
    write_csv('描述统计.csv',descriptors)
    regression_rows=[]
    for model_name,model in [('未调整',m1),('乡镇调整',m2)]:
        for coef in model['coefficients']:
            regression_rows.append({'model':model_name,**coef})
    write_csv('回归结果.csv',regression_rows)
    make_plots(records,grouped,result)
    print(json.dumps({'output':str(OUT),'sample_estimate':estimate,'sample_se':se,
                      'sampling_interval':[sampling['ci_low'],sampling['ci_high']],
                      'sampling_relative_error':sampling['signed_relative_error'],
                      'welch':welch,'unadjusted_cluster':m1['coefficients'][1],
                      'town_adjusted_cluster':m2['coefficients'][1],
                      'loov_range':[result['diagnostics']['loov_min'],result['diagnostics']['loov_max']],
                      'software':result['software']},ensure_ascii=False,indent=2))


if __name__=='__main__':
    main()
