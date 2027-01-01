"""将论文的真实明细与已核验计算结果生成可离线打开的展示系统。仅使用Python标准库。"""
from pathlib import Path
import csv, json, hashlib

HERE = Path(__file__).resolve().parent
BASE = HERE.parent / '方案设计'
source = BASE / 'data' / '清流县疫情小班_分析数据.csv'
result_file = BASE / '第三章分析' / '计算结果.json'
results = json.loads(result_file.read_text(encoding='utf-8'))
assert hashlib.sha256(source.read_bytes()).hexdigest() == results['input_csv_sha256'], '明细已变化，请先重新运行论文统计分析，避免混用旧结果。'
with source.open(encoding='utf-8-sig', newline='') as f:
    rows = list(csv.DictReader(f))
for row in rows:
    row['plot_area_mu'] = float(row['plot_area_mu'])
assert len(rows) == 335 and round(sum(r['plot_area_mu'] for r in rows), 2) == 33795.97
sampling = {k: v for k, v in results['sampling'].items() if k != 'selected'}
models = []
w = results['welch']
models.append(dict(name='Welch（独立假设）', coefficient=w['difference'], p=w['p'], low=w['ci_low'], high=w['ci_high']))
for key, name in [('unadjusted', '未调整乡镇 · 村级CR1'), ('town_adjusted', '乡镇调整 · 村级CR1')]:
    c = next(x for x in results['regression'][key]['coefficients'] if x['term'] == 'is_new')
    models.append(dict(name=name, coefficient=c['coefficient'], p=c['p_cluster'], low=c['ci_cluster_low'], high=c['ci_cluster_high']))
payload = dict(records=rows, sampling=sampling, models=models,
               sample_ids=[x['record_id'] for x in results['sampling']['selected']],
               source_url=results['source_url'], input_sha256=results['input_csv_sha256'],
               towns=[x['township'] for x in results['town_cross']])
data = json.dumps(payload, ensure_ascii=False, separators=(',', ':')).replace('<', '\\u003c')
html = (HERE / 'app_template.html').read_text(encoding='utf-8').replace('__PAYLOAD__', data)
(HERE / 'index.html').write_text(html, encoding='utf-8')
print('已生成：', HERE / 'index.html')
