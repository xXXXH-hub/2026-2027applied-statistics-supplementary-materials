"""从官方网页提取真实疫情小班记录，并与官方PDF逐条核对。

只整理观测值，不生成模拟观测，不按汇总数调整明细。
直接运行本脚本即可；原件和中间文件使用系统临时目录，不保留在data中。
"""
from pathlib import Path
from decimal import Decimal
from collections import Counter
from datetime import datetime, timezone
import argparse
import atexit
import hashlib
import os
import shutil
import subprocess
import tempfile
import urllib.request
import csv
import json
import re
import statistics
import sys

from lxml import html as LH
import pdfplumber

sys.stdout.reconfigure(encoding='utf-8')
BASE = Path(__file__).resolve().parents[1]
DATA = BASE / 'data'
DATA.mkdir(parents=True, exist_ok=True)
parser = argparse.ArgumentParser(description='整理清流县真实疫情小班数据，仅保留最终Excel、CSV和说明')
parser.add_argument('--work-dir', type=Path, help='可选的诊断工作目录；默认使用结束后清理的系统临时目录')
options = parser.parse_args()
if options.work_dir is None:
    _temporary = tempfile.TemporaryDirectory(prefix='qingliu-processing-')
    atexit.register(_temporary.cleanup)
    WORK = Path(_temporary.name)
else:
    WORK = options.work_dir.resolve()
    if WORK == DATA.resolve() or DATA.resolve() in WORK.parents:
        raise ValueError('工作目录不能放在data内，以免混入中间文件')
    WORK.mkdir(parents=True, exist_ok=True)
RAW = WORK / 'raw'
RAW.mkdir(parents=True, exist_ok=True)
PAGE_URL = 'https://www.fjql.gov.cn/zfxxgkzl/zfxxgkml/fggzhgfxwj/202408/t20240814_2050698.htm'
PDF_FILE = RAW / '清流县2025年度防控方案_官方原件.pdf'
SOURCE_ID = 'QL-GOV-2024-009-T3_1'
PDF_URL = 'https://www.fjql.gov.cn/zfxxgkzl/zfxxgkml/fggzhgfxwj/202408/P020241218347719313148.pdf'
source_manifest = []
for source_url, source_path in [
    (PAGE_URL, RAW / '清流县2025年度防控方案_官方网页.html'),
    (PDF_URL, PDF_FILE),
]:
    if not source_path.exists():
        request = urllib.request.Request(source_url, headers={'User-Agent': 'Mozilla/5.0'})
        with urllib.request.urlopen(request, timeout=45) as response:
            source_path.write_bytes(response.read())
    body = source_path.read_bytes()
    source_manifest.append({'url': source_url, 'bytes': len(body),
        'sha256': hashlib.sha256(body).hexdigest(), 'checked_utc': datetime.now(timezone.utc).isoformat()})

def txt(value):
    return re.sub(r'\s+', '', value or '')

def num(value):
    s = txt(value)
    return None if not s else Decimal(s.replace(',', ''))

def native(value):
    if isinstance(value, Decimal):
        return int(value) if value == value.to_integral_value() else float(value)
    return value

def write_csv(path, fields, rows):
    with path.open('w', newline='', encoding='utf-8-sig') as stream:
        writer = csv.DictWriter(stream, fieldnames=fields)
        writer.writeheader()
        for row in rows:
            writer.writerow({k: native(row.get(k)) for k in fields})

def norm_town(value):
    if value.startswith('灵地') or value == '邓家':
        return '灵地镇'
    return {'余朋': '余朋乡', '沙芜': '沙芜乡', '赖坊': '赖坊镇', '李家': '李家乡',
            '田源': '田源乡', '嵩口': '嵩口镇', '长校': '长校镇'}[value]

def identity(row):
    return tuple(row[k] for k in ['township_raw', 'village', 'forest_compartment', 'large_compartment', 'small_compartment'])

def parse_cells(cells, location, state):
    c = [txt(x) for x in cells]
    # 网页中5条完整数值记录省略了最末的空白备注单元格；PDF该列为空。
    if len(c) == 11 and re.fullmatch(r'\d{3}', c[2]) and re.fullmatch(r'\d+', c[3]):
        c.append('')
    if len(c) != 12:
        return None
    is_leaf = bool(re.fullmatch(r'\d{3}', c[2]) and re.fullmatch(r'\d+', c[3]) and re.match(r'^\d', c[4]))
    if c[0] and not is_leaf and c[0] not in ['乡镇、场', '疫情发生情况']:
        if c[0] in ['余朋', '沙芜', '赖坊', '李家', '灵地', '灵地（邓家）', '灵地(邓家)', '田源', '嵩口', '长校']:
            state['town'] = c[0].replace('(', '（').replace(')', '）')
            state['village'] = ''
    if not is_leaf:
        return None
    if c[0]:
        state['town'] = c[0]
    if c[1]:
        state['village'] = c[1]
    if not state['town'] or not state['village']:
        raise ValueError(f'缺少地区归属: {location} {c}')
    row = dict(township_raw=state['town'], village=state['village'], forest_compartment=c[2],
               large_compartment=c[3], small_compartment=c[4], species_composition_raw=c[5],
               forest_category_raw=c[6], plot_area_mu=num(c[7]), carryover_area_mu_raw=num(c[8]),
               new_area_mu_raw=num(c[9]), felling_plan_mu_raw=num(c[10]), source_note=c[11], **location)
    return row

document = LH.fromstring((RAW / '清流县2025年度防控方案_官方网页.html').read_text(encoding='utf-8'))
tables = document.xpath('//table')
table = tables[5]
assert '附表3-1' in ''.join(table.itertext())
assert '小班面积' in ''.join(table.itertext())
state = {'town': '', 'village': ''}
html_records, source_totals = [], []
source_rows = table.xpath('./tr|./tbody/tr')
for index, tr in enumerate(source_rows, 1):
    c = [txt(''.join(x.itertext())) for x in tr.xpath('./td|./th')]
    location = {'source_table_row': index}
    row = parse_cells(c, location, state)
    if row:
        html_records.append(row)
    elif len(c) == 12 and index >= 5 and re.fullmatch(r'\d+', c[4] or ''):
        source_totals.append(dict(source_table_row=index, township_raw=c[0] or '全县', reported_records=int(c[4]),
                                  reported_area_mu=num(c[7]), reported_carryover_mu=num(c[8]), reported_new_mu=num(c[9])))

pdf_records = []
pdf_raw_tables = []
state = {'town': '', 'village': ''}
with pdfplumber.open(PDF_FILE) as pdf:
    for page_number in range(29, 43):
        page = pdf.pages[page_number - 1]
        if page_number == 29:
            extracted_tables = page.extract_tables()
        else:
            # 续页首行上边框缺省。根据该页现有列线和首行文字位置补充提取边界，
            # 只改变提取参数，不修改PDF，也不补造表格内容。
            detected = page.find_tables()[0]
            xs = sorted({v for cell in detected.rows[0].cells if cell for v in (cell[0], cell[2])})
            top = min(c['top'] for c in page.chars if c['text'].strip()) - 2
            extracted_tables = page.extract_tables({'vertical_strategy':'explicit','explicit_vertical_lines':xs,
                'horizontal_strategy':'lines','explicit_horizontal_lines':[top],'intersection_tolerance':5})
        for table_index, tab in enumerate(extracted_tables, 1):
            pdf_raw_tables.append({'page':page_number,'table_index':table_index,'rows':tab})
            for table_row, c in enumerate(tab, 1):
                row = parse_cells(c, {'source_pdf_page': page_number, 'source_pdf_table_row': table_row}, state)
                if row:
                    pdf_records.append(row)

assert len(html_records) == 335, len(html_records)
assert len({identity(x) for x in html_records}) == 335
(RAW / '附表3-1_PDF表格提取.json').write_text(json.dumps(pdf_raw_tables,ensure_ascii=False,indent=2),encoding='utf-8')
if len(pdf_records) != 335:
    print('PDF各页提取记录数', dict(Counter(r['source_pdf_page'] for r in pdf_records)))
    missing_pdf = [r for r in html_records if identity(r) not in {identity(p) for p in pdf_records}]
    print('未匹配数量',len(missing_pdf),'示例',json.dumps(missing_pdf[:2],ensure_ascii=False,default=native))
assert len(pdf_records) == 335, f'PDF提取记录数为{len(pdf_records)}，需检查提取方法'
pdf_map = {identity(x): x for x in pdf_records}
assert len(pdf_map) == 335
assert set(pdf_map) == {identity(x) for x in html_records}, '网页与PDF的小班主键集合不一致'

diffs = []
compare_fields = ['plot_area_mu', 'carryover_area_mu_raw', 'new_area_mu_raw', 'felling_plan_mu_raw',
                  'species_composition_raw', 'forest_category_raw']
for row in html_records:
    p = pdf_map[identity(row)]
    for field in compare_fields:
        if row[field] != p[field]:
            diffs.append({'key': '|'.join(identity(row)), 'field': field, 'html': native(row[field]), 'pdf': native(p[field])})
write_csv(WORK / '网页与PDF逐项差异.csv', ['key', 'field', 'html', 'pdf'], diffs)
# 面积与分组必须一致才继续。纯排版/标签差异另列核对文件，不静默覆盖。
assert not [x for x in diffs if x['field'] in compare_fields[:4]], diffs

records = []
for order, source in enumerate(html_records, 1):
    old, new = source['carryover_area_mu_raw'], source['new_area_mu_raw']
    old_nonzero, new_nonzero = old is not None and old > 0, new is not None and new > 0
    assert old_nonzero != new_nonzero, f'分组不是互斥且完备: {source}'
    assert (old or Decimal(0)) + (new or Decimal(0)) == source['plot_area_mu']
    group = '新增' if new_nonzero else '结转'
    p = pdf_map[identity(source)]
    r = {'record_id': f'QL-{order:04d}', 'group': group, 'is_new': int(new_nonzero),
         'plot_area_mu': source['plot_area_mu'], 'township': norm_town(source['township_raw']),
         'village': source['village'], 'cluster_id': norm_town(source['township_raw']) + '|' + source['village'],
         'forest_compartment': source['forest_compartment'], 'large_compartment': source['large_compartment'],
         'small_compartment': source['small_compartment'], 'species_composition_raw': source['species_composition_raw'],
         'forest_category_raw': source['forest_category_raw'], 'carryover_area_mu_raw': old, 'new_area_mu_raw': new,
         'felling_plan_mu_raw': source['felling_plan_mu_raw'], 'township_raw': source['township_raw'],
         'source_table_row': source['source_table_row'], 'source_pdf_page': p['source_pdf_page'],
         'source_pdf_table_row': p['source_pdf_table_row'], 'source_id': SOURCE_ID, 'source_note': source['source_note']}
    records.append(r)

assert Counter(r['group'] for r in records) == {'新增': 125, '结转': 210}
assert len({r['record_id'] for r in records}) == 335
assert len({r['cluster_id'] for r in records}) == 52
assert all(r['plot_area_mu'] > 0 for r in records)
fields = list(records[0])
write_csv(DATA / '清流县疫情小班_分析数据.csv', fields, records)
for group in ['新增', '结转']:
    write_csv(WORK / f'清流县疫情小班_{group}组.csv', fields, [r for r in records if r['group'] == group])
raw_fields = list(html_records[0])
write_csv(RAW / '附表3-1_网页原始记录.csv', raw_fields, html_records)
write_csv(RAW / '附表3-1_PDF原始记录.csv', list(pdf_records[0]), pdf_records)
write_csv(RAW / '附表3-1_官方汇总行.csv', list(source_totals[0]), source_totals)

summaries = []
for group in ['新增', '结转', '全部']:
    rr = records if group == '全部' else [r for r in records if r['group'] == group]
    values = [float(r['plot_area_mu']) for r in rr]
    import numpy as np
    summaries.append({'group': group, 'n': len(rr), 'area_sum_mu': sum(r['plot_area_mu'] for r in rr),
                      'mean_area_mu': statistics.mean(values), 'sd_area_mu': statistics.stdev(values),
                      'median_area_mu': statistics.median(values), 'min_area_mu': min(values),
                      'q1_area_mu': float(np.quantile(values, .25)), 'q3_area_mu': float(np.quantile(values, .75)),
                      'max_area_mu': max(values)})
write_csv(WORK / '分组描述统计.csv', list(summaries[0]), summaries)

town_order = ['余朋乡', '沙芜乡', '赖坊镇', '李家乡', '灵地镇', '田源乡', '嵩口镇', '长校镇']
cross = []
for town in town_order:
    for group in ['新增', '结转']:
        rr = [r for r in records if r['township'] == town and r['group'] == group]
        total = sum((r['plot_area_mu'] for r in rr), Decimal(0))
        cross.append({'township': town, 'group': group, 'n': len(rr), 'area_sum_mu': total,
                      'mean_area_mu': total / len(rr) if rr else None})
write_csv(WORK / '乡镇与疫情类别交叉统计.csv', list(cross[0]), cross)

reconcile = []
for s in source_totals:
    rr = records if s['township_raw'] == '全县' else [r for r in records if r['township_raw'] == s['township_raw']]
    actual = sum((r['plot_area_mu'] for r in rr), Decimal(0))
    actual_new = sum((r['new_area_mu_raw'] or Decimal(0) for r in rr), Decimal(0))
    actual_old = sum((r['carryover_area_mu_raw'] or Decimal(0) for r in rr), Decimal(0))
    reconcile.append({'township_raw': s['township_raw'], 'reported_n': s['reported_records'], 'detail_n': len(rr),
                      'reported_area_mu': s['reported_area_mu'], 'detail_area_mu': actual,
                      'difference_mu': actual - s['reported_area_mu'], 'reported_new_mu': s['reported_new_mu'],
                      'detail_new_mu': actual_new, 'reported_carryover_mu': s['reported_carryover_mu'],
                      'detail_carryover_mu': actual_old, 'treatment': '使用明细原值；保留官方汇总供核对'})
write_csv(WORK / '面积明细与官方汇总核对.csv', list(reconcile[0]), reconcile)

dictionary_spec = [
('record_id','整理记录编号','字符','无','按官方表中明细顺序编号；不是官方小班号'),
('group','疫情类别','类别','无','新增/结转；由对应面积列为正判定'),
('is_new','新增标记','整数','无','新增=1，结转=0；用于两组比较和回归'),
('plot_area_mu','疫情小班面积','数值','亩','主要因变量；保留网页原值，已与PDF逐条核对'),
('township','统一乡镇名称','类别','无','灵地（邓家）按官方说明并入灵地镇'),
('village','行政村或工区','字符','无','按原表连续空白延续同村；不是缺失值插补'),
('cluster_id','村级分组编号','字符','无','统一乡镇与村/工区名称拼接；52个分组，用于检查村内相关'),
('forest_compartment','林班号','字符','无','保留前导零；不能单独作为唯一主键'),
('large_compartment','大班号','字符','无','保留原编码和前导零'),
('small_compartment','小班号','字符','无','保留原编码和前导零；与地区及林班等联合识别'),
('species_composition_raw','原文树种组成','字符','无','仅去除排版空白；不擅自解码或修正树种比例'),
('forest_category_raw','原文森林类别','字符','无','保留原标注；不同名称尚未强行归并'),
('carryover_area_mu_raw','上年度结转面积原值','数值/空白','亩','原表空白保持空白；正值用于判为结转组'),
('new_area_mu_raw','本年度新增面积原值','数值/空白','亩','原表空白保持空白；正值用于判为新增组'),
('felling_plan_mu_raw','除治性采伐计划原值','数值/空白','亩','计划量；不得当作已完成或实际疫情发生量'),
('township_raw','原表乡镇分区','字符','无','保留灵地与灵地（邓家）的原始分别标注'),
('source_table_row','网页附表行号','整数','行','候选表5的DOM行号，含表题和汇总行；用于溯源'),
('source_pdf_page','官方PDF页码','整数','页','54页原件的1起始页码；本表为第29—42页'),
('source_pdf_table_row','PDF表内行号','整数','行','pdfplumber该页表格提取的1起始行号，含表头或汇总行'),
('source_id','来源编号','字符','无','对应README中的官方网页/PDF及哈希；原件由代码临时下载'),
('source_note','原文备注','字符/空白','无','保留原备注；没有备注时为空白'),
]
dictionary = [dict(field=a, label_cn=b, data_type=c, unit=d, definition=e) for a,b,c,d,e in dictionary_spec]
write_csv(WORK / '数据字典.csv', list(dictionary[0]), dictionary)

qa = [
    {'check':'网页表格结构补齐','expected':'缺省空备注单元格','actual':'第137—141行末尾补空白备注；不改变观测值','status':'已与PDF核对'},
    {'check':'网页明细记录数','expected':'335','actual':str(len(records)),'status':'一致'},
    {'check':'新增/结转记录数','expected':'125/210','actual':f"{sum(r['is_new'] for r in records)}/{sum(1-r['is_new'] for r in records)}",'status':'一致'},
    {'check':'地区与编码联合主键','expected':'335个唯一','actual':str(len({identity(r) for r in html_records}))+'个唯一','status':'一致'},
    {'check':'网页与PDF明细主键集合','expected':'完全一致','actual':'完全一致','status':'一致'},
    {'check':'网页与PDF面积及分组列','expected':'逐条相同','actual':'逐条相同','status':'一致'},
    {'check':'网页与PDF其他字段差异','expected':'0','actual':str(len(diffs)),'status':'一致' if not diffs else '详见差异文件'},
    {'check':'小班面积与所属类别面积','expected':'335条逐条相等','actual':'335条逐条相等','status':'一致'},
    {'check':'空白数值处理','expected':'保留原空白','actual':'原始结转、新增、计划列保持空白','status':'已保留'},
    {'check':'完整明细面积合计与官方汇总','expected':'33799亩','actual':str(sum(r['plot_area_mu'] for r in records))+'亩','status':'原件内部不完全一致；明细原值保留'},
    {'check':'数据统计时点','expected':'方案编制时现状','actual':'2024-07-23制发的2025年度防控方案附表；未赋造调查年份','status':'已注明'},
]
write_csv(WORK / '数据质量检查.csv', list(qa[0]), qa)

bundle = {'source_url': PAGE_URL, 'source_id': SOURCE_ID, 'document_issue_date': '2024-07-23',
          'document_plan_year': 2025, 'observation_time_label': '方案编制时公开登记的现状，非2025完整年实测',
          'records': records, 'raw_records': html_records, 'dictionary': dictionary, 'group_summaries': summaries,
          'town_group_summary': cross, 'reconciliation': reconcile, 'quality_checks': qa,
          'pdf_text_differences': diffs, 'source_manifest': source_manifest, 'prepared_utc': datetime.now(timezone.utc).isoformat()}
(WORK / '数据包.json').write_text(json.dumps(bundle, ensure_ascii=False, indent=2, default=native), encoding='utf-8')
print(json.dumps({'records':len(records),'groups':dict(Counter(r['group'] for r in records)),
                  'clusters':len({r['cluster_id'] for r in records}), 'area_sum':native(sum(r['plot_area_mu'] for r in records)),
                  'pdf_records':len(pdf_records),'pdf_differences':len(diffs),'summaries':summaries}, ensure_ascii=False, default=native, indent=2))

# 同一份JS构建源码在系统临时目录运行，依赖目录仅建立临时连接。
runtime = Path.home() / '.cache' / 'codex-runtimes' / 'codex-primary-runtime' / 'dependencies' / 'node'
node = Path(os.environ.get('QINGLIU_NODE_BIN', str(runtime / 'bin' / ('node.exe' if os.name == 'nt' else 'node'))))
modules = Path(os.environ.get('QINGLIU_NODE_MODULES', str(runtime / 'node_modules')))
if not node.is_file() or not modules.is_dir():
    raise RuntimeError('找不到Node或@oai/artifact-tool依赖；请按scripts/README.md设置运行环境')
build_dir = WORK / 'workbook-build'
build_dir.mkdir(exist_ok=True)
builder = build_dir / 'build_workbook.mjs'
shutil.copy2(BASE / 'scripts' / 'build_workbook.mjs', builder)
junction = build_dir / 'node_modules'
if junction.exists():
    raise RuntimeError('临时依赖连接已存在，请改用新的工作目录')
if os.name == 'nt':
    def ps_quote(value):
        return "'" + str(value).replace("'", "''") + "'"
    command = 'New-Item -ItemType Junction -Path ' + ps_quote(junction) + ' -Target ' + ps_quote(modules) + ' | Out-Null'
    subprocess.run(['powershell.exe', '-NoProfile', '-NonInteractive', '-Command', command], check=True)
else:
    junction.symlink_to(modules, target_is_directory=True)
environment = os.environ.copy()
environment['QINGLIU_PROJECT_DIR'] = str(BASE)
environment['QINGLIU_WORK_DIR'] = str(WORK)
try:
    subprocess.run([str(node), str(builder)], cwd=build_dir, env=environment, check=True)
finally:
    # 删除临时连接本身，绝不递归删除它指向的依赖目录。
    if os.name == 'nt':
        os.rmdir(junction)
    else:
        junction.unlink()

csv_path = DATA / '清流县疫情小班_分析数据.csv'
html_hash = source_manifest[0]['sha256']
pdf_hash = source_manifest[1]['sha256']
readme = f"""# 清流县新增与结转疫情小班数据

data目录仅保留三个最终文件：

- 清流县新增与结转疫情小班.xlsx：完整335条记录、新增125条、结转210条，以及描述统计、乡镇交叉汇总、变量字典和质量核对。
- 清流县疫情小班_分析数据.csv：335条完整准备数据，适合统计软件导入。
- README.md：来源、处理口径和代码使用说明。

## 来源与范围

[清流县政府官方方案]({PAGE_URL})，2024-07-23制发，名称为2025年度防控实施方案。使用附表3-1，PDF第29—42页。记录对应方案编制时登记现状，不能称为2025全年实测。

[官方PDF]({PDF_URL})

335条记录的面积、类别面积、计划面积、树种组成和森林类别已与PDF逐条核对。主要字段：group为新增/结转，is_new为1/0，plot_area_mu为小班面积（亩）；township统一乡镇，cluster_id标识村或工区。完整字段解释在Excel“变量字典”。

## 数据口径与已知差额

明细面积合计33795.97亩，其中新增11104.00亩、结转22691.97亩。官方汇总行为33799亩；保留-3.03亩差额说明，不按比例调整任何观测值。对应核对表在Excel“质量核对”。

原始空白保持空白，编码前导零保留。CSV采用UTF-8 BOM；导入时应将林班、大班、小班编码读为字符，避免Excel直接打开CSV时自动去掉前导零。

所有分组与描述统计按同一版本生成。修改数据后应重跑代码同步文件；Excel中的基本汇总公式可追溯到完整数据表。当前没有执行Welch检验、回归或抽样估计。

资料仅包含已登记疫情小班，不用于直接计算全部松林感染率或推断防治因果效果。采伐计划列属于计划量，不是实际发生面积。

## 处理代码

代码位于上一级scripts目录。运行prepare_data.py会临时下载官方原件、核验、整理，并调用build_workbook.mjs生成Excel；默认结束后清理原件、提取结果与JSON等临时文件。不会在data目录生成缓存或额外分组CSV。运行方式见scripts/README.md。

## 本次来源标识

- HTML SHA-256：{html_hash}
- PDF SHA-256：{pdf_hash}
- 分析CSV SHA-256：{hashlib.sha256(csv_path.read_bytes()).hexdigest()}
- 处理时间（UTC）：{bundle['prepared_utc']}
"""
(DATA / 'README.md').write_text(readme, encoding='utf-8')
print('最终文件：Excel工作簿、完整CSV、README；原件与中间文件未保存在data中。')

