"""绘制2019—2024年全国病虫害总类和典型种类，输出逐点来源及绘图数据。"""
from pathlib import Path
from decimal import Decimal, ROUND_HALF_UP
import csv
import json
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from matplotlib import font_manager

OUT = Path(__file__).resolve().parents[1] / '第一章资料'
STEM = '图1-1_全国林业病虫害_2019-2024年'
D = Decimal
YEARS = list(range(2019, 2025))
ECO = {
    2019: ('202006/P020200602509464172096.pdf', '49'),
    2020: ('202105/P020210526572756184785.pdf', '51'),
    2021: ('202205/P020220608338202870777.pdf', '49'),
    2022: ('202305/P020230529570623593284.pdf', '67'),
    2023: ('202406/P020240604551536165161.pdf', '70'),
    2024: ('202506/P020250604527010717462.pdf', '135'),
}
ECO_ROOT = 'https://www.mee.gov.cn/hjzl/sthjzk/zghjzkgb/'
SOURCE = {
    'report2019': 'https://www.njsunshine.com/h-nd-22.html',
    'pwd2020_2022': 'https://www.forestry.gov.cn/c/www/lcdt/501503.jhtml',
    'pwd2021_decrease': 'https://www.forestry.gov.cn/html/main/main_4461/20220718155150659856255/file/20220718155323666339061.pdf',
    'brief2023': 'https://www.forestry.gov.cn/u/cms/fkzx/202410/15105028m3yw.pdf',
    'brief2024': 'https://www.forestry.gov.cn/u/cms/fkzx/202503/13103523urd7.pdf',
    'us2020': 'https://cdn.sciengine.com/doi/pdf/F8AD37B4CB2C4027B152C50E05425CA7',
    'us2021': 'https://m.fx361.com/news/2022/1221/13901749.html',
    'us2022': 'https://www.gwgpac.org/page218?article_id=1446',
}


def q(value):
    return str(value.quantize(D('0.01'), rounding=ROUND_HALF_UP))


def build_records():
    records = []
    def add(name, year, original, unit, url, location, method='直接公布值'):
        value = D(original) / 15 if unit == '万亩' else D(original)
        records.append({'类别': name, '年份': year, '发生面积_万公顷': q(value),
                        '原始公布值': original, '原始单位': unit, '处理方式': method,
                        '来源位置': location, '来源链接': url})

    broad = {
        '林业虫害（总类）': ['811.46', '790.62', '776.65', '729.7', '677.7', '639.2'],
        '林业病害（总类）': ['229.54', '295.14', '284.74', '263.0', '225.0', '213.7'],
    }
    for name, values in broad.items():
        for year, val in zip(YEARS, values):
            path, page = ECO[year]
            add(name, year, val, '万公顷', ECO_ROOT + path,
                f'{year}中国生态环境状况公报，印刷页{page}，森林灾害')

    for year, val, key in [(2019, '1671.88', 'report2019'), (2020, '2713.82', 'pwd2020_2022'),
                           (2022, '2267.27', 'pwd2020_2022'), (2023, '1834.03', 'brief2023'),
                           (2024, '1583.45', 'brief2024')]:
        add('松材线虫病', year, val, '万亩', SOURCE[key],
            '年度发生情况；2023、2024为简报印刷页2', '万亩÷15，换算为万公顷')
    # 2021年的面积由两条公开的实际统计作算术核验，不使用同比百分比回算。
    add('松材线虫病', 2021, str(D('2713.82') - D('139.07')), '万亩',
        SOURCE['pwd2020_2022'] + ' ; ' + SOURCE['pwd2021_decrease'],
        '2020年面积2713.82万亩；2021年秋季普查同比减少139.07万亩，整改进展报告PDF第64页',
        '2021面积=(2713.82−139.07)÷15=171.65万公顷；两条已公布实际统计的算术核验')

    for year, val, unit, key, loc in [
        (2019, '1153.30', '万亩', 'report2019', '2019年发生情况第一部分'),
        (2020, '74.64', '万公顷', 'us2020', '刘瑞霞等，林业科学研究2022，35(6)，第101页'),
        (2021, '73.14', '万公顷', 'us2021', '刘枫、李群，沈阳农业大学学报2022，53(5)，引言'),
        (2022, '1014.79', '万亩', 'us2022', '全国绿化委员会办公室，绿化简报2023年第4期，防控工作成效'),
        (2023, '932.85', '万亩', 'brief2023', '简报印刷页2'),
        (2024, '857.63', '万亩', 'brief2024', '简报印刷页2'),
    ]:
        add('美国白蛾', year, val, unit, SOURCE[key], loc,
            '万亩÷15，换算为万公顷' if unit == '万亩' else '直接公布的年度面积')
    assert len(records) == 24
    for name in [*broad, '松材线虫病', '美国白蛾']:
        assert sorted(r['年份'] for r in records if r['类别'] == name) == YEARS
    order = {name: i for i, name in enumerate([*broad, '松材线虫病', '美国白蛾'])}
    return sorted(records, key=lambda r: (order[r['类别']], r['年份']))


def main():
    OUT.mkdir(exist_ok=True)
    rows = build_records()
    names = ['林业虫害（总类）', '林业病害（总类）', '松材线虫病', '美国白蛾']
    lookup = {(r['类别'], r['年份']): r for r in rows}
    wide = [{'年份': y, **{n + '_万公顷': lookup[n, y]['发生面积_万公顷'] for n in names}} for y in YEARS]
    for suffix, data in [('_绘图数据.csv', wide), ('_逐点来源.csv', rows)]:
        with (OUT / (STEM + suffix)).open('w', encoding='utf-8-sig', newline='') as f:
            writer = csv.DictWriter(f, fieldnames=data[0]); writer.writeheader(); writer.writerows(data)
    meta = {
        '时间范围': '2019—2024年，连续6年', '序列数': 4, '数据点数': 24,
        '单位': '万公顷', '换算': '1公顷=15亩，原万亩数值除以15；仅统一单位和展示小数位数',
        '分类关系': '林业病害总类包含松材线虫病，林业虫害总类包含美国白蛾；四条线不是四个互斥类别，不相加。',
        '精度': '源资料有的只保留一位小数，绘图统一展示两位不表示原统计精度提高。',
        '2021松材线虫病': '2020年实际面积减2021年公布实际减少量；未用降幅或趋势模型补值。',
        '适用范围': '各来源定义的全国年度发生面积；面积不等同于病死株数、成灾面积或经济损失。',
        '处理限制': '无预测值，无插值，无曲线平滑；折线仅连接年度点。全国背景资料不并入清流县335条登记地块。',
        '数据': rows,
    }
    (OUT / (STEM + '_来源与口径.json')).write_text(json.dumps(meta, ensure_ascii=False, indent=2), encoding='utf-8')

    font_manager.fontManager.addfont(r'C:\Windows\Fonts\simsun.ttc')
    font_manager.fontManager.addfont(r'C:\Windows\Fonts\times.ttf')
    plt.rcParams.update({'font.family': ['Times New Roman', 'SimSun'], 'font.size': 11,
                         'axes.unicode_minus': False, 'svg.fonttype': 'none', 'pdf.fonttype': 42,
                         'axes.linewidth': .75})
    fig, ax = plt.subplots(figsize=(6.8, 4.25))
    fig.subplots_adjust(left=.115, right=.96, bottom=.15, top=.96)
    colors = ['#4477AA', '#228833', '#EE7733', '#AA66AA']
    markers = ['o', 's', '^', 'D']
    for name, color, marker in zip(names, colors, markers):
        values = [float(lookup[name, y]['发生面积_万公顷']) for y in YEARS]
        ax.plot(YEARS, values, label=name, color=color, marker=marker, markersize=4.6,
                linewidth=1.6, markeredgewidth=.8, zorder=3)
        ax.annotate(f'{values[-1]:.2f}', (2024, values[-1]), xytext=(8, 0),
                    textcoords='offset points', va='center', fontsize=9.5, color=color)
    ax.set(xlim=(2018.75, 2024.68), ylim=(0, 900), xlabel='年份', ylabel='发生面积（万公顷）')
    ax.set_xticks(YEARS); ax.set_yticks(range(0, 901, 100))
    ax.tick_params(direction='in', length=4, top=True, right=True, labelsize=10.5)
    for spine in ax.spines.values(): spine.set_color('#333333')
    ax.legend(loc='upper right', frameon=False, fontsize=10, labelspacing=.45,
              handlelength=2.4, borderaxespad=.6)
    for ext in ['png', 'svg', 'pdf']:
        fig.savefig(OUT / (STEM + '.' + ext), dpi=400, facecolor='white')
    plt.close(fig)
    print(OUT / (STEM + '.png'))


if __name__ == '__main__':
    main()
