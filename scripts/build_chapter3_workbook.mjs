import fs from 'node:fs/promises';
import path from 'node:path';
import {fileURLToPath} from 'node:url';
import {Workbook, SpreadsheetFile, FileBlob} from '@oai/artifact-tool';

const project=process.env.QINGLIU_CH3_PROJECT_DIR || path.resolve(path.dirname(fileURLToPath(import.meta.url)),'..');
const out=path.join(project,'第三章分析');
const review=process.env.QINGLIU_CH3_REVIEW_DIR || path.join(out,'.review');
await fs.mkdir(review,{recursive:true});
const b=JSON.parse(await fs.readFile(path.join(out,'计算结果.json'),'utf8'));
const theme=JSON.parse(await fs.readFile(path.join(project,'scripts','research_theme.json'),'utf8'));
const records=b.records,n=records.length,last=n+1;
const wb=Workbook.create({defaultFont:'Microsoft YaHei'});
const names=['描述统计','抽样估计','均值比较','乡镇构成','回归输出','参数与说明','分析输入','分组面积','回归输入'];
const sheets=Object.fromEntries(names.map(name=>[name,wb.worksheets.add(name)]));
const black='#000000',white='#FFFFFF';
const border={preset:'all',style:'thin',color:black};
const F='Microsoft YaHei';
function col(i){let s='';for(let j=i+1;j>0;j=Math.floor((j-1)/26))s=String.fromCharCode(65+(j-1)%26)+s;return s;}
function base(sh,range){sh.showGridLines=false;const r=sh.getRange(range);r.format.font={name:F,size:10,color:black};r.format.fill=white;r.format.rowHeight=22;r.format.verticalAlignment='center';}
function frame(sh,a){sh.getRange(a).format.borders=border;}
function header(sh,a){sh.getRange(a).format.font.bold=true;sh.getRange(a).format.horizontalAlignment='center';sh.getRange(a).format.wrapText=true;sh.getRange(a).format.rowHeight=38;frame(sh,a);}
function working(sh,title,end='J',rows=60){base(sh,`B2:${end}${rows}`);sh.getRange(`A1:A${rows}`).format.columnWidth=2;sh.getRange(`B1:${end}${rows}`).format.columnWidth=17;sh.getRange(`B2:${end}2`).format.borders={bottom:{style:'thin',color:black}};sh.getRange('B2').values=[[title]];sh.getRange('B2').format.font={name:F,size:14,bold:true,color:black};sh.getRange('B3').values=[[sh.name]];}
function scalar(sh,cell,value){sh.getRange(cell).values=[[value]];}
function formula(sh,cell,value){sh.getRange(cell).formulas=[[value]];}
function numeric(sh,range,format='0.0000'){sh.getRange(range).setNumberFormat(format);sh.getRange(range).format.horizontalAlignment='right';}
function table(sh,at,matrix,tableName,widths){const m=matrix[0].length,rows=matrix.length;sh.getRange(`${at}:${col(m-1)}${rows}`).values=matrix;const t=sh.tables.add(`${at}:${col(m-1)}${rows}`,true,tableName);t.style='TableStyleLight1';t.showBandedRows=false;t.showBandedColumns=false;t.showFilterButton=true;base(sh,`${at}:${col(m-1)}${rows}`);frame(sh,`${at}:${col(m-1)}${rows}`);header(sh,`A1:${col(m-1)}1`);widths.forEach((w,i)=>sh.getRange(`${col(i)}1:${col(i)}${rows}`).format.columnWidth=w);sh.freezePanes.freezeRows(1);}

// Original analysis fields remain a flat table. The authoritative source CSV is not overwritten.
table(sheets['分析输入'],'A1',[
  ['记录ID','疫情类别','新增标记','地块面积（亩）','乡镇','村或工区','村工区分组ID','PDF页码'],
  ...records.map(r=>[r.record_id,r.group,r.is_new,r.plot_area_mu,r.township,r.village,r.cluster_id,r.source_pdf_page])
],'Ch3Input',[16,12,12,19,15,20,31,12]);
numeric(sheets['分析输入'],`D2:D${last}`,'0.00');
sheets['分析输入'].getRange('J1').formulas=[[`=HYPERLINK("${b.source_url}","官方方案附表3-1")`]];
sheets['分析输入'].getRange('J1:J3').format.columnWidth=62;
sheets['分析输入'].getRange('J1').format.font={name:F,size:10,color:black,underline:'single'};
sheets['分析输入'].getRange('J2:J3').values=[['完整CSV：清流县疫情小班_分析数据.csv'],['方案编制时登记清单，非2025全年观测。']];

// Two unequal-length columns for Excel descriptive statistics and T.TEST.
const groups=['新增','结转'];
const grouped=groups.map(g=>records.filter(r=>r.group===g));
const wide=sheets['分组面积'];base(wide,'A1:D211');
wide.getRange('A1:D1').values=[['新增面积（亩）','结转面积（亩）','新增记录ID','结转记录ID']];header(wide,'A1:D1');
for(let g=0;g<2;g++)for(let i=0;i<grouped[g].length;i++){
  const r=i+2,original=grouped[g][i].input_excel_row;
  formula(wide,`${col(g)}${r}`,`='分析输入'!D${original}`);
  formula(wide,`${col(g+2)}${r}`,`='分析输入'!A${original}`);
}
frame(wide,'A1:D211');wide.getRange('A1:D211').format.columnWidth=20;numeric(wide,'A2:B211','0.00');wide.freezePanes.freezeRows(1);

const p=sheets['参数与说明'];working(p,'分析参数与复现口径','F',43);
p.getRange('B5:D5').values=[['参数','值','含义']];header(p,'B5:D5');
const parameters=[
  ['双侧显著性水平',b.protocol.alpha,'Welch与回归检验预先统一使用'],
  ['置信水平',null,'区间均为95%，抽样区间为正态近似'],
  ['抽样种子',b.protocol.seed,'Generator(PCG64)，按ID排序后先新增再结转'],
  ['计划总样本量',100,'教学示例规模，未作最优样本量或检验功效论证'],
  ['新增抽样数',37,'层内简单随机不放回抽样'],
  ['结转抽样数',63,'固定抽中ID见抽样估计表'],
  ['正态临界值',null,'由显著性水平计算'],
  ['村/工区分组数',52,'Python按cluster_id统计；用于村级CR1'],
  ['完整清单记录数',null,'由分析输入计数'],
  ['完整明细面积（亩）',null,'用作抽样核验基准'],
  ['官方汇总面积（亩）',33799,'明细与官方汇总的差额不分摊至地块']
];
p.getRange('B6:D16').values=parameters;formula(p,'C7','=1-C6');formula(p,'C12','=NORM.S.INV(1-C6/2)');formula(p,'C14',`=COUNT('分析输入'!$D$2:$D$${last})`);formula(p,'C15',`=SUM('分析输入'!$D$2:$D$${last})`);
p.getRange('B5:B43').format.columnWidth=27;p.getRange('C5:C43').format.columnWidth=22;p.getRange('D5:D43').format.columnWidth=78;p.getRange('D6:D16').format.wrapText=true;p.getRange('B6:D16').format.rowHeight=32;frame(p,'B5:D16');numeric(p,'C6:C7','0.0%');numeric(p,'C12','0.000000');numeric(p,'C15:C16','0.00');
p.getRange('B19:D19').values=[['软件','版本或规则','用途']];header(p,'B19:D19');
p.getRange('B20:D24').values=[['Python',b.software.python,'CSV读取、流程组织'],['NumPy',b.software.numpy,'PCG64抽样、统计量、OLS与CR1矩阵计算'],['SciPy',b.software.scipy,'t分布、Welch检验、诊断'],['Matplotlib',b.software.matplotlib,'论文Python图表'],['Excel工作簿','公式与原生图表','函数复核、数据分析工具操作及图表编辑']];frame(p,'B19:D24');
p.getRange('B27:D32').values=[['结果更新','基础公式自动重算','新增记录时需重跑脚本以更新范围和分组'],['抽样更新','重新运行Python','ID为固定种子抽样结果，不用RAND自动刷新'],['回归更新','重新运行Python','回归输出及CR1是Python计算快照'],['Excel独立复核','数据→数据分析→回归','Y为回归输入B列，X为C:J；勾选标志，保留截距'],['推断口径','探索性模型分析','完整清单的实际合计及均值差属于描述事实'],['范围','已登记的疫情地块','不能仅凭面积差异认定防控因果效果']];frame(p,'B27:D32');p.getRange('D27:D32').format.wrapText=true;p.getRange('B27:D32').format.rowHeight=34;

const d=sheets['描述统计'];working(d,'新增与结转地块面积描述统计','O',37);
d.getRange('B6:O6').values=[['类别','地块数','面积合计（亩）','平均面积（亩）','标准差（亩）','样本方差（亩²）','中位数（亩）','Q1（亩）','Q3（亩）','最小值（亩）','最大值（亩）','变异系数','数量占比','面积占比']];header(d,'B6:O6');
const ranges=["'分组面积'!$A$2:$A$126","'分组面积'!$B$2:$B$211",`'分析输入'!$D$2:$D$${last}`];
for(let i=0;i<3;i++){
  const row=7+i,a=ranges[i];scalar(d,`B${row}`,i<2?groups[i]:'全部');
  d.getRange(`C${row}:O${row}`).formulas=[[
    `=COUNT(${a})`,`=SUM(${a})`,`=AVERAGE(${a})`,`=STDEV.S(${a})`,`=VAR.S(${a})`,`=MEDIAN(${a})`,
    `=QUARTILE.INC(${a},1)`,`=QUARTILE.INC(${a},3)`,`=MIN(${a})`,`=MAX(${a})`,`=F${row}/E${row}`,`=C${row}/$C$9`,`=D${row}/$D$9`
  ]];
}
frame(d,'B6:O9');numeric(d,'C7:C9','0');numeric(d,'D7:L9','0.000');numeric(d,'M7:O9','0.0%');d.getRange('B9:O9').format.font.bold=true;
scalar(d,'B12','方差分母使用n-1；数量占比和面积占比的分母分别为335和明细总面积。');
d.getRange('B12:O12').format.rowHeight=26;

const s=sheets['抽样估计'];working(s,'固定种子分层抽样的总面积估计','K',129);
s.getRange('B6:J6').values=[['层别','总体数Nh','抽样数nh','样本均值（亩）','样本方差（亩²）','抽样比','扩展权重','估计总面积（亩）','方差贡献（亩²）']];header(s,'B6:J6');
s.getRange('B28:K28').values=[['抽样序号','记录ID','层别','输入行号','面积（亩）','扩展权重','乡镇','村工区分组ID','PDF页码','加权面积（亩）']];header(s,'B28:K28');
for(let i=0;i<b.sampling.selected.length;i++){
  const row=i+29,r=b.sampling.selected[i],source=r.input_excel_row;
  s.getRange(`B${row}:E${row}`).values=[[r.sample_order,r.record_id,r.group,source]];
  formula(s,`F${row}`,`='分析输入'!D${source}`);
  formula(s,`G${row}`,r.group==='新增'?'=$H$7':'=$H$8');
  s.getRange(`H${row}:J${row}`).values=[[r.township,r.cluster_id,r.source_pdf_page]];
  formula(s,`K${row}`,`=F${row}*G${row}`);
}
for(let i=0;i<2;i++){
  const row=7+i,start=i===0?29:66,end=i===0?65:128,a=`$F$${start}:$F$${end}`;
  scalar(s,`B${row}`,groups[i]);s.getRange(`C${row}:J${row}`).formulas=[[
    `=COUNTIFS('分析输入'!$B$2:$B$${last},B${row})`,`=COUNT(${a})`,`=AVERAGE(${a})`,`=VAR.S(${a})`,
    `=D${row}/C${row}`,`=C${row}/D${row}`,`=C${row}*E${row}`,`=C${row}^2*(1-G${row})*F${row}/D${row}`
  ]];
}
frame(s,'B6:J8');numeric(s,'C7:D8','0');numeric(s,'E7:J8','0.000000');numeric(s,'G7:G8','0.0%');
s.getRange('B11:C22').values=[['指标','数值'],['总面积估计（亩）',null],['标准误（亩）',null],['95%近似区间下限',null],['95%近似区间上限',null],['完整明细合计（亩）',null],['有符号相对误差',null],['绝对相对误差',null],['区间包含基准',null],['正态临界值',null],['方差估计（亩²）',null],['权重求和复核',null]];
header(s,'B11:C11');
for(const [cell,f] of Object.entries({C12:'=SUM(I7:I8)',C13:'=SQRT(C21)',C14:'=C12-C20*C13',C15:'=C12+C20*C13',C16:"='参数与说明'!C15",C17:'=(C12-C16)/C16',C18:'=ABS(C17)',C19:'=IF(AND(C14<=C16,C15>=C16),"包含","未包含")',C20:"='参数与说明'!C12",C21:'=SUM(J7:J8)',C22:'=SUM(K29:K128)-C12'}))formula(s,cell,f);
frame(s,'B11:C22');numeric(s,'C12:C22','0.0000');numeric(s,'C17:C18','0.00%');s.getRange('B11:B22').format.columnWidth=28;s.getRange('C11:C22').format.columnWidth=23;
scalar(s,'E12','完整清单总面积仅在估计完成后用于核验；层内方差来自抽中记录。');
scalar(s,'E14','100为固定教学示例规模。一次区间包含基准，不等于估计了长期覆盖率。');
numeric(s,'F29:G128','0.000000');numeric(s,'K29:K128','0.000000');frame(s,'B28:K128');

const w=sheets['均值比较'];working(w,'新增减结转的均值差与Welch检验','J',38);
w.getRange('B6:D9').values=[['指标','新增','结转'],['记录数',null,null],['均值（亩）',null,null],['方差（亩²）',null,null]];header(w,'B6:D6');
for(const [cell,f] of Object.entries({C7:"='描述统计'!C7",D7:"='描述统计'!C8",C8:"='描述统计'!E7",D8:"='描述统计'!E8",C9:"='描述统计'!G7",D9:"='描述统计'!G8"}))formula(w,cell,f);
frame(w,'B6:D9');numeric(w,'C7:D9','0.000000');
const labels=['均值差（亩）','均值差标准误','Welch自由度','t统计量','T.TEST双侧P值','95%临界t值（非整数df）','95%区间下限','95%区间上限','Beta公式复核P值','两种P值差','按0.05作基础检验判断'];
w.getRange('B12:B22').values=labels.map(x=>[x]);
const wf={C12:'=C8-D8',C13:'=SQRT(C9/C7+D9/D7)',C14:'=(C9/C7+D9/D7)^2/((C9/C7)^2/(C7-1)+(D9/D7)^2/(D7-1))',C15:'=C12/C13',C16:"=T.TEST('分组面积'!$A$2:$A$126,'分组面积'!$B$2:$B$211,2,3)",C17:"=SQRT(C14*(1/BETA.INV('参数与说明'!$C$6,C14/2,0.5)-1))",C18:'=C12-C17*C13',C19:'=C12+C17*C13',C20:'=BETA.DIST(C14/(C14+C15^2),C14/2,0.5,TRUE)',C21:'=C16-C20',C22:'=IF(C16<\'参数与说明\'!C6,"拒绝均值相等假设","证据不足")'};
for(const [cell,f] of Object.entries(wf))formula(w,cell,f);
frame(w,'B12:C22');numeric(w,'C12:C21','0.000000');w.getRange('B6:B35').format.columnWidth=36;w.getRange('C6:D35').format.columnWidth=24;
w.getRange('B25:C29').values=[['解释条件','Welch按两组独立观测计算'],['完整清单','实际均值差为描述事实'],['村内相关','Welch不作村级相关性修正'],['扩展分析','村级CR1和乡镇调整见回归输出'],['区间计算','用Beta函数保留非整数自由度']];frame(w,'B25:C29');w.getRange('C25:C29').format.columnWidth=44;w.getRange('C25:C29').format.wrapText=true;w.getRange('B25:C29').format.rowHeight=30;

const t=sheets['乡镇构成'];working(t,'乡镇与新增、结转地块的构成','J',38);
t.getRange('B6:I6').values=[['乡镇','新增数','结转数','新增面积（亩）','结转面积（亩）','新增均值（亩）','结转均值（亩）','新增数量占比']];header(t,'B6:I6');
b.town_cross.forEach((item,i)=>{
 const row=i+7;scalar(t,`B${row}`,item.township);
 t.getRange(`C${row}:I${row}`).formulas=[[
 `=COUNTIFS('分析输入'!$E$2:$E$${last},$B${row},'分析输入'!$B$2:$B$${last},"新增")`,
 `=COUNTIFS('分析输入'!$E$2:$E$${last},$B${row},'分析输入'!$B$2:$B$${last},"结转")`,
 `=SUMIFS('分析输入'!$D$2:$D$${last},'分析输入'!$E$2:$E$${last},$B${row},'分析输入'!$B$2:$B$${last},"新增")`,
 `=SUMIFS('分析输入'!$D$2:$D$${last},'分析输入'!$E$2:$E$${last},$B${row},'分析输入'!$B$2:$B$${last},"结转")`,
 `=IF(C${row}=0,"n.a.",E${row}/C${row})`,`=IF(D${row}=0,"n.a.",F${row}/D${row})`,`=C${row}/SUM(C${row}:D${row})`
 ]];
});
frame(t,'B6:I14');numeric(t,'C7:D14','0');numeric(t,'E7:H14','0.00');numeric(t,'I7:I14','0.0%');
scalar(t,'B16','田源乡新增数量为0，平均面积为n.a.；长校镇新增仅2条，不强行逐乡镇检验。');

const ro=sheets['回归输出'];working(ro,'Python回归输出与村级CR1','L',48);
const m1=b.regression.unadjusted,m2=b.regression.town_adjusted;
ro.getRange('B6:J6').values=[['模型/口径','新增系数（亩）','标准误','自由度','双侧P值','95%下限','95%上限','记录数','村工区数']];header(ro,'B6:J6');
const a=m1.coefficients[1],c=m2.coefficients[1];
ro.getRange('B7:J10').values=[
 ['未调整OLS，常规SE',a.coefficient,a.se_ordinary,m1.residual_df,a.p_ordinary,a.ci_ordinary_low,a.ci_ordinary_high,m1.n,m1.cluster_count],
 ['未调整OLS，村级CR1',a.coefficient,a.se_cluster,m1.cluster_df,a.p_cluster,a.ci_cluster_low,a.ci_cluster_high,m1.n,m1.cluster_count],
 ['乡镇调整OLS，常规SE',c.coefficient,c.se_ordinary,m2.residual_df,c.p_ordinary,c.ci_ordinary_low,c.ci_ordinary_high,m2.n,m2.cluster_count],
 ['乡镇调整OLS，村级CR1',c.coefficient,c.se_cluster,m2.cluster_df,c.p_cluster,c.ci_cluster_low,c.ci_cluster_high,m2.n,m2.cluster_count]
 ];frame(ro,'B6:J10');numeric(ro,'C7:H10','0.000000');numeric(ro,'I7:J10','0');ro.getRange('B6:B46').format.columnWidth=32;
ro.getRange('B14:I14').values=[['乡镇调整模型项','系数','常规SE','村级CR1 SE','村级CR1 P值','CR1下限','CR1上限','说明']];header(ro,'B14:I14');
m2.coefficients.forEach((v,i)=>{
 const row=i+15;ro.getRange(`B${row}:I${row}`).values=[[v.term,v.coefficient,v.se_ordinary,v.se_cluster,v.p_cluster,v.ci_cluster_low,v.ci_cluster_high,i===0?'余朋乡、结转组的截距':i===1?'同乡镇条件下新增与结转的平均面积差':'相对余朋乡的乡镇系数']];
});frame(ro,'B14:I23');numeric(ro,'C15:H23','0.000000');ro.getRange('I15:I23').format.columnWidth=50;ro.getRange('I15:I23').format.wrapText=true;ro.getRange('B15:I23').format.rowHeight=30;
ro.getRange('B26:D31').values=[['模型核查','数值','解释'],['R²',m2.r_squared,'样本内拟合程度'],['CR1小样本修正',m2.cr1_correction,'G/(G-1)*(n-1)/(n-k)'],['逐村删除系数最小值',b.diagnostics.loov_min,'52次删除重估之一，不是置信区间下限'],['逐村删除系数最大值',b.diagnostics.loov_max,'不是置信区间上限'],['FWL系数复核',b.regression.fwl_coefficient,'先对乡镇去均值，再计算新增系数']];header(ro,'B26:D26');frame(ro,'B26:D31');numeric(ro,'C27:C31','0.000000');ro.getRange('D27:D31').format.columnWidth=58;ro.getRange('D27:D31').format.wrapText=true;ro.getRange('B27:D31').format.rowHeight=30;
scalar(ro,'B34','本表是Python计算快照；修改数据或参数后需重跑Python，再重新生成工作簿。');
scalar(ro,'B36','Excel数据分析“回归”可复核系数与常规SE；不能直接输出本表的村级CR1。');

const ri=sheets['回归输入'];
const towns=b.town_cross.map(x=>x.township),coef=m2.coefficients;
table(ri,'A1',[
 ['记录ID','面积Y（亩）','新增标记X1',...towns.slice(1).map(x=>x+'虚拟变量'),'村工区分组ID','拟合值（亩）','残差（亩）'],
 ...records.map(r=>[r.record_id,null,null,...towns.slice(1).map(()=>null),r.cluster_id,null,null])
],'Ch3RegressionDesign',[16,18,18,...towns.slice(1).map(()=>19),31,18,18]);
records.forEach((r,i)=>{
 const row=i+2,source=r.input_excel_row;formula(ri,`B${row}`,`='分析输入'!D${source}`);formula(ri,`C${row}`,`='分析输入'!C${source}`);
 towns.slice(1).forEach((town,j)=>formula(ri,`${col(j+3)}${row}`,`=IF('分析输入'!E${source}="${town}",1,0)`));
 const terms=["'回归输出'!$C$15",...Array.from({length:8},(_,j)=>`${col(j+2)}${row}*'回归输出'!$C$${j+16}`)];
 formula(ri,`L${row}`,'='+terms.join('+'));formula(ri,`M${row}`,`=B${row}-L${row}`);
});numeric(ri,`B2:B${last}`,'0.00');numeric(ri,`L2:M${last}`,'0.000000');

function nativeChart(sheet,sourceRanges,title,start,end,ytitle,max=null){
 const chart=sheet.charts.add('bar',sourceRanges);chart.setPosition(start,end);chart.title=title;
 chart.titleTextStyle.typeface=F;chart.titleTextStyle.fontSize=14;chart.titleTextStyle.color=black;
 chart.apply({barOptions:{direction:'column',grouping:'clustered',gapWidth:110},
              xAxis:{axisType:'textAxis',textStyle:{typeface:F,fontSize:12,color:black},majorGridlines:null},
              yAxis:{min:0,...(max===null?{}:{max}),numberFormatCode:ytitle.includes('数量')?'0':'0.0',numberFormatSourceLinked:false,textStyle:{typeface:F,fontSize:12,color:black},majorGridlines:{fill:'#EEEEEE',width:1}}});
 chart.yAxis.title.text=ytitle;chart.legend={position:'bottom',textStyle:{typeface:F,fontSize:12,color:black}};
 chart.series.items.forEach((series,i)=>{series.fill=chart.series.items.length===1?theme.blue:(i===0?theme.coral:theme.teal);});
 return chart;
}
const meanChart=nativeChart(d,[d.getRange('B6:B8'),d.getRange('E6:E8')],'新增与结转的平均地块面积','B16','J31','平均面积（亩）',130);meanChart.hasLegend=false;
meanChart.apply({dataLabels:{showValue:true,position:'outEnd',numberFormatCode:'0.00',textStyle:{typeface:F,fontSize:12,color:black}}});
const townChart=nativeChart(t,t.getRange('B6:D14'),'各乡镇新增与结转地块数量','B19','J36','地块数量（个）',80);

wb.recalculate();
const checks=[
 ['描述统计','C7',b.descriptors[0].n],['描述统计','D9',b.descriptors[2].total],['描述统计','E7',b.descriptors[0].mean],['描述统计','F8',b.descriptors[1].sd],
 ['抽样估计','C12',b.sampling.estimate],['抽样估计','C13',b.sampling.se],['抽样估计','C14',b.sampling.ci_low],['抽样估计','C15',b.sampling.ci_high],
 ['均值比较','C12',b.welch.difference],['均值比较','C14',b.welch.df],['均值比较','C16',b.welch.p],['均值比较','C17',b.welch.t_critical],['均值比较','C18',b.welch.ci_low],['均值比较','C19',b.welch.ci_high]
];
const checkReport=checks.map(([name,cell,expected])=>{const actual=sheets[name].getRange(cell).values[0][0];return {sheet:name,cell,expected,actual,ok:typeof actual==='number'&&Math.abs(actual-expected)<1e-6*Math.max(1,Math.abs(expected))};});
if(checkReport.some(x=>!x.ok))throw new Error('Python/Excel公式核对失败：'+JSON.stringify(checkReport.filter(x=>!x.ok)));
const errors=await wb.inspect({kind:'match',searchTerm:'#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A|#NUM!|#NULL!|#SPILL!|#CALC!',options:{useRegex:true,maxResults:40},maxChars:2500});
console.log('FORMULA_ERRORS',errors.ndjson);
const target=path.join(out,'第三章统计分析与图表.xlsx');await (await SpreadsheetFile.exportXlsx(wb)).save(target);
const reopened=await SpreadsheetFile.importXlsx(await FileBlob.load(target));
for(const ch of checkReport){const actual=reopened.worksheets.getItem(ch.sheet).getRange(ch.cell).values[0][0];if(typeof actual!=='number'||Math.abs(actual-ch.expected)>1e-6*Math.max(1,Math.abs(ch.expected)))throw new Error('重开后结果不一致：'+ch.sheet+ch.cell);}
const old=reopened.worksheets.getItem('分析输入').getRange('D2').values[0][0];
const oldTotal=reopened.worksheets.getItem('描述统计').getRange('D9').values[0][0];
reopened.worksheets.getItem('分析输入').getRange('D2').values=[[old+1]];reopened.recalculate();
const changed=reopened.worksheets.getItem('描述统计').getRange('D9').values[0][0];
if(Math.abs(changed-oldTotal-1)>1e-8)throw new Error('输入变化未传导到描述统计');
await fs.writeFile(path.join(review,'workbook_formula_checks.json'),JSON.stringify({checks:checkReport,reopened:true,input_change_test:{input:'分析输入!D2',output:'描述统计!D9',delta:changed-oldTotal},charts:[{sheet:'描述统计',series:meanChart.series.items.map(s=>({formula:s.formula,categories:s.categoryFormula}))},{sheet:'乡镇构成',series:townChart.series.items.map(s=>({formula:s.formula,categories:s.categoryFormula}))}]},null,2));
// Render native Excel chart areas for insertion into Word. Charts remain editable in XLSX.
for(const [name,range,file] of [['乡镇构成','B19:J36','图3-4_乡镇分组构成_Excel.png'],['描述统计','B16:J31','附图_两组均值_Excel.png']]){
 const image=await wb.render({sheetName:name,range,scale:2,format:'png'});await fs.writeFile(path.join(out,'图表',file),new Uint8Array(await image.arrayBuffer()));
}
for(const [name,range] of [['描述统计','B2:O12'],['抽样估计','B2:J22'],['均值比较','B2:D22'],['乡镇构成','B2:I16'],['回归输出','B2:J10'],['参数与说明','B2:D16'],['分析输入','A1:H8'],['分组面积','A1:D8'],['回归输入','A1:M8']]){
 const image=await wb.render({sheetName:name,range,scale:1.4,format:'png'});await fs.writeFile(path.join(review,name+'.png'),new Uint8Array(await image.arrayBuffer()));
}
console.log(JSON.stringify({output:target,worksheets:names,formulaChecks:checkReport.length,nativeCharts:2,changedInputDelta:changed-oldTotal},null,2));
try {await fs.unlink(target+'.inspect.ndjson');} catch(error) {if(error.code!=='ENOENT')throw error;}
