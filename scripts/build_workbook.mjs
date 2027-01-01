import fs from 'node:fs/promises';
import path from 'node:path';
import {fileURLToPath} from 'node:url';
import {Workbook,SpreadsheetFile,FileBlob} from '@oai/artifact-tool';
if(!process.env.QINGLIU_PROJECT_DIR || !process.env.QINGLIU_WORK_DIR) throw new Error('请通过prepare_data.py运行');
const base=path.resolve(process.env.QINGLIU_PROJECT_DIR), scratch=path.resolve(process.env.QINGLIU_WORK_DIR);
const dataDir=path.join(base,'data'), previewDir=path.join(scratch,'workbook_previews');
await fs.mkdir(previewDir,{recursive:true});
const b=JSON.parse(await fs.readFile(path.join(scratch,'数据包.json'),'utf8'));
const records=b.records, fields=Object.keys(records[0]), labels=Object.fromEntries(b.dictionary.map(x=>[x.field,x.label_cn]));
const wb=Workbook.create({defaultFont:'Helvetica Neue'});
const names=['数据概览','描述统计','分析数据','新增组','结转组','变量字典','质量核对'];
const ss=Object.fromEntries(names.map(n=>[n,wb.worksheets.add(n)]));
const pale='#FFFFFF', dark='#000000', amber='#FFFFFF';
function letter(i){let n=i+1,s='';while(n){s=String.fromCharCode(65+(n-1)%26)+s;n=Math.floor((n-1)/26);}return s;}
function font(r){r.format.font={name:'Helvetica Neue',size:10,color:'#000000'};r.format.verticalAlignment='center';}
function head(r){r.format.fill=pale;r.format.font={name:'Helvetica Neue',size:10,bold:true,color:dark};r.format.horizontalAlignment='center';r.format.wrapText=true;r.format.rowHeight=34;}
function addTable(sh,matrix,name,widths){const lc=letter(matrix[0].length-1),a='A1:'+lc+matrix.length;sh.getRange(a).values=matrix;const t=sh.tables.add(a,true,name);t.style='TableStyleLight1';t.showFilterButton=true;font(sh.getRange(a));sh.getRange(a).format.rowHeight=22;head(sh.getRange('A1:'+lc+'1'));widths.forEach((w,i)=>sh.getRange(letter(i)+'1:'+letter(i)+matrix.length).format.columnWidth=w);sh.freezePanes.freezeRows(1);sh.showGridLines=true;}
function dataSheet(n,rr,tn){const sh=ss[n],end=rr.length+1;addTable(sh,[fields.map(f=>labels[f]||f),...rr.map(r=>fields.map(f=>r[f]??null))],tn,[15,11,11,15,14,16,28,12,12,12,24,27,19,19,22,20,14,14,15,28,24]);sh.getRange('C2:D'+end).format.horizontalAlignment='right';sh.getRange('D2:D'+end).setNumberFormat('#,##0.00');sh.getRange('M2:O'+end).setNumberFormat('#,##0.00');sh.getRange('M2:O'+end).format.horizontalAlignment='right';sh.getRange('Q2:S'+end).format.horizontalAlignment='right';sh.getRange('H2:J'+end).setNumberFormat('@');sh.getRange('K2:L'+end).format.wrapText=true;sh.freezePanes.freezeColumns(2);}
dataSheet('分析数据',records,'QingliuAll');
dataSheet('新增组',records.filter(r=>r.group==='新增'),'QingliuNew');
dataSheet('结转组',records.filter(r=>r.group==='结转'),'QingliuCarryover');
ss['分析数据'].getRange('W1').formulas=[['=HYPERLINK("'+b.source_url+'","官方方案附表3-1")']];
ss['分析数据'].getRange('W1').format.font={name:'Helvetica Neue',size:10,color:'#000000',underline:'single'};
ss['分析数据'].getRange('W1:W2').format.columnWidth=34;
ss['分析数据'].getRange('W2').values=[['官方PDF第29—42页，观测原值逐条核对']];
ss['分析数据'].getRange('W2').format.wrapText=true;ss['分析数据'].getRange('W2').format.rowHeight=38;
addTable(ss['变量字典'],[['字段名','中文含义','数据类型','单位','定义及使用说明'],...b.dictionary.map(d=>[d.field,d.label_cn,d.data_type,d.unit,d.definition])],'QingliuDictionary',[33,27,16,10,94]);
ss['变量字典'].getRange('E2:E22').format.wrapText=true;ss['变量字典'].getRange('A2:E22').format.rowHeight=36;
const descriptorHeaders=['类别','小班数','面积合计（亩）','均值（亩）','标准差（亩）','中位数（亩）','最小值（亩）','第一四分位数（亩）','第三四分位数（亩）','最大值（亩）'];
const descriptorFields=['group','n','area_sum_mu','mean_area_mu','sd_area_mu','median_area_mu','min_area_mu','q1_area_mu','q3_area_mu','max_area_mu'];
addTable(ss['描述统计'],[descriptorHeaders,...b.group_summaries.map(r=>descriptorFields.map(f=>r[f]))],'QingliuDescriptors',[13,13,22,18,18,18,18,22,22,18]);
ss['描述统计'].getRange('B2:B4').setNumberFormat('#,##0');
ss['描述统计'].getRange('C2:J4').setNumberFormat('#,##0.00');
ss['描述统计'].getRange('B2:J4').format.horizontalAlignment='right';
ss['描述统计'].getRange('A6').values=[['按当前数据版本计算的描述统计；不含显著性检验结果。']];

const end=records.length+1,ids="'分析数据'!$A$2:$A$"+end,gs="'分析数据'!$B$2:$B$"+end,ar="'分析数据'!$D$2:$D$"+end,tw="'分析数据'!$E$2:$E$"+end,rt="'分析数据'!$P$2:$P$"+end;
function working(sh,title,last='G'){sh.showGridLines=false;font(sh.getRange('B2:'+last+'45'));sh.getRange('A1:A45').format.columnWidth=2;sh.getRange('B2').values=[[title]];sh.getRange('B2').format.font={name:'Helvetica Neue',size:14,bold:true,color:dark};sh.getRange('B2:'+last+'2').format.borders={bottom:{style:'thin',color:'#000000'}};sh.getRange('B3').values=[[sh.name]];}
const ov=ss['数据概览'];working(ov,'清流县疫情小班数据');['B','C','D','E','F','G'].forEach((c,i)=>ov.getRange(c+'1:'+c+'43').format.columnWidth=[18,18,24,24,18,20][i]);
ov.getRange('B5:E6').values=[['资料年份','2025年度方案','制发日期','2024-07-23'],['记录时点','编制时现状','面积单位','亩']];
ov.getRange('B8:G8').values=[['类别','小班数','明细面积合计（亩）','平均小班面积（亩）','记录数占比','明细面积占比']];head(ov.getRange('B8:G8'));
for(let i=0;i<2;i++){const r=9+i;ov.getRange('B'+r).values=[[i===0?'新增':'结转']];ov.getRange('C'+r+':G'+r).formulas=[['=COUNTIFS('+gs+',$B'+r+')','=SUMIFS('+ar+','+gs+',$B'+r+')','=D'+r+'/C'+r,'=C'+r+'/SUM($C$9:$C$10)','=D'+r+'/SUM($D$9:$D$10)']];}
ov.getRange('B11').values=[['全部']];ov.getRange('C11:G11').formulas=[['=SUM(C9:C10)','=SUM(D9:D10)','=D11/C11','=SUM(F9:F10)','=SUM(G9:G10)']];ov.getRange('B11:G11').format.font.bold=true;ov.getRange('B11:G11').format.borders={top:{style:'thin',color:'#000000'}};ov.getRange('C9:C11').setNumberFormat('#,##0');ov.getRange('D9:E11').setNumberFormat('#,##0.00');ov.getRange('F9:G11').setNumberFormat('0.0%');ov.getRange('C9:G11').format.horizontalAlignment='right';
ov.getRange('B14').values=[['乡镇与疫情类别']];ov.getRange('B14').format.font.bold=true;ov.getRange('A14').values=[['x']];ov.getRange('A14').format.font.color='#000000';
ov.getRange('B16:F16').values=[['乡镇','类别','小班数','明细面积（亩）','平均面积（亩）']];head(ov.getRange('B16:F16'));
b.town_group_summary.forEach((x,i)=>{const r=17+i;ov.getRange('B'+r+':C'+r).values=[[x.township,x.group]];ov.getRange('D'+r+':F'+r).formulas=[['=COUNTIFS('+tw+',$B'+r+','+gs+',$C'+r+')','=SUMIFS('+ar+','+tw+',$B'+r+','+gs+',$C'+r+')','=IF(D'+r+'=0,"n.a.",E'+r+'/D'+r+')']];});
ov.getRange('D17:D32').setNumberFormat('#,##0');ov.getRange('E17:F32').setNumberFormat('#,##0.00');ov.getRange('D17:F32').format.horizontalAlignment='right';
ov.getRange('B35:E40').values=[['数据范围','已登记疫情小班','统计检验状态','尚未执行'],['原始记录','335条','村或工区分组','52个'],['面积差额','-3.03亩','处理原则','保留明细原值'],['计划列','采伐计划','观测面积列','小班面积'],['CSV用途','统计软件导入','来源信息','见README'],['详细定义','见变量字典','数据处理说明','见data/README.md']];
ov.getRange('C37').format.fill=amber;ov.getRange('B5:G40').format.rowHeight=22;ov.getRange('B8:G8').format.rowHeight=34;ov.getRange('B16:F16').format.rowHeight=32;
const qa=ss['质量核对'];working(qa,'明细与官方汇总核对','I');['B','C','D','E','F','G','H','I'].forEach((c,i)=>qa.getRange(c+'1:'+c+'40').format.columnWidth=[25,18,20,24,24,20,18,38][i]);
qa.getRange('B5').values=[['网页与PDF明细逐条一致，官方汇总与其明细存在小幅差额。']];
qa.getRange('B7:I7').values=[['原表分区','官方小班数','明细小班数','官方面积（亩）','明细面积（亩）','明细减官方（亩）','相对差额','处理']];head(qa.getRange('B7:I7'));
b.reconciliation.forEach((x,i)=>{const r=8+i,total=x.township_raw==='全县';qa.getRange('B'+r+':C'+r).values=[[x.township_raw,x.reported_n]];qa.getRange('D'+r).formulas=[[total?'=COUNTA('+ids+')':'=COUNTIFS('+rt+',$B'+r+')']];qa.getRange('E'+r).values=[[x.reported_area_mu]];qa.getRange('F'+r+':H'+r).formulas=[[total?'=SUM('+ar+')':'=SUMIFS('+ar+','+rt+',$B'+r+')','=F'+r+'-E'+r,'=G'+r+'/E'+r]];qa.getRange('I'+r).values=[['保留明细原值；记录汇总差额']];});
qa.getRange('C8:D17').setNumberFormat('#,##0');qa.getRange('E8:G17').setNumberFormat('#,##0.00');qa.getRange('H8:H17').setNumberFormat('0.000%');qa.getRange('C8:H17').format.horizontalAlignment='right';qa.getRange('G8:G17').conditionalFormats.add('cellIs',{operator:'notEqual',formula:0,format:{fill:amber,font:{color:'#000000'}}});
qa.getRange('B20').values=[['整理过程检查（脚本核验）']];qa.getRange('B20').format.font.bold=true;qa.getRange('B22:E22').values=[['检查项','预期','实际','状态']];head(qa.getRange('B22:E22'));b.quality_checks.forEach((x,i)=>qa.getRange('B'+(23+i)+':E'+(23+i)).values=[[x.check,x.expected,x.actual,x.status]]);qa.getRange('B23:E'+(22+b.quality_checks.length)).format.wrapText=true;qa.getRange('B23:E'+(22+b.quality_checks.length)).format.rowHeight=58;
function applySimpleBlackWhite(workbook, sheetNames) {
  const frame = {preset:'all', style:'thin', color:'#000000'};
  for (const name of sheetNames) {
    const sheet=workbook.worksheets.getItem(name);
    const used=sheet.getUsedRange();
    if(!used) continue;
    used.conditionalFormats.clear();
    for(const table of sheet.tables.items) {
      table.style='TableStyleLight1';
      table.showBandedRows=false;
      table.showBandedColumns=false;
    }
    used.format.fill='#FFFFFF';
    used.format.font.color='#000000';
    used.format.borders={preset:'none'};
    sheet.showGridLines=false;
    for(const table of sheet.tables.items) {
      table.getRange().format.borders=frame;
      table.getHeaderRowRange().format.fill='#FFFFFF';
      table.getHeaderRowRange().format.font.color='#000000';
      table.getHeaderRowRange().format.font.bold=true;
    }
  }
  const overview=workbook.worksheets.getItem('数据概览');
  for(const a of ['B5:E6','B8:G11','B16:F32','B35:E40']) overview.getRange(a).format.borders=frame;
  const quality=workbook.worksheets.getItem('质量核对');
  for(const a of ['B7:I17','B22:E33']) quality.getRange(a).format.borders=frame;
  workbook.worksheets.getItem('分析数据').getRange('W1:W2').format.borders={preset:'outside',style:'thin',color:'#000000'};
}

applySimpleBlackWhite(wb,names);
wb.recalculate();
console.log('SUMMARY',(await wb.inspect({kind:'region',sheetId:'数据概览',range:'B8:G11',maxChars:3000,tableMaxRows:5,tableMaxCols:6})).ndjson);
console.log('FORMULA_SCAN',(await wb.inspect({kind:'match',searchTerm:'#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A|#NUM!|#NULL!|#SPILL!|#CALC!',options:{useRegex:true,maxResults:30},maxChars:2000})).ndjson);
const target=path.join(scratch,'清流县新增与结转疫情小班.xlsx');await (await SpreadsheetFile.exportXlsx(wb)).save(target);
const re=await SpreadsheetFile.importXlsx(await FileBlob.load(target));console.log('REOPEN',(await re.inspect({kind:'region',sheetId:'数据概览',range:'B8:G11',maxChars:2500,tableMaxRows:5,tableMaxCols:6})).ndjson);
const prior=re.worksheets.getItem('分析数据').getRange('D2').values[0][0];re.worksheets.getItem('分析数据').getRange('D2').values=[[prior+1]];re.recalculate();console.log('IN_MEMORY_CHANGE',JSON.stringify(re.worksheets.getItem('数据概览').getRange('D9:D11').values));
for(const [name,range] of [['数据概览','B2:G40'],['描述统计','A1:J6'],['分析数据','A1:G12'],['新增组','A1:G10'],['结转组','A1:G10'],['变量字典','A1:E10'],['质量核对','B2:I17'],['质量核对','B20:E34']]){const blob=await wb.render({sheetName:name,range,scale:1.5,format:'png'});await fs.writeFile(path.join(previewDir,name+'_'+range.replace(':','-')+'.png'),new Uint8Array(await blob.arrayBuffer()));}
const finalTarget=path.join(dataDir,'清流县新增与结转疫情小班.xlsx');
await fs.copyFile(target,finalTarget);
console.log('SAVED',finalTarget);
