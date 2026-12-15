/* 定制订单转换：纯函数，同时用于网页与回归验证。 */
(function(root){
const REQUIRED=['平台订单号','客户订单号','客户商品名称','客户商品变体','订单商品数量','SKU定制信息'];
const norm=v=>String(v??'').replace(/\uFEFF/g,'').trim();
function locate(rows){
 for(let i=0;i<Math.min(rows.length,30);i++){
  const labels=rows[i].map(norm);
  if(REQUIRED.every(h=>labels.includes(h))){
   if(REQUIRED.some(h=>labels.filter(v=>v===h).length!==1))throw Error('表头存在重复字段，请先检查原表。');
   return {index:i,columns:Object.fromEntries(REQUIRED.map(h=>[h,labels.indexOf(h)]))};
  }
 }
 throw Error('找不到所需表头：'+REQUIRED.join('、'));
}
function parseCustomization(sku){
 const notes=[];let removedID=false;
 // Remove only recognized system metadata; ordinary text and symbols remain intact.
 const marker='\u0000SYSTEM\u0000';
 let text=sku.replace(/(^|[,，\r\n])\s*_+has_gpo\s*[:=]?\s*\d+\s*/gi,(_,separator)=>{removedID=true;return separator+marker;});
 text=text.replace(/_+moonbundle\s*[:=]?\s*(?=\{)/gi,'');
 let cleaned='';
 for(let start=0;start<text.length;){
  if(text[start]!=='{'){cleaned+=text[start++];continue;}
  let depth=0,quoted=false,escaped=false,end=start,closed=false;
  for(;end<text.length;end++){
   const ch=text[end];
   if(quoted){if(escaped)escaped=false;else if(ch==='\\')escaped=true;else if(ch==='"')quoted=false;continue;}
   if(ch==='"'){quoted=true;continue;}
   if(ch==='{')depth++;
   if(ch==='}'&&--depth===0){closed=true;end++;break;}
  }
  const candidate=text.slice(start,end);
  const isSystem=/"(?:offer_id|bundle_id|config_id|main_product_id)"\s*:/.test(candidate);
  if(isSystem){
   cleaned+=marker;
   try{if(!closed)throw Error();JSON.parse(candidate);}catch{notes.push('系统附加数据不完整或格式异常，请核对原始信息');}
  }else cleaned+=candidate;
  start=end;
 }
 let fields=cleaned?cleaned.split(/[,，\r\n]/).map(norm):[];
 fields=fields.filter(field=>field!==marker).map(field=>field.replaceAll(marker,'').trim());
 if(fields.length&&/^\d+$/.test(fields[0])){fields.shift();removedID=true;}
 else if(fields.length&&!removedID)notes.push('首字段不是数字编号，已保留');
 const hasPairSeparator=/[,，][ \t]*[,，]/.test(cleaned)&&fields.some((field,i)=>!field&&i>0&&i<fields.length-1&&fields.slice(0,i).some(Boolean)&&fields.slice(i+1).some(Boolean));
 if(hasPairSeparator){
  const groups=[];let group=[];
  for(const field of fields){
   if(field)group.push(field);
   else if(group.length){groups.push(group.join(', '));group=[];}
  }
  if(group.length)groups.push(group.join(', '));
  notes.push('有定制信息需要检查是否是两个一起的');
  if(!fields[0]||!fields[fields.length-1])notes.push('定制信息存在空名字字段');
  return {names:groups,notes};
 }
 if(fields.some(s=>!s))notes.push('定制信息存在空名字字段');
 return {names:fields.filter(Boolean),notes};
}
const PRODUCTS={
 'Union™ - Collar de puzzle familiar personalizado':['项链',true],
 'Union™ - Llavero de puzzle familiar personalizado':['钥匙扣',true],
 'Calzini Coccola – Confezione da 5 paia':['袜子',false],
 'Mysstrumpor – Paket med 5 par':['袜子',false],
 'Complemento™ - Pulseras madre e hija':['项链套装',false],
 '帅哥项链包装袋':['包装袋',false],
 'Compañero™ - Pulsera personalizada perro':['狗爪手链',true],
 'Iniciales™ - Anillo personalizable iniciales':['定制戒指',true]
};
function matchesScope(r,mode='all',productType='all'){
 if(productType!=='all'&&r.type!==productType)return false;
 if(mode==='all')return true;
 if(mode==='noncustom')return r.custom===false;
 if(r.custom===false)return false;
 return mode==='issues'?r.notes.length>0:mode==='normal'?r.notes.length===0:false;
}
function convert(rows){
 const {index,columns}=locate(rows);const records=[],orderCounters=new Map(),seenDetails=new Map();
 for(let i=index+1;i<rows.length;i++){
  const row=rows[i];if(!row.some(v=>v!==null&&v!==undefined&&v!==''))continue;
  const get=h=>row[columns[h]]??null,notes=[];
  const product=norm(get('客户商品名称')).replace(/\s+/g,' ');
  const [type,custom]=PRODUCTS[product]||['待确认',true];
  const legacy=type==='项链'||type==='钥匙扣';
  if(type==='待确认')notes.push('商品未匹配类型规则');
  const variant=norm(get('客户商品变体'));
  const parts=variant.split('/');
  let color=({oro:'金色',plata:'银色',rosa:'玫瑰金'})[norm(parts[0]).toLowerCase()]??null;
  const match=parts[1]?.match(/^\s*(\d+)\b/);
  let count=match?Number(match[1]):null;
  if(legacy&&!color)notes.push('颜色未匹配规则');
  if(legacy&&(count===null||!Number.isSafeInteger(count)||count<1))notes.push('名字数量未识别或无效');
  const sku=norm(get('SKU定制信息'));
  const parsed=custom?parseCustomization(sku):{names:[],notes:[]};
  const alerts=parsed.notes.filter(note=>note==='有定制信息需要检查是否是两个一起的');
  notes.push(...parsed.notes.filter(note=>!alerts.includes(note)));
  const names=parsed.names;
  if(custom&&count!==null&&count!==names.length)notes.push('实际'+names.length+'个名字，与标注'+count+'不符');
  if(custom&&!sku&&type!=='待确认')notes.push('缺少SKU定制信息');
  if(!legacy&&custom&&count===null)count=names.length||null;
  if(!custom){color=null;count=null;}
  const remark=type==='定制戒指'?'建任务给BD同步':'';
  if(remark)notes.push(remark);
  const ids=['平台订单号','客户订单号'].map(h=>{
   const v=get(h);
   if(v===null||v==='')notes.push(h+'为空（未补填）');
   if(typeof v==='number'&&Math.abs(v)>=1e15)notes.push(h+'以数值存储，可能已丢失精度，请核对源文件');
   return v===null?null:String(v);
  });
  // Each source row is a product detail. Never group by order number alone.
  const orderKey=ids[0]?JSON.stringify(['platform',ids[0]]):ids[1]?JSON.stringify(['customer',ids[1]]):JSON.stringify(['row',i]);
  const itemNumber=(orderCounters.get(orderKey)||0)+1;
  orderCounters.set(orderKey,itemNumber);
  const detailKey=JSON.stringify([orderKey,product,variant,sku]);
  if(seenDetails.has(detailKey)){
   const first=seenDetails.get(detailKey);
   const warning='同订单商品、变体与定制信息重复，请核对是否为独立购买（原表第'+first.sourceRow+'、'+(i+1)+'行）';
   first.notes.push(warning);notes.push(warning);
  }else seenDetails.set(detailKey,{sourceRow:i+1,notes});
  records.push({sourceRow:i+1,itemNumber,custom,remark,productName:get('客户商品名称'),type,ids,color,count,quantity:get('订单商品数量'),names,notes,alerts});
 }
 if(!records.length)throw Error('表中没有可整理的商品行。');
 records.sort((a,b)=>Number(b.alerts.length>0)-Number(a.alerts.length>0));
 const max=Math.max(1,...records.map(r=>r.names.length));
 if(max>500)throw Error('单行名字字段超过500个，请检查定制信息是否含有多余逗号。');
 const headers=['商品名称','类型','平台订单号','客户订单号','颜色','名字数量','数量',...Array.from({length:max},(_,i)=>'名字'+(i+1)),'商品序号','定制分类','核对说明'];
 const output=[headers,...records.map(r=>[r.productName,r.type,...r.ids,r.color,r.count,r.quantity,...Array.from({length:max},(_,i)=>r.names[i]??null),r.itemNumber,r.custom?'涉及定制':'不涉及定制',[...r.alerts,...r.notes].join('；')])];
 return {records,output,maxNames:max,headerRow:index+1};
}
function selectExport(result,originalRows,mode='all',productType='all'){
 if(!['all','issues','normal','noncustom'].includes(mode))throw Error('未知下载类型');
 const indexes=result.records.map((r,i)=>i).filter(i=>matchesScope(result.records[i],mode,productType));
 return {records:indexes.map(i=>result.records[i]),output:[result.output[0],...indexes.map(i=>result.output[i+1])],originalRows:mode==='all'?originalRows:[...originalRows.slice(0,result.headerRow),...indexes.map(i=>originalRows[result.records[i].sourceRow-1])]};
}
function exportData(result,records=result.records){
 const exportHeaders=['商品名称','类型','平台订单号','客户订单号','颜色','名字数量','数量',...Array.from({length:result.maxNames},(_,i)=>'名字'+(i+1)),...(result.records.some(r=>r.remark)?['备注']:[])];
 return [exportHeaders,...records.map(r=>[r.productName,r.type,...r.ids,r.color,r.count,r.quantity,...Array.from({length:result.maxNames},(_,i)=>r.names[i]??null),...(result.records.some(v=>v.remark)?[r.remark||'']:[])])];
}
function clipboardText(result,mode='all',includeHeaders=true,productType='all'){
 const records=result.records.filter(r=>matchesScope(r,mode,productType));
 if(!records.length)throw Error('所选范围没有可复制的数据。');
 const rows=exportData(result,records);
 return (includeHeaders?rows:rows.slice(1)).map(row=>row.map(v=>String(v??'').replace(/[\t\r\n]+/g,' ')).join('\t')).join('\r\n');
}
function styledExcelBytes(XLSX,workbook){
 const bytes=XLSX.write(workbook,{type:'array',bookType:'xlsx'});
 const archive=XLSX.CFB.read(new Uint8Array(bytes),{type:'array'});
 const styles=XLSX.CFB.find(archive,'Root Entry/xl/styles.xml');
 if(!styles)throw Error('无法设置导出字体。');
 let xml=new TextDecoder().decode(styles.content);
 xml=xml.replace(/<fonts\b[\s\S]*?<\/fonts>/,fontBlock=>fontBlock.replace(/<name val="[^"]*"\s*\/>/g,'<name val="Arial"/>').replace(/<sz val="[^"]*"\s*\/>/g,'<sz val="12"/>').replace(/<scheme\b[^>]*\/>/g,''));
 if(workbook.pairedRows?.length){
  const fontId=Number(xml.match(/<fonts count="(\d+)"/)[1]);
  const styleId=Number(xml.match(/<cellXfs count="(\d+)"/)[1]);
  xml=xml.replace(/<fonts count="\d+"/,'<fonts count="'+(fontId+1)+'"').replace('</fonts>','<font><sz val="12"/><color rgb="FFCC0000"/><name val="Arial"/><b/></font></fonts>');
  xml=xml.replace(/<cellXfs count="\d+"/,'<cellXfs count="'+(styleId+1)+'"').replace('</cellXfs>','<xf numFmtId="0" fontId="'+fontId+'" fillId="0" borderId="0" xfId="0" applyFont="1"/></cellXfs>');
  const sheet=XLSX.CFB.find(archive,'Root Entry/xl/worksheets/sheet1.xml');
  let sheetXml=new TextDecoder().decode(sheet.content);
  const redRows=new Set(workbook.pairedRows);
  sheetXml=sheetXml.replace(/<row\b[^>]*r="(\d+)"[^>]*>[\s\S]*?<\/row>/g,(row,n)=>redRows.has(Number(n))?row.replace(/<c\b([^>]*)>/g,(_,attrs)=>'<c'+attrs.replace(/\s+s="[^"]*"/g,'')+' s="'+styleId+'">'):row);
  sheet.content=new TextEncoder().encode(sheetXml);sheet.size=sheet.content.length;
 }
 styles.content=new TextEncoder().encode(xml);styles.size=styles.content.length;
 return XLSX.CFB.write(archive,{type:'array',fileType:'zip',compression:true});
}
function makeWorkbook(XLSX,result,originalRows,mode='all',productType='all'){
 const selection=selectExport(result,originalRows,mode,productType);
 if(!selection.records.length)throw Error(mode==='issues'?'没有异常数据可下载。':'没有正常数据可下载。');
 const exportRows=exportData(result,selection.records);
 const exportHeaders=exportRows[0];
 const wb=XLSX.utils.book_new(),ws=XLSX.utils.aoa_to_sheet(exportRows);
 wb.pairedRows=selection.records.flatMap((r,i)=>r.alerts?.length?[i+2]:[]);
 ws['!cols']=exportHeaders.map((label,i)=>({wch:label==='商品名称'?62:label==='平台订单号'?26:label==='客户订单号'?15:i>=7?19:12}));
 ws['!autofilter']={ref:ws['!ref']};
 const raw=XLSX.utils.aoa_to_sheet(selection.originalRows);
 raw['!cols']=(originalRows[result.headerRow-1]||[]).map((_,i)=>({wch:i===0?26:25}));
 XLSX.utils.book_append_sheet(wb,ws,'整理结果');XLSX.utils.book_append_sheet(wb,raw,'原始数据');
 return wb;
}
root.OrderCleaner={REQUIRED,PRODUCTS,matchesScope,locate,parseCustomization,convert,selectExport,exportData,clipboardText,styledExcelBytes,makeWorkbook};
})(typeof globalThis!=='undefined'?globalThis:window);
