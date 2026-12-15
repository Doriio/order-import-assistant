const $=id=>document.getElementById(id);
let inputBook=null,sourceRows=null,result=null,fileName='',busy=false,loadId=0,libraryReady=false;
function status(text,error=false){$('status').textContent=text;$('status').classList.toggle('error',error);}
const downloadOptions=[['download','all','全部数据'],['downloadIssues','issues','异常数据'],['downloadNormal','normal','正常数据'],['downloadNoncustom','noncustom','不涉及定制']];
function updateDownloads(){
 $('copyFeishu').disabled=busy||!result;
 const issues=result?result.records.filter(r=>OrderCleaner.matchesScope(r,'issues')).length:0;
 for(const [id,mode,label] of downloadOptions){
  const count=result?result.records.filter(r=>OrderCleaner.matchesScope(r,mode,$('productType').value)).length:0;
  $(id).disabled=busy||count===0;
  $(id).textContent='下载'+label+(result?'（'+count+'）':'');
 }
}
function clearResult(){
 $('copyStatus').textContent='';result=null;sourceRows=null;updateDownloads();$('preview').hidden=true;$('metrics').hidden=true;$('empty').hidden=false;$('downloadError').hidden=true;$('issues').checked=false;}
function setBusy(value){busy=value;$('choose').disabled=value||!libraryReady;$('sheet').disabled=value;updateDownloads();}
function render(){
 const records=result.records,issues=records.filter(r=>r.notes.length).length;
 $('metrics').replaceChildren();
 for(const [value,label,warn]of [[records.length,'行商品',false],[records.filter(r=>OrderCleaner.matchesScope(r,'normal')).length,'行正常定制',false],[issues,'行定制异常',true],[records.filter(r=>r.custom===false).length,'行不涉及定制',false]]){
  const span=document.createElement('span');span.className='metric'+(warn?' warn':'');
  const b=document.createElement('b');b.textContent=value;span.append(b,document.createTextNode(label));$('metrics').append(span);
 }
 $('metrics').hidden=false;$('empty').hidden=true;$('preview').hidden=false;updateDownloads();
 renderTable();
}
function renderTable(){
 $('thead').replaceChildren();$('tbody').replaceChildren();
 const tr=document.createElement('tr');
 result.output[0].forEach(label=>{const th=document.createElement('th');th.textContent=label;tr.append(th);});$('thead').append(tr);
 const mode=$('copyScope').value;
 const indexes=result.records.map((r,i)=>({r,i})).filter(({r})=>OrderCleaner.matchesScope(r,mode,$('productType').value));
 for(const {r,i}of indexes.slice(0,200)){
  const row=document.createElement('tr');row.title='原表第 '+r.sourceRow+' 行';if(r.alerts?.length)row.className='pair-review';
  result.output[i+1].forEach((value,j)=>{const td=document.createElement('td');td.textContent=value??'';if(j===result.output[0].length-1&&r.notes.length)td.className='warning';row.append(td);});$('tbody').append(row);
 }
 if(!indexes.length){const row=document.createElement('tr'),cell=document.createElement('td');cell.colSpan=result.output[0].length;cell.textContent='当前筛选没有数据。';row.append(cell);$('tbody').append(row);}
 $('previewCount').textContent='显示 '+Math.min(indexes.length,200)+' / '+indexes.length+' 行';
}
function processSheet(){
 clearResult();
 try{
  const ws=inputBook.Sheets[$('sheet').value];
  const range=XLSX.utils.decode_range(ws['!ref']||'A1');
  if(range.e.r>50000||range.e.c>500)throw Error('工作表超出处理范围（最多 50,000 行、501 列），请缩小数据范围后上传。');
  sourceRows=XLSX.utils.sheet_to_json(ws,{header:1,defval:null,raw:true,blankrows:true});
  result=OrderCleaner.convert(sourceRows);render();
  const n=result.records.filter(r=>OrderCleaner.matchesScope(r,'issues')).length;
  status('整理完成：共 '+result.records.length+' 行商品'+(n?'，其中 '+n+' 行需要核对。':'，名字数量均匹配。')+'\n订单商品数量保持原值；未匹配商品已保留。');
 }catch(error){clearResult();status(error.message||'工作表整理失败，请检查文件格式。',true);}
}
async function loadFile(file){
 if(!file||busy)return;
 const id=++loadId;clearResult();inputBook=null;$('sheetPanel').hidden=true;$('fileInfo').replaceChildren();
 if(!libraryReady){status('Excel组件尚未加载完成，请稍后再试。',true);return;}
 if(!/\.(xlsx|xls)$/i.test(file.name)){status('请选择 .xlsx 或 .xls 文件。',true);return;}
 if(file.size>20*1024*1024){status('文件超过 20 MB，请拆分后再上传。',true);return;}
 setBusy(true);status('正在读取并整理，请稍候…');
 try{
  fileName=file.name;const buffer=await file.arrayBuffer();if(id!==loadId)return;
  inputBook=XLSX.read(buffer,{type:'array',cellDates:false,cellFormula:false,cellHTML:false});
  if(!inputBook.SheetNames.length)throw Error('文件中没有工作表。');
  $('fileInfo').textContent=fileName+' · '+(file.size/1024).toFixed(1)+' KB';
  $('sheet').replaceChildren();
  for(const name of inputBook.SheetNames){const option=document.createElement('option');option.value=name;option.textContent=name;$('sheet').append(option);}
  // 优先选择有匹配表头的工作表；其他工作表仍可手动选择。
  for(const name of inputBook.SheetNames){
   const ws=inputBook.Sheets[name];
   try{const rr=XLSX.utils.decode_range(ws['!ref']||'A1');if(rr.e.c>500)continue;
    const first=XLSX.utils.sheet_to_json(ws,{header:1,defval:null,range:{s:{r:0,c:0},e:{r:Math.min(29,rr.e.r),c:rr.e.c}}});
    OrderCleaner.locate(first);$('sheet').value=name;break;
   }catch{}
  }
  $('sheetPanel').hidden=false;processSheet();
 }catch(error){inputBook=null;clearResult();status('无法读取文件：'+(error.message||'请确认是有效且未加密的 Excel 文件。'),true);}
 finally{setBusy(false);$('file').value='';}
}
$('choose').onclick=()=>$('file').click();$('file').onchange=e=>loadFile(e.target.files[0]);
$('sheet').onchange=processSheet;
$('productType').onchange=()=>{updateDownloads();$('copyStatus').textContent='';if(result)renderTable();};
$('copyScope').onchange=()=>{
 $('issues').checked=$('copyScope').value==='issues';
 $('copyStatus').textContent='';
 if(result)renderTable();
};
$('issues').onchange=()=>{
 $('copyScope').value=$('issues').checked?'issues':'all';
 $('copyStatus').textContent='';
 if(result)renderTable();
};
for(const event of ['dragenter','dragover'])$('drop').addEventListener(event,e=>{e.preventDefault();$('drop').classList.add('over');});
for(const event of ['dragleave','drop'])$('drop').addEventListener(event,e=>{e.preventDefault();$('drop').classList.remove('over');});
$('drop').addEventListener('drop',e=>{if(e.dataTransfer.files.length!==1){status('每次请选择一个 Excel 文件。',true);return;}loadFile(e.dataTransfer.files[0]);});
for(const [id,mode,label] of downloadOptions) $(id).onclick=()=>{
 if(!result||busy)return;
 $('downloadError').hidden=true;
 try{
  const wb=OrderCleaner.makeWorkbook(XLSX,result,sourceRows,mode,$('productType').value);
  const bytes=OrderCleaner.styledExcelBytes(XLSX,wb),url=URL.createObjectURL(new Blob([bytes],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}));
  const link=document.createElement('a');link.href=url;link.download=fileName.replace(/\.(xlsx|xls)$/i,'')+'_'+label+'.xlsx';link.click();setTimeout(()=>URL.revokeObjectURL(url),1000);
 }catch(error){$('downloadError').textContent='导出失败：'+error.message;$('downloadError').hidden=false;}
};
setBusy(false);
const library=document.createElement('script');library.src='vendor/xlsx.full.min.js';
library.onload=()=>{if(!globalThis.XLSX){status('Excel组件不可用，请刷新重试。',true);return;}libraryReady=true;setBusy(false);status('准备就绪。选择文件即可自动整理。');};
library.onerror=()=>status('Excel组件加载失败，请刷新页面后重试。',true);
document.head.append(library);

$('copyFeishu').onclick=async()=>{
 if(!result||busy)return;
 try{
  const text=OrderCleaner.clipboardText(result,$('copyScope').value,$('copyHeaders').checked,$('productType').value);
  await navigator.clipboard.writeText(text);
  $('copyStatus').textContent='已复制。请在飞书选择起始单元格后粘贴；使用目标区域的字体和字号，建议先设为12号。';
 }catch(error){$('copyStatus').textContent='复制失败：'+error.message+' 请检查浏览器剪贴板权限后重试。';}
};
