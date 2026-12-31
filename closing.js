/* Template-preserving export: edit worksheet payloads, retain original OOXML styles,
   widths, heights, drawings, print settings, merges and existing formulas. */
(() => {
'use strict';
const $=id=>document.getElementById(id), xml=s=>String(s??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&apos;'}[c]));
const text=b=>fflate.strFromU8(b), bytes=s=>fflate.strToU8(s), col=n=>XLSX.utils.encode_col(n);let lastChecks=[];
function cellXML(address,value,attrs='',formula=''){attrs=attrs.replace(/\s(?:r|t)="[^"]*"/g,'').replace(/\/\s*$/,'');
 if(value&&typeof value==='object'&&value.zenielRichMemo===true){
  // Plain memo text is not rewritten; only lines beginning "확인 필요:" are red.
  const chunks=String(value.text||'').split(/(^확인 필요:[^\r\n]*$)/gm).filter(x=>x!=='');
  const runs=chunks.map(x=>'<r>'+(x.startsWith('확인 필요:')?'<rPr><rFont val="맑은 고딕"/><b/><color rgb="FFFF0000"/></rPr>':'')+'<t xml:space="preserve">'+xml(x)+'</t></r>').join('');
  return '<c r="'+address+'"'+attrs+' t="inlineStr"><is>'+runs+'</is></c>';
 }
 if((value===''||value==null)&&!formula)return `<c r="${address}"${attrs}/>`;const numeric=typeof value==='number';return `<c r="${address}"${attrs}${numeric?'':' t="'+(formula?'str':'inlineStr')+'"'}>${formula?`<f>${xml(formula)}</f>`:''}${numeric||formula?`<v>${xml(value)}</v>`:`<is><t xml:space="preserve">${xml(value)}</t></is>`}</c>`;}
function replaceCells(source,changes,keepFormulas={}){
 source=window.ZenielXlsxPerformance.normalizeWorksheet(source).xml;
 const byRow=new Map();for(const [address,value]of Object.entries(changes)){const match=address.match(/^([A-Z]+)([1-9][0-9]*)$/);if(!match)throw Error('유효하지 않은 셀 주소: '+address);const row=Number(match[2]);if(!byRow.has(row))byRow.set(row,new Map());byRow.get(row).set(address,value);}
 const cellPattern=/<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g;
 const result=source.replace(/<row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/row>)/g,(full,attrs,body='')=>{
  const row=Number(attrs.match(/\br="([0-9]+)"/)?.[1]),pending=byRow.get(row);if(!pending)return full;byRow.delete(row);
  const cells=[];for(const match of body.matchAll(cellPattern)){const address=match[1].match(/\br="([A-Z]+[0-9]+)"/)?.[1];if(!address){cells.push({col:-1,xml:match[0]});continue;}let cell=match[0];if(pending.has(address)){const value=pending.get(address);pending.delete(address);const policy=keepFormulas[address];const formula=typeof policy==='string'?'<f>'+xml(policy)+'</f>':(policy?(match[2]||'').match(/<f\b[^>]*?(?:\/>|>[\s\S]*?<\/f>)/)?.[0]:'');const clean=match[1].replace(/\s(?:r|t)="[^"]*"/g,'').replace(/\/\s*$/,'');cell=formula?`<c r="${address}"${clean}${typeof value==='number'?'':' t="str"'}>${formula}<v>${xml(value)}</v></c>`:cellXML(address,value,clean);}
   cells.push({col:XLSX.utils.decode_cell(address).c,xml:cell});
  }
  for(const [address,value]of pending){const f=typeof keepFormulas[address]==='string'?keepFormulas[address]:'';cells.push({col:XLSX.utils.decode_cell(address).c,xml:cellXML(address,value,'',f)});}
  cells.sort((a,b)=>a.col-b.col);const extras=body.replace(cellPattern,'');
  // Show the appended verification line without hiding it inside a 15pt row.
  let rowAttrs=attrs.replace(/\/\s*$/,'');
  const memo=[...Object.entries(changes)].find(([cell,val])=>cell==='BU'+row&&val&&typeof val==='object'&&val.zenielRichMemo);
  if(memo){
    const count=String(memo[1].text).split(/\r?\n/).length,pt=Math.min(135,Math.max(30,count*17));
    rowAttrs=/\bht="[^"]*"/.test(rowAttrs)?rowAttrs.replace(/\bht="[^"]*"/,'ht="'+pt+'"'):rowAttrs+' ht="'+pt+'"';
    if(!/\bcustomHeight="/.test(rowAttrs))rowAttrs+=' customHeight="1"';
  }
  return `<row${rowAttrs}>${cells.map(c=>c.xml).join('')}${extras}</row>`;
 });
 if(byRow.size)throw Error('마감 양식에 필요한 행이 없습니다: '+[...byRow.keys()].join(', '));return result;
}

function sourceRows(original,rows){const prototypes=[...original.matchAll(/<row\b([^>]*\br="([0-9]+)"[^>]*?)(?:\/>|>([\s\S]*?)<\/row>)/g)];const styles=new Map();for(const m of prototypes)for(const c of(m[3]||'').matchAll(/<c\b([^>]*\br="([A-Z]+)[0-9]+"[^>]*)/g))if(!styles.has(c[2]))styles.set(c[2],c[1].match(/\bs="([0-9]+)"/)?.[1]);const data=rows.map((row,i)=>{const r=i+1,proto=prototypes[Math.min(i,prototypes.length-1)]?.[1]||'',attrs=proto.replace(/\s(?:r|spans)="[^"]*"/g,'').replace(/\/\s*$/,'');return `<row r="${r}"${attrs}>${row.map((v,j)=>cellXML(col(j)+r,v??'',styles.get(col(j))?` s="${styles.get(col(j))}"`:'')).join('')}</row>`;}).join('');return original.replace(/<sheetData\b[^>]*>[\s\S]*?<\/sheetData>/,`<sheetData>${data}</sheetData>`).replace(/<dimension\b[^>]*\/>/,`<dimension ref="A1:${col(Math.max(...rows.map(r=>r.length))-1)}${rows.length}"/>`);}
function appendAuditSheet(input,rows) {
 const z=fflate.unzipSync(new Uint8Array(input));
 let wb=text(z['xl/workbook.xml']),rels=text(z['xl/_rels/workbook.xml.rels']),types=text(z['[Content_Types].xml']);
 if(wb.includes('name="마감 수량 검증"'))return input;
 const sheetIds=[...wb.matchAll(/sheetId="([0-9]+)"/g)].map(m=>+m[1]);
 const relIds=[...rels.matchAll(/Id="rId([0-9]+)"/g)].map(m=>+m[1]);
 const physical=Object.keys(z).map(x=>x.match(/^xl\/worksheets\/sheet([0-9]+)[.]xml$/)).filter(Boolean).map(x=>+x[1]);
 const id=Math.max(0,...sheetIds)+1,rId='rId'+(Math.max(0,...relIds)+1),sheetNo=Math.max(0,...physical)+1;
 const sheetPath='xl/worksheets/sheet'+sheetNo+'.xml';
 const lines=[['마감월','점포','사번','성명','열','원본값','재계산값','검증 판정','확인 사항'],...(rows||[])];
 const content=lines.map((list,i)=>'<row r="'+(i+1)+'">'+list.map((v,j)=>cellXML(col(j)+(i+1),v??'')).join('')+'</row>').join('');
 const width=[15,20,17,16,10,16,17,23,63];
 const colXML=width.map((w,i)=>'<col min="'+(i+1)+'" max="'+(i+1)+'" width="'+w+'" customWidth="1"/>').join('');
 const worksheet='<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dimension ref="A1:I'+lines.length+'"/><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><sheetFormatPr defaultRowHeight="18"/><cols>'+colXML+'</cols><sheetData>'+content+'</sheetData><autoFilter ref="A1:I'+lines.length+'"/></worksheet>';
 if(!wb.includes('</sheets>')||!rels.includes('</Relationships>')||!types.includes('</Types>'))throw Error('마감 검증시트 추가 대상 통합문서 구조를 확인해주세요.');
 wb=wb.replace('</sheets>','<sheet name="마감 수량 검증" sheetId="'+id+'" r:id="'+rId+'"/></sheets>');
 rels=rels.replace('</Relationships>','<Relationship Id="'+rId+'" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet'+sheetNo+'.xml"/></Relationships>');
 types=types.replace('</Types>','<Override PartName="/'+sheetPath+'" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>');
 z['xl/workbook.xml']=bytes(wb);z['xl/_rels/workbook.xml.rels']=bytes(rels);z['[Content_Types].xml']=bytes(types);z[sheetPath]=bytes(worksheet);
 return fflate.zipSync(z,{level:6});
}
function buildClosing(template,templateBytes,state,result,sourceBooks,keepManual=true,previousWorkbook=null){
 const A=window.CostcoAnalyzer,W=window.ZenielWorkspace,month=result.month,d=state.months[month],zip=fflate.unzipSync(new Uint8Array(templateBytes));
 if(!template.Sheets.MX||!template.Sheets.Sheet3||!template.Sheets.sheet1)throw Error('MX, Sheet3, sheet1이 있는 제공된 마감 완성본을 선택하세요.');
 const wbXML=text(zip['xl/workbook.xml']),rels=text(zip['xl/_rels/workbook.xml.rels']),paths={};for(const m of wbXML.matchAll(/<sheet\b([^>]+)\/?\s*>/g)){const name=m[1].match(/\bname="([^"]+)"/)?.[1],rid=m[1].match(/\br:id="([^"]+)"/)?.[1];const rel=[...rels.matchAll(/<Relationship\b([^>]+)\/?\s*>/g)].find(x=>x[1].match(/\bId="([^"]+)"/)?.[1]===rid);if(name&&rel){let target=rel[1].match(/\bTarget="([^"]+)"/)?.[1];paths[name]=target.startsWith('/')?target.slice(1):'xl/'+target;}}
 const mx=template.Sheets.MX,roster=new Map();for(const [address,c]of Object.entries(mx))if(/^F[0-9]+$/.test(address)&&/^E[0-9]+/.test(String(c.v)))roster.set(String(c.v),Number(address.slice(1)));
 const people=new Map(d.plan.map(p=>[p.id,p]));let missing=[...people.keys()].filter(id=>!roster.has(id));if(missing.length)throw Error(`마감 양식에 없는 사번 ${missing.length}명: ${missing.join(', ')}. 인원 정보가 갱신된 양식이 필요합니다.`);
 lastChecks=[];const sameMonth=String(mx.M7?.v||'').slice(0,6)===month.replace('-','');
 const priorMX=previousWorkbook?.Sheets?.MX||(!sameMonth?mx:null);
 const priorNotes=new Map();
 if(priorMX)for(const [addr,cell]of Object.entries(priorMX)){
  if(!/^F[0-9]+$/.test(addr)||!/^E[0-9]+$/.test(String(cell.v)))continue;
  const note=priorMX['BU'+addr.slice(1)]?.v;
  if(typeof note==='string'&&note.trim())priorNotes.set(String(cell.v),note);
 }
 keepManual=keepManual&&sameMonth;
 const scope=A.resolveScope(state,month),days=new Date(+month.slice(0,4),+month.slice(5),0).getDate();
 const planned=new Map(d.plan.map(p=>[p.id+'|'+p.date,p])),att=new Map();for(const r of d.attendance){const k=r.id+'|'+r.date;let a=att.get(k)||{inTime:null,outTime:null,inStore:'',outStore:''};let cin=d.useModified?r.editedIn??r.inTime:r.inTime,cout=d.useModified?r.editedOut??r.outTime:r.outTime;if(cin!=null&&(a.inTime==null||cin<a.inTime)){a.inTime=cin;a.inStore=r.inStore;}if(cout!=null&&(a.outTime==null||cout>a.outTime)){a.outTime=cout;a.outStore=r.outStore;}att.set(k,a);}
 const tf=n=>n==null?'':`${String(Math.floor(n/60)).padStart(2,'0')}:${String(n%60).padStart(2,'0')}`;
 const label=v=>{const k=A.vacationType(v);return k.kind==='대체휴일'?(k.units===.5?'대체휴무0.5':'대체휴무'):k.kind==='반차'?'반차':k.kind==='근무'?'출근미등록':v;};
 const values=new Map(),mxChanges={},mxFormulas={},s3Changes={},s3Formulas={},raw=[['이름','근무일자','이름근무일자','(실제)출근시간','(실제)퇴근시간','(변경)퇴근시간','출근지점','퇴근지점']];
 for(const [id,row]of roster){const p=people.get(id);const dayValues=[];for(let day=1;day<=31;day++){const date=month+'-'+String(day).padStart(2,'0'),pl=planned.get(id+'|'+date),a=att.get(id+'|'+date),address=col(day+11)+row,old=mx[address]?.v;let v=!p||day>days?'':a?.inTime!=null?tf(a.inTime):pl?label(pl.value):'';if(keepManual&&p&&day<=days&&typeof old==='string'&&!/^\d\d:\d\d$/.test(old)&&old!==''&&old!==v)v=old;mxChanges[address]=v;dayValues.push(v);if(p&&day<=days)raw.push([p.name,date.replaceAll('-',''),p.name+date.replaceAll('-',''),v,tf(a?.outTime), '',a?.inStore||'',a?.outStore||'']);}
 values.set(id,dayValues);if(p){mxChanges['B'+row]=W.manager(p.store);mxChanges['E'+row]=p.store.replace('코스트코','').trim();mxChanges['G'+row]=p.name;if(state.hires?.[id])mxChanges['H'+row]=Math.round((Date.parse(state.hires[id]+'T00:00:00Z')-Date.UTC(1899,11,30))/86400000);}else for(const c of ['B','C','D','E','F','G','H','I'])mxChanges[c+row]='';
 if(!keepManual){for(const c of ['BE','BR','BS','BT'])mxChanges[c+row]='';}
 if(p){
  // Copy the prior month's BU value byte-for-byte as a string: no interpretation,
  // no combining with the current template's different memo, no auto-correction.
  const previousText=priorNotes.has(id)?priorNotes.get(id):null;
  const templateText=typeof mx['BU'+row]?.v==='string'?mx['BU'+row].v:'';
  const memoText=previousText!==null?previousText:templateText;
  if(previousText!==null){
    lastChecks.push([month,p.store,id,p.name,'BU',templateText,previousText,'전월 비고 원문 이월','동일 사번의 BU 글자 그대로 복사']);
  }
  const alerts=[],dateCutoff=d.cutoff&&d.cutoff.startsWith(month)?d.cutoff:month+'-'+String(days).padStart(2,'0');
  for(let day=1;day<=days;day++){
    const date=month+'-'+String(day).padStart(2,'0');
    if(date>dateCutoff)continue;
    const planDay=planned.get(id+'|'+date),attendanceDay=att.get(id+'|'+date);
    const hasClock=attendanceDay?.inTime!=null,planValue=planDay?.value||'';
    const kind=planDay?A.vacationType(planValue).kind:'';
    const dateLabel=String(+month.slice(5))+'/'+String(day).padStart(2,'0');
    if(hasClock&&['휴무','대체휴일','연차'].includes(kind)){
      alerts.push(dateLabel+' 계획 '+planValue+' / 출근 기록 '+tf(attendanceDay.inTime)+' 병존');
    }else if(hasClock&&!planDay){
      alerts.push(dateLabel+' 출근 기록은 있으나 근무계획 미등록');
    }else if(planDay&&kind==='근무'&&!hasClock){
      alerts.push(dateLabel+' 근무계획 '+planValue+' / 출근 기록 미등록');
    }
  }
  const unique=[...new Set(alerts)],existingLines=new Set(String(memoText).split(/\r?\n/));
  const toAdd=unique.map(v=>'확인 필요: '+v).filter(v=>!existingLines.has(v));
  const finalMemo=String(memoText)+(toAdd.length?(memoText&&!String(memoText).endsWith('\n')?'\n':'')+toAdd.join('\n'):'');
  if(finalMemo!==''||previousText!==null){
    mxChanges['BU'+row]=toAdd.length||finalMemo.split(/(^확인 필요:[^\r\n]*$)/gm).length>1?{zenielRichMemo:true,text:finalMemo}:finalMemo;
  }
  for(const item of toAdd)lastChecks.push([month,p.store,id,p.name,'BU',memoText,item,'확인 필요','실제 계획과 출근 기록 상충 · 오류 확정 아님']);
 }else mxChanges['BU'+row]='';
 // All BC~BQ count fields derive from current month's displayed MX daily cells.
 if(p){
  const real=dayValues.slice(0,days),rng=`$M${row}:$${col(days+11)}${row}`;
  const eq=v=>real.filter(x=>String(x||'').trim()===v).length;
  const full=eq('대체휴무'),half=eq('대체휴무0.5')+eq('대체휴무(0.5)');
  const rest=eq('휴무'),used=full+half*.5;
  const work=real.filter(v=>{const z=String(v||'');return z.length===5&&z[2]===':'&&!Number.isNaN(Number(z.slice(0,2)))&&!Number.isNaN(Number(z.slice(3)))||z==='출근'||z==='출근미등록';}).length;
  const be=keepManual?mx['BE'+row]?.v:'';
  const fields=[
   ['BC',full,`COUNTIF(${rng},"대체휴무")`],
   ['BD',work,`COUNTIF(${rng},"??:??")+COUNTIF(${rng},"출근")+COUNTIF(${rng},"출근미등록")`],
   ['BF',used,`BC${row}+BI${row}*0.5`],
   ['BH',rest,`COUNTIF(${rng},"휴무")`],
   ['BI',half,`COUNTIF(${rng},"대체휴무0.5")+COUNTIF(${rng},"대체휴무(0.5)")`],
   ['BJ',eq('출근'),`COUNTIF(${rng},"출근")`],
   ['BK',eq('교육')+eq('해외연수'),`COUNTIF(${rng},"교육")+COUNTIF(${rng},"해외연수")`],
   ['BL',eq('반차')+eq('오전반차')+eq('오후반차'),`COUNTIF(${rng},"*반차")`],
   ['BM',eq('연차'),`COUNTIF(${rng},"연차")`],
   ['BN',eq('공가'),`COUNTIF(${rng},"공가")`],
   ['BO',eq('무급휴무')+eq('무급휴가'),`COUNTIF(${rng},"무급휴무")+COUNTIF(${rng},"무급휴가")`],
   ['BP',eq('경조')+eq('경조사')+eq('경조휴가'),`COUNTIF(${rng},"경조")+COUNTIF(${rng},"경조사")+COUNTIF(${rng},"경조휴가")`],
   ['BQ',full+rest-eq('출근'),`BC${row}+BH${row}-BJ${row}`],
   ['BG',typeof be==='number'?be-used:'',`IF(BE${row}="","",BE${row}-BF${row})`]
  ];
  for(const [c,v,f]of fields){
   const old=mx[c+row]?.v??'',status=old===''?'원본 수량 미입력':typeof old==='number'&&typeof v==='number'&&Math.abs(old-v)<.00001?'일치':'자동 재계산';
   mxChanges[c+row]=v;mxFormulas[c+row]=f;
   lastChecks.push([month,p.store,id,p.name,c,old,v,status,'MX 날짜별 근태 상태 재계산']);
  }
  lastChecks.push([month,p.store,id,p.name,'BE',be,be,be===''?'발생기준 별도관리':'수기 발생 기준','발생·선사용은 담당자 기준 유지(음수도 오류로 단정하지 않음)']);
  // Negative BG may represent valid advance use of a future substitute-holiday entitlement.
 }
 // Preserve other workbook formulas (but not the columns recalculated above).
 for(const [address,cell]of Object.entries(mx)){
  if(!cell.f||!address.endsWith(String(row))||XLSX.utils.decode_cell(address).r!==row-1)continue;
  if(mxFormulas[address])continue;
  const f=cell.f,matches=[...f.matchAll(/"([^"]*)"/g)].map(x=>x[1]);let value;
  const up=f.toUpperCase();
  if(up.startsWith('COUNTIF(')||up.startsWith('COUNTIFS('))value=dayValues.filter(v=>matches.every(t=>t.startsWith('<>')?v!==t.slice(2):v===t)).length;
  if(value!==undefined){mxChanges[address]=value;mxFormulas[address]=true;}
 }

 }
 for(let day=1;day<=31;day++){mxChanges[col(day+11)+'7']=day<=days?Number(month.replace('-','')+String(day).padStart(2,'0')):'';mxChanges[col(day+11)+'8']=day<=days?['일','월','화','수','목','금','토'][new Date(+month.slice(0,4),+month.slice(5)-1,day).getDay()]:'';s3Changes[col(day+8)+'5']=day<=days?Number(month.replace('-','')+String(day).padStart(2,'0')):'';}
 mxChanges.B4=`■${month.slice(0,4)}년 ${+month.slice(5)}월 MX 큐레이터 출퇴근현황`;if(!sameMonth){mxChanges.B5='※ 대체휴무 기준과 수기 확인란을 입력한 후 마감하세요.';mxChanges.I6='입사일 확인';mxChanges.BE7=`${+month.slice(5)}월 기준\n대체휴무`;mxChanges.BF7=`${+month.slice(5)}월 사용\n대체휴무`;}
 for(const [address,cell]of Object.entries(template.Sheets.Sheet3)){if(!/^F[0-9]+$/.test(address)||!roster.has(String(cell.v)))continue;const row=Number(address.slice(1)),id=String(cell.v),p=people.get(id);if(!p)for(const c of ['B','C','D','E','F','G','H','I'])s3Changes[c+row]='';else{s3Changes['B'+row]=W.manager(p.store);s3Changes['E'+row]=p.store.replace('코스트코','').trim();s3Changes['G'+row]=p.name;}for(let day=1;day<=31;day++){const a=col(day+8)+row;s3Changes[a]=values.get(id)?.[day-1]||'';if(template.Sheets.Sheet3[a]?.f)s3Formulas[a]=true;}}
 zip[paths.MX]=bytes(replaceCells(text(zip[paths.MX]),mxChanges,mxFormulas));zip[paths.Sheet3]=bytes(replaceCells(text(zip[paths.Sheet3]),s3Changes,s3Formulas));zip[paths.sheet1]=bytes(sourceRows(text(zip[paths.sheet1]),raw));
 for(const [name,key]of [['근무계획표','filePlan'],['근무시간표','fileHours'],['연차RAW','fileLeave']]){if(paths[name]&&sourceBooks?.[key]){let sheet=sourceBooks[key].Sheets[sourceBooks[key].SheetNames[0]],rows=XLSX.utils.sheet_to_json(sheet,{header:1,defval:'',raw:true});if(name==='연차RAW'){
 const old=template.Sheets[name],byCol=XLSX.utils.sheet_to_json(old,{header:1,defval:'',raw:true});for(let i=0;i<rows.length;i++){rows[i][13]=i?rows[i][8]:'';rows[i][14]=i?String(rows[i][6]||'').replaceAll('-',''):'';const id=byCol[i]?.[18];for(let j=18;j<23;j++)rows[i][j]=byCol[i]?.[j]??'';if(i&&id){for(const [j,t]of [[20,'반차'],[21,'연차'],[22,'대체휴무']])rows[i][j]=d.leave.filter(l=>l.id===String(id)&&l.type===t).reduce((s,l)=>s+l.count,0);}}
 }let updated=sourceRows(text(zip[paths[name]]),rows);
 // Retain the annual RAW sheet's original helper/summary formulas and cached values.
 if(name==='연차RAW'){const oldXML=text(zip[paths[name]]);for(const m of oldXML.matchAll(/<c\b([^>]*\br="([A-Z]+[0-9]+)"[^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)){const formula=(m[3]||'').match(/<f\b[^>]*(?:\/>|>[\s\S]*?<\/f>)/)?.[0];if(!formula)continue;const address=m[2],re=new RegExp(`<c\\b([^>]*\\br="${address}"[^>]*)(?:\\/>|>([\\s\\S]*?)<\\/c>)`);updated=updated.replace(re,(full,attrs,body='')=>`<c${attrs.replace(/\st="[^"]*"/g,'')}>${formula}${body.match(/<v>[\s\S]*?<\/v>/)?.[0]||'<v>0</v>'}</c>`);}}
 zip[paths[name]]=bytes(updated);}}
 zip['xl/workbook.xml']=bytes(wbXML.replace(/<calcPr\b[^>]*\/>/,'<calcPr calcId="191029" calcMode="auto" fullCalcOnLoad="0" forceFullCalc="0" calcOnSave="1"/>'));
 const combined=window.ZenielWeeklyLayout.applyWeeks(window.ZenielXlsxPerformance.optimize(fflate.zipSync(zip,{level:6})).bytes,month);return appendAuditSheet(combined,lastChecks);
}
function init(){const holder=document.createElement('div');holder.className='closing-controls';holder.innerHTML='<label>마감 기준 양식 (기존 완성본)<br><input id="fileTemplate" type="file" accept=".xlsx"><small>원본 서식·수식을 그대로 사용합니다. 인원 변경 시 최신 양식을 선택하세요.</small></label><label>전월 마감 파일 (BU 비고 이월용)<br><input id="filePriorClosing" type="file" accept=".xlsx"><small>전월 마감 엑셀을 넣으면 사번 기준으로 비고를 가져옵니다.</small></label><label><input id="keepManual" type="checkbox" checked> 같은 월의 기존 수기 보정 유지</label><button id="closingDownload" class="btn btn-primary">마감용 엑셀 다운로드 ↧</button><small id="closingStatus" role="status">분석 완료 후 기준 양식을 선택해 다운로드하세요. 다른 월에는 기존 수기값을 비워둡니다.</small>';$('report').querySelector('.section-header').after(holder);
 $('closingDownload').onclick=async()=>{const b=$('closingDownload');try{const A=window.CostcoAnalyzer,r=A.getResult(),state=A.getState();if(!r)throw Error('먼저 월별 근태 분석을 실행하세요.');const file=$('fileTemplate').files[0];if(!file)throw Error('제공한 마감 완성본을 기준 양식으로 선택하세요.');b.disabled=true;$('closingStatus').textContent='원본 양식에 월별 자료를 반영하고 있습니다…';const buffer=await file.arrayBuffer(),template=XLSX.read(buffer,{type:'array',cellStyles:true}),books={};for(const id of ['filePlan','fileLeave','fileHours'])books[id]=await A.readFile($(id).files[0]);const priorFile=$('filePriorClosing').files?.[0];const prior=priorFile?XLSX.read(await priorFile.arrayBuffer(),{type:'array',cellStyles:true}):null;const output=buildClosing(template,buffer,state,r,books,$('keepManual').checked,prior);window.ZenielWorkspace.saveBlob(new Blob([output],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}),`ZENIEL_코스트코_마감_${r.month.replace('-','')}.xlsx`);$('closingStatus').textContent='마감 파일 생성 완료 · BC~BQ 전수 검증표 '+lastChecks.length+'행 포함. BE 발생 기준 수기 확인 후 최종 마감하세요.';}catch(e){$('closingStatus').textContent='생성 실패: '+e.message;}finally{b.disabled=false;}};
}
window.ZenielClosing={buildClosing,replaceCells,sourceRows,getLastChecks:()=>lastChecks};document.addEventListener('DOMContentLoaded',init);
})();
