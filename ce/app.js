/* CE monthly-only exporter. Runs locally in the user's browser. */
(()=>{'use strict';
const CE=globalThis.CECore;
if(!CE)throw Error('core.js not loaded');
const $=id=>document.getElementById(id);let last=null;
const clean=v=>String(v??'');const escape=v=>clean(v).replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;','>':'&gt;'}[c]));
const col=n=>{let s='';for(n++;n;n=Math.floor((n-1)/26))s=String.fromCharCode(65+(n-1)%26)+s;return s;};
function status(v,fail=false){$('status').textContent=v;$('status').className=fail?'status error':'status';}
function setupMonth(){const now=new Date(),mon=CE.iso(now.getFullYear(),now.getMonth()+1,1).slice(0,7);$('month').value=mon;syncCutoff();}
function syncCutoff(){let m=$('month').value;if(!m)return;let current=CE.iso(new Date().getFullYear(),new Date().getMonth()+1,new Date().getDate());let end=CE.iso(+m.slice(0,4),+m.slice(5),CE.monthDays(m));$('cutoff').value=current.startsWith(m)?current:end;$('cutoff').min=m+'-01';$('cutoff').max=end;}
async function workbookOf(id,mandatory=false){let f=$(id).files?.[0];if(!f){if(mandatory)throw Error($(`label-${id}`)?.textContent+' 파일을 올려주세요.');return null;}let buf=await f.arrayBuffer();return XLSX.read(buf,{type:'array',cellDates:false,cellNF:true});}
const firstRows=w=>{let s=w.Sheets[w.SheetNames[0]];return XLSX.utils.sheet_to_json(s,{header:1,raw:true,defval:''});};
function rowsAt(w,name){if(!w)return null;let s=w.Sheets[name]||w.Sheets[w.SheetNames[0]];return XLSX.utils.sheet_to_json(s,{header:1,raw:true,defval:''});}
async function analyzeClick(){if(typeof XLSX==='undefined'){status('엑셀 라이브러리를 불러오지 못했습니다. 인터넷 연결 후 새로고침해 주세요.',true);return;}try{
 $('analyzeBtn').disabled=true;status('원본 파일을 읽고 CE 인력을 검증하고 있습니다…');const m=$('month').value;if(!/^\d{4}-\d{2}$/.test(m))throw Error('분석할 연·월을 선택해 주세요.');

 const [p,a,b]=await Promise.all([workbookOf('plan',true),workbookOf('attendance',true),workbookOf('base',true)]);
 if(!b.Sheets['인력'])throw Error('영업시간 DB 파일에서 "인력" 시트를 찾지 못했습니다. A~D열에 CE 직원 사번/이름/부서를 입력해 주세요.');
 const roster=CE.parseRoster(rowsAt(b,'인력')),hours=CE.parseHours(rowsAt(b,'영업시간DB'));
 if(!roster.length)throw Error('인력 시트 D열에서 CE가 지정된 실제 직원이 아직 없습니다. CE 사번·성명을 등록한 뒤 마감할 수 있습니다.');
 if(!Object.keys(hours).length)throw Error('인력 및 점포별 근무시간 파일의 영업시간DB가 비어 있습니다.');
 const plan=CE.parsePlan(firstRows(p),m,roster);
 const attendance=CE.parseAttendance(firstRows(a));
 const data=CE.analyze({people:plan.people,attendance,hours,month:m,cutoff:$('cutoff').value,modified:$('useModified').checked,initialIssues:plan.issues});
 last={data,plan,attendance,roster,hasHours:true};
 const counts={people:data.people.length,late:data.late.length,missing:data.missingIn.length+data.missingOut.length,issues:data.issues.length};for(let [k,v] of Object.entries(counts))$(k+'Stat').textContent=String(v);
 $('resultWrap').hidden=false;$('downloadBtn').disabled=false;showSummary(data);status(`분석 완료 · ${m} CE ${data.people.length}명 / 휴무 기준 월 6회 · 엑셀 다운로드 가능`);
 }catch(e){last=null;$('downloadBtn').disabled=true;status(e.message||String(e),true);console.error(e);}finally{$('analyzeBtn').disabled=false;}}
function showSummary(d){let rows=d.summaries.slice().sort((a,b)=>a.person.store.localeCompare(b.person.store,'ko')||a.person.name.localeCompare(b.person.name,'ko'));
 $('peopleBody').innerHTML=rows.map(r=>`<tr><td>${escape(r.person.store)}</td><td>${escape(r.person.name)}</td><td>${r.rest}</td><td>${r.sub}</td><td>${r.annual}</td><td>${r.late}</td><td>${r.missingIn}</td><td>${r.missingOut}</td><td><span class="tag ${r.restStatus==='정상'?'good':/확인/.test(r.restStatus)?'pending':'bad'}">${escape(r.restStatus)}</span></td></tr>`).join('');
 $('issuePreview').innerHTML=d.issues.slice(0,9).map(i=>`<div><b>${escape(i.kind)}</b><span>${escape(i.name)} ${escape(i.date)} · ${escape(i.detail)}</span></div>`).join('')||'<p>추가 확인 사항이 없습니다.</p>';
}
const C={navy:'123C35',green:'116F52',mint:'E5F4ED',gray:'EEF2F0',ink:'18352F',muted:'58716A',red:'C14949',white:'FFFFFF',cream:'FFF4D8',blue:'DCEAFE'};
const styles={title:{font:{name:'맑은 고딕',sz:18,bold:true,color:{rgb:C.white}},fill:{fgColor:{rgb:C.navy}},alignment:{vertical:'center',horizontal:'left'}},meta:{font:{name:'맑은 고딕',sz:10,color:{rgb:C.muted}},fill:{fgColor:{rgb:'F6F9F7'}},alignment:{vertical:'center'}},head:{font:{name:'맑은 고딕',sz:10,bold:true,color:{rgb:C.ink}},fill:{fgColor:{rgb:C.mint}},alignment:{vertical:'center',horizontal:'center',wrapText:true},border:{bottom:{style:'thin',color:{rgb:'BDCDC5'}}}},data:{font:{name:'맑은 고딕',sz:10,color:{rgb:C.ink}},alignment:{vertical:'center'},border:{bottom:{style:'hair',color:{rgb:'EDF1EF'}}}},editable:{font:{name:'맑은 고딕',sz:10,bold:true,color:{rgb:C.ink}},fill:{fgColor:{rgb:C.cream}},alignment:{vertical:'center',horizontal:'center'}}};
function addSheet(wb,title,headers,data,widths=[],note=''){const body=[[title],[`기준월 ${last.data.month}  |  ${new Date().toLocaleDateString('ko-KR')} 생성  |  월 6회 정기휴무`],[note],[],headers,...data];let ws=XLSX.utils.aoa_to_sheet(body);
 const size=headers.length,ends=col(size-1);ws['!merges']=[{s:{r:0,c:0},e:{r:0,c:size-1}},{s:{r:1,c:0},e:{r:1,c:size-1}},{s:{r:2,c:0},e:{r:2,c:size-1}}];ws['!rows']=[{hpt:33},{hpt:23},{hpt:28},{hpt:10},{hpt:36}];ws['!cols']=headers.map((_,i)=>({wch:widths[i]||14}));ws['!freeze']={xSplit:Math.min(3,headers.length),ySplit:5};ws['!autofilter']={ref:`A5:${ends}${Math.max(5,5+data.length)}`};for(let i=1;i<=size;i++){let a=col(i-1);for(let [r,style] of [[1,styles.title],[2,styles.meta],[3,styles.meta],[5,styles.head]]){let cell=ws[`${a}${r}`]||{t:'s',v:''};cell.s=style;ws[`${a}${r}`]=cell;}}for(let r=6;r<6+data.length;r++){for(let c=0;c<size;c++){let addr=col(c)+r,cell=ws[addr]||{t:'s',v:''};cell.s=styles.data;ws[addr]=cell;}}XLSX.utils.book_append_sheet(wb,ws,title);return ws;}
function formula(ws,address,value,cache=0,text=false){let p=ws[address]||{t:'n',v:0};p.f=value.replace(/^=/,'');p.v=cache;p.t=text?'s':'n';ws[address]=p;}
function colored(ws,addr,rgb){let p=ws[addr]||{t:'s',v:''};p.s={...styles.data,fill:{fgColor:{rgb}}};ws[addr]=p;}
const columnIndex=k=>[...k].reduce((n,c)=>n*26+c.charCodeAt(0)-64,0)-1;
function buildCEAlignedMain(wb,d,summary,reviewRef,count){
 const dates=d.dates,m=d.month,lastCol=col(78);
 const grid=Array.from({length:8+summary.length},()=>Array(79).fill(''));
 grid[3][1]=`■${m.replace('-','년 ')}월 CE 상담사 출퇴근현황`;
 grid[4][1]='- 월 정규 휴무일수 6일, 대체휴무 및 연차는 별도 집계';
 grid[6][10]='소정근로시간';
 const names={'B':'매니저','C':'지역','D':'매장코드','E':'매장명','F':'사번','G':'성명','H':'제니엘입사일','I':'그룹입사일','J':'퇴사일','K':'월','L':'일'};
 const dailyStart=12;
 const weekdays=['일','월','화','수','목','금','토'];
 for(let j=0;j<31;j++){let x=dates[j]||'',k=dailyStart+j;if(x){grid[6][k]=+x.replace(/-/g,'');let a=x.split('-').map(Number);grid[7][k]=weekdays[new Date(a[0],a[1]-1,a[2]).getDay()];}}
 const labels={'AR':'출근수정','AS':'휴무수정','AT':'대체휴무수정','AU':'문화행사 수정','AV':'반차수정','AW':'연차수정','AX':'병가수정','AY':'무급휴무 수정','AZ':'교육수정','BA':'경조수정','BB':'예비군','BC':'대체휴무','BD':'근무자입력','BE':`${+m.slice(5)}월 기준 대체휴무`,'BF':`${+m.slice(5)}월 사용 대체휴무`,'BG':'미사용 대체휴무','BH':'휴무','BI':'대체휴무(0.5)','BJ':'출근 수정','BK':'교육','BL':'반차','BM':'연차','BN':'공가','BO':'무급휴무','BP':'경조사','BQ':'총일수','BR':'연차신청(제모스)','BS':'출근증빙','BT':'수정완료','BU':'비고','BV':'지각건수','BW':'출근 미등록','BX':'퇴근 미등록','BY':'근태 확인건수','BZ':'확인상태','CA':'휴무판정'};
 for(const [k,v] of Object.entries(names))grid[7][columnIndex(k)]=v;
 for(const [k,v] of Object.entries(labels))grid[6][columnIndex(k)]=v;
 let fmt=[];
 const planRange=r=>`M${r}:AQ${r}`;
 summary.forEach((x,i)=>{
  const p=x.person,r=i+9,g=grid[8+i];g[1]=p.manager||'';g[2]=p.region||'';g[3]=p.storeCode||'';g[4]=p.store;g[5]=p.id;g[6]=p.name;g[7]=p.hire||'';
  for(let j=0;j<dates.length;j++)g[dailyStart+j]=x.dayValues[dates[j]]||'';
  const rng=planRange(r),f={};
  f.BC=`COUNTIF(${rng},"*대체휴무*")+COUNTIF(${rng},"*대체휴일*")`;
  f.BF=f.BC;
  f.BH=`COUNTIF(${rng},"휴무*")+COUNTIF(${rng},"정기휴무*")`;
  f.BK=`COUNTIF(${rng},"*교육*")`;
  f.BL=`COUNTIF(${rng},"*반차*")*0.5`;
  f.BM=`COUNTIF(${rng},"*연차*")`;
  f.BO=`COUNTIF(${rng},"*무급휴무*")`;
  f.BP=`COUNTIF(${rng},"*경조*")`;
  f.BQ=`BH${r}+BC${r}+BL${r}+BM${r}+BO${r}+BP${r}`;
  f.BV=count('지각',`$F${r}`);f.BW=count('출근 미등록',`$F${r}`);f.BX=count('퇴근 미등록',`$F${r}`);
  f.BY=`BV${r}+BW${r}+BX${r}`;
  f.BZ=`IF(BY${r}>0,"확인 대상","-")`;
  const month1=`DATE(${+m.slice(0,4)},${+m.slice(5)},1)`;
  f.CA=`IF(AND(H${r}<>"",IFERROR(DATEVALUE(H${r}),${month1})>${month1}),"중도입사 · 확인",IF(COUNTBLANK(M${r}:${col(dailyStart+dates.length-1)}${r})>0,"계획 미기입 · 확인",IF(BH${r}=6,"정상",IF(BH${r}<6,"정기휴무 부족","정기휴무 초과"))))`;
  const initial={BC:x.sub,BF:x.sub,BH:x.rest,BK:0,BL:x.half,BM:x.annual,BO:0,BP:0,BQ:x.rest+x.sub+x.half+x.annual+x.other,BV:x.late,BW:x.missingIn,BX:x.missingOut,BY:x.late+x.missingIn+x.missingOut,BZ:x.late+x.missingIn+x.missingOut>0?'확인 대상':'-',CA:x.restStatus};
  for(const [k,form] of Object.entries(f))fmt.push([`${k}${r}`,form,initial[k]??0,['BZ','CA'].includes(k)]);
 });
 const ws=XLSX.utils.aoa_to_sheet(grid);ws['!merges']=[{s:{r:3,c:1},e:{r:3,c:10}},{s:{r:4,c:1},e:{r:4,c:10}}];
 ws['!rows']=Array.from({length:8+summary.length},(_,i)=>({hpt:i===3?34:i===6||i===7?31:23}));
 ws['!cols']=Array.from({length:79},(_,i)=>({wch:i===0?3:i===1?14:i===4?20:i===5?15:i===6?15:i>=12&&i<=42?12:i===72?38:13}));
 for(let r=7;r<=8;r++)for(let c=1;c<79;c++){let addr=col(c)+(r+1);ws[addr]=ws[addr]||{t:'s',v:''};ws[addr].s=styles.head;}
 for(let c=1;c<79;c++){let a=col(c)+'4';ws[a]=ws[a]||{t:'s',v:''};ws[a].s=styles.title;}
 for(let i=0;i<summary.length;i++)for(let j=1;j<79;j++){let address=col(j)+(i+9),cell=ws[address]||{t:'s',v:''};cell.s=styles.data;ws[address]=cell;}
 for(const [addr,form,cache,text] of fmt)formula(ws,addr,form,cache,text);
 ws['!freeze']={xSplit:7,ySplit:8};ws['!autofilter']={ref:`B8:CA${Math.max(9,8+summary.length)}`};
 XLSX.utils.book_append_sheet(wb,ws,'CE');return ws;
}
function buildCEAlignedLeave(wb,d){
 const summary=d.summaries.slice().sort((a,b)=>a.person.store.localeCompare(b.person.store,'ko')||a.person.name.localeCompare(b.person.name,'ko'));
 const rows=Array.from({length:summary.length+1},()=>Array(23).fill(''));
 rows[0][0]='CE는 연차신청현황 미수집 — 아래 수량은 근무계획표 기준이며 승인 신청 내역이 아닙니다.';
 const headers={B:'ERP전송여부',C:'이름',D:'사번',E:'상태',F:'신청일',G:'휴가기간(시작)',H:'휴가기간(종료)',I:'사용갯수',J:'휴가구분',K:'행선지',L:'비상연락처',M:'비고',S:'사번',T:'이름',U:'반차(계획)',V:'연차(계획)',W:'대체휴무(계획)'};
 for(const [k,v] of Object.entries(headers))rows[0][columnIndex(k)]=v;
 summary.forEach((s,i)=>{rows[i+1][18]=s.person.id;rows[i+1][19]=s.person.name;rows[i+1][20]=s.half;rows[i+1][21]=s.annual;rows[i+1][22]=s.sub;});
 const ws=XLSX.utils.aoa_to_sheet(rows);ws['!cols']=Array.from({length:23},(_,i)=>({wch:i===0?13:i===12?36:i===10?18:i===11?19:15}));
 for(let c=1;c<13;c++){let a=col(c)+'1';ws[a]=ws[a]||{t:'s',v:''};ws[a].s=styles.head;}
 for(let c=18;c<23;c++){let a=col(c)+'1';ws[a]=ws[a]||{t:'s',v:''};ws[a].s=styles.head;}
 ws['!freeze']={xSplit:2,ySplit:1};
 ws['!autofilter']={ref:`S1:W${Math.max(2,summary.length+1)}`};
 XLSX.utils.book_append_sheet(wb,ws,'연차RAW');
}
function makeWorkbook(){
 const d=last.data,m=d.month,wb=XLSX.utils.book_new();
 const summary=d.summaries.slice().sort((a,b)=>a.person.store.localeCompare(b.person.store,'ko')||a.person.name.localeCompare(b.person.name,'ko'));
 const events=[...d.late,...d.missingIn,...d.missingOut].sort((a,b)=>a.date.localeCompare(b.date)||a.name.localeCompare(b.name,'ko')||a.type.localeCompare(b.type,'ko'));
 const eventRows=events.map(x=>[x.type,x.date,x.id,x.name,x.store,x.plan,CE.formatClock(x.basis),CE.formatClock(x.cin),CE.formatClock(x.cout),x.type==='지각'?(x.delta+'분'):'미등록 확인']);
 addSheet(wb,'근태 확인',['구분','발생일','사번','이름','점포','근무계획','예정 출근','실제 출근','실제 퇴근','확인 내용'],eventRows,[19,14,16,14,19,17,14,14,14,26],'CE 근태는 사실 확인용입니다. 지각·출퇴근 미등록을 점수로 감점하거나 경고장으로 연결하지 않습니다.');
 const lastRow=Math.max(6,5+events.length),count=(type,addr)=>`COUNTIFS('근태 확인'!$A$6:$A$${lastRow},"${type}",'근태 확인'!$C$6:$C$${lastRow},${addr})`;
 buildCEAlignedMain(wb,d,summary,null,count);
 buildCEAlignedLeave(wb,d);
 const dates=d.dates,planRows=d.people.map(p=>[p.store,p.id,'',p.name,p.status||'','','','CE',...dates.map(x=>p.days[x]||'')]);
 addSheet(wb,'근무계획표',['매장명','사번','고객사ID','이름','재직상태','직위','직책','직무',...dates.map(x=>`${+x.slice(8)}일`)],planRows,[20,15,16,14,14,12,12,12,...dates.map(()=>13)],'CE 근무계획만 표시합니다. 월 6회 정기휴무와 연차·대체휴일을 구분합니다.');
 addSheet(wb,'검증 필요',['유형','일자','사번','이름','내용'],d.issues.map(x=>[x.kind,x.date,x.id,x.name,x.detail]),[25,15,16,14,95],'근무조·근태 원본·휴무 차이를 확인하는 참고 자료입니다. 감점과 경고장은 없습니다.');
 addSheet(wb,'이용 안내',['항목','내용'],[
  ['대상','CE 상담사 전용 월간 마감, 정기휴무 월 6회'],
  ['업로드 파일','매장근무계획관리, 근태관리, 인력 및 점포별 근무시간 — 총 3개'],
  ['누적 관리','없음. 해당 월에만 분석하며 이전달 데이터를 불러오지 않습니다.'],
  ['감점·경고장','CE는 적용하지 않습니다. 근태 확인은 정보 제공용입니다.'],
  ['정기휴무','정기휴무만 6회 기준. 연차·대체휴일·반차는 별도 집계합니다.'],
  ['중도입사','정기휴무 6회 기준의 비례산정이 미확정이므로 확인 필요로 표시합니다.'],
  ['교육·파견','교육은 지각 검사에서 제외합니다. 다른 점포 출근만으로 오류 처리하지 않습니다.'],
  ['연차RAW','기존 MX 파일의 3개 주요 탭 배치를 위한 호환 탭. 신청현황은 받지 않으므로 B:M 신청정보는 비우고, S:W는 근무계획 기준 수량입니다.'],
  ['소명','감점이 없으므로 소명 감점 제외·경고장 시트는 생성하지 않습니다.'],
  ['개인정보','업로드 파일은 브라우저에서 처리하며 서버에 자동 저장하지 않습니다.']
 ],[26,108],'CE 마감용 · 신청 연차RAW 미수집 · 근태는 확인용으로만 기록');
 wb.SheetNames=['CE','연차RAW','근무계획표','근태 확인','검증 필요','이용 안내'];
 wb.Workbook=wb.Workbook||{};wb.Workbook.CalcPr={calcMode:'auto',fullCalcOnLoad:true,forceFullCalc:true};
 wb.Props={Title:`ZENIEL CE 근태 마감 ${m}`,Author:'ZENIEL CE Attendance',Subject:'CE 월 6회 휴무·감점 없는 단월 근태 마감'};
 return wb;
}
function downloadClick(){try{if(!last)throw Error('먼저 월별 파일 분석을 실행해 주세요.');if(typeof XLSX==='undefined')throw Error('엑셀 생성 라이브러리를 불러오지 못했습니다.');status('CE 마감 엑셀을 생성 중입니다…');let wb=makeWorkbook(),file=`ZENIEL_CE_근태마감_${last.data.month.replace('-','')}.xlsx`;XLSX.writeFile(wb,file,{bookType:'xlsx',compression:true});status(`${file} 다운로드 완료 · 다음달에는 새로운 파일로 분석하면 됩니다.`);}catch(e){console.error(e);status(e.message||String(e),true);}}
$('month').addEventListener('change',()=>{syncCutoff();last=null;$('downloadBtn').disabled=true;});$('analyzeBtn').addEventListener('click',analyzeClick);$('downloadBtn').addEventListener('click',downloadClick);setupMonth();
})();
