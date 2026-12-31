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
 const [p,a,l,b]=await Promise.all([workbookOf('plan',true),workbookOf('attendance',true),workbookOf('leave',false),workbookOf('base',false)]);
 let roster=b?CE.parseRoster(rowsAt(b,'인력DB')):[],hours=b?CE.parseHours(rowsAt(b,'영업시간DB')):{};
 if(roster.length===0&&!$('ceOnly').checked)throw Error('CE 인력DB가 없으면 CE 전용 근무계획임을 확인해야 합니다.');
 const plan=CE.parsePlan(firstRows(p),m,roster);
 const attendance=CE.parseAttendance(firstRows(a));let leaves=l?CE.parseLeave(firstRows(l)):[];
 let issues=plan.issues.slice();if(!b)issues.push({kind:'기준DB 미제공',date:m,id:'',name:'',detail:'점포별 근무조 기준시간 없음. 지각 점수 미산정, CE 인원 구분은 계획 기준'});
 if(!l)issues.push({kind:'연차원본 미제공',date:m,id:'',name:'',detail:'연차신청 대조 생략 · 원본 자료 없음'});
 const data=CE.analyze({people:plan.people,attendance,leaves,hours,month:m,cutoff:$('cutoff').value,modified:$('useModified').checked,initialIssues:issues});last={data,plan,attendance,roster,hasHours:!!b,hasLeave:!!l};
 const counts={people:data.people.length,late:data.late.length,missing:data.missingIn.length+data.missingOut.length,issues:data.issues.length};for(let [k,v] of Object.entries(counts))$(k+'Stat').textContent=String(v);
 $('resultWrap').hidden=false;$('downloadBtn').disabled=false;showSummary(data);status(`분석 완료 · ${m} CE ${data.people.length}명 / 휴무 기준 월 6회 · 엑셀 다운로드 가능`);
 }catch(e){last=null;$('downloadBtn').disabled=true;status(e.message||String(e),true);console.error(e);}finally{$('analyzeBtn').disabled=false;}}
function showSummary(d){let rows=d.summaries.slice().sort((a,b)=>a.person.store.localeCompare(b.person.store,'ko')||a.person.name.localeCompare(b.person.name,'ko'));
 $('peopleBody').innerHTML=rows.map(r=>`<tr><td>${escape(r.person.store)}</td><td>${escape(r.person.name)}</td><td>${r.rest}</td><td>${r.sub}</td><td>${r.annual}</td><td>${r.late}</td><td>${r.penalty}</td><td><span class="tag ${r.restStatus==='정상'?'good':/확인/.test(r.restStatus)?'pending':'bad'}">${escape(r.restStatus)}</span></td></tr>`).join('');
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
 const labels={'AR':'출근수정','AS':'휴무수정','AT':'대체휴무수정','AU':'문화행사 수정','AV':'반차수정','AW':'연차수정','AX':'병가수정','AY':'무급휴무 수정','AZ':'교육수정','BA':'경조수정','BB':'예비군','BC':'대체휴무','BD':'근무자입력','BE':`${+m.slice(5)}월 기준 대체휴무`,'BF':`${+m.slice(5)}월 사용 대체휴무`,'BG':'미사용 대체휴무','BH':'휴무','BI':'대체휴무(0.5)','BJ':'출근 수정','BK':'교육','BL':'반차','BM':'연차','BN':'공가','BO':'무급휴무','BP':'경조사','BQ':'총일수','BR':'연차신청(제모스)','BS':'출근증빙','BT':'수정완료','BU':'비고','BV':'지각건수','BW':'출근 미등록','BX':'퇴근 미등록','BY':'총감점','BZ':'경고장','CA':'휴무판정'};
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
  f.BY=`SUMIF(${reviewRef('C')},$F${r},${reviewRef('K')})`;
  f.BZ=`IF(BY${r}<=-5,"경고장 검토","-")`;
  const month1=`DATE(${+m.slice(0,4)},${+m.slice(5)},1)`;
  f.CA=`IF(AND(H${r}<>"",IFERROR(DATEVALUE(H${r}),${month1})>${month1}),"중도입사 · 확인",IF(COUNTBLANK(M${r}:${col(dailyStart+dates.length-1)}${r})>0,"계획 미기입 · 확인",IF(BH${r}=6,"정상",IF(BH${r}<6,"정기휴무 부족","정기휴무 초과"))))`;
  const initial={BC:x.sub,BF:x.sub,BH:x.rest,BK:0,BL:x.half,BM:x.annual,BO:0,BP:0,BQ:x.rest+x.sub+x.half+x.annual+x.other,BV:x.late,BW:x.missingIn,BX:x.missingOut,BY:x.penalty,BZ:x.penalty<=-5?'경고장 검토':'-',CA:x.restStatus};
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
 const people=d.summaries.map(x=>x.person);
 const rows=Array.from({length:Math.max(d.leaves.length,people.length)+1},()=>Array(23).fill(''));
 rows[0][1]='ERP전송여부';rows[0][2]='이름';rows[0][3]='사번';rows[0][4]='상태';rows[0][5]='신청일';rows[0][6]='휴가기간(시작)';rows[0][7]='휴가기간(종료)';rows[0][8]='사용갯수';rows[0][9]='휴가구분';rows[0][10]='행선지';rows[0][11]='비상연락처';rows[0][12]='비고';
 for(const [k,v] of [['S','사번'],['T','이름'],['U','반차'],['V','연차'],['W','대체휴무']])rows[0][columnIndex(k)]=v;
 for(let i=0;i<d.leaves.length;i++){let x=d.leaves[i];[x.erp,x.name,x.id,x.status,x.request,x.start,x.end,x.qty,x.kind,x.where,x.contact,x.memo].forEach((v,j)=>rows[i+1][j+1]=v??'');}
 const ws=XLSX.utils.aoa_to_sheet(rows);ws['!cols']=Array.from({length:23},(_,i)=>({wch:i===0?3:i===12?36:i===10?18:i===11?19:15}));
 for(let c=1;c<13;c++){let addr=col(c)+'1';ws[addr].s=styles.head;}
 for(let c=18;c<23;c++){let addr=col(c)+'1';ws[addr].s=styles.head;}
 for(let i=0;i<people.length;i++){let r=i+2,p=people[i];ws[`S${r}`]={t:'s',v:p.id};ws[`T${r}`]={t:'s',v:p.name};
  for(const [c,pattern] of [['U','*반차*'],['V','*연차*'],['W','*대체휴무*']])formula(ws,`${c}${r}`,`COUNTIFS($D$2:$D$${Math.max(2,d.leaves.length+1)},S${r},$J$2:$J$${Math.max(2,d.leaves.length+1)},"${pattern}")`,0);
 }
 ws['!freeze']={xSplit:2,ySplit:1};ws['!autofilter']={ref:`B1:M${Math.max(2,d.leaves.length+1)}`};XLSX.utils.book_append_sheet(wb,ws,'연차RAW');
}
function makeWorkbook(){let d=last.data,m=d.month,wb=XLSX.utils.book_new();const scored=[...d.late,...d.missingIn,...d.missingOut].sort((a,b)=>a.date.localeCompare(b.date)||a.name.localeCompare(b.name,'ko')||a.type.localeCompare(b.type,'ko'));
 const max=Math.max(6,5+scored.length),R=c=>`'소명 및 판정'!$${c}$6:$${c}$${max}`,count=(type,addr)=>`COUNTIFS(${R('A')},"${type}",${R('C')},${addr},${R('H')},"<>제외")`;
 const rs=scored.map(x=>[x.type,x.date,x.id,x.name,x.store,`${x.plan} / ${CE.formatClock(x.basis)} → ${CE.formatClock(x.cin)}`,x.key,'','자동판정',x.base,x.base,'확인자(H열)에 제외 입력 시 즉시 전체 재계산','']);
 const review=addSheet(wb,'소명 및 판정',['구분','발생일','사번','이름','점포','계획/실제','고유키','확인자','반영상태','기본감점','최종감점','입력 안내','소명사유'],rs,[18,14,15,14,19,35,40,16,19,13,14,38,40],'확인자 H열에 "제외" 입력 → 해당 건 감점 0점 + 동일인 월 전체 지각 건수 재산정. M열에 소명 사유를 입력하세요.');
 review['!cols'][6].hidden=true;for(let i=0;i<rs.length;i++){let row=i+6,x=scored[i],effectiveLate=count('지각',`C${row}`),effectiveOut=count('퇴근 미등록',`C${row}`);
 formula(review,`I${row}`,`IF(H${row}="제외","감점 제외",IF(H${row}="무단결근 확정","무단결근 확정","자동판정"))`,'자동판정',true);
 formula(review,`K${row}`,`IF(H${row}="제외",0,IF(A${row}="퇴근 미등록",IF(${effectiveOut}>=3,-1,0),IF(A${row}="지각",IF(AND(J${row}=-1,${effectiveLate}<3),0,J${row}),IF(AND(A${row}="출근 미등록",H${row}="무단결근 확정"),-20,J${row}))))`,x.base);
 colored(review,`H${row}`,C.cream);
 }
 // All formulas reference the appeal sheet; its column H is the only edit needed.
 const dates=d.dates,head=['점포','사번','성명','입사일','매니저',...dates.map(x=>`${+x.slice(5,7)}/${+x.slice(8)}`),'정기휴무','기준차이','대체휴일','연차','반차','기타휴가','근무일','지각건수','출근누락','퇴근누락','총감점','경고장','휴무판정','관리비고'];
 const summary=d.summaries.slice().sort((a,b)=>a.person.store.localeCompare(b.person.store,'ko')||a.person.name.localeCompare(b.person.name,'ko'));
 const rows=summary.map(s=>{let p=s.person;return[p.store,p.id,p.name,p.hire,p.manager,...dates.map(date=>s.dayValues[date]),s.rest,s.rest-6,s.sub,s.annual,s.half,s.other,s.work,s.late,s.missingIn,s.missingOut,s.penalty,s.penalty<=-5?'경고장 검토':'-',s.restStatus,''];});
 let widths=[20,15,13,15,13,...dates.map(()=>12),13,12,13,12,12,13,12,12,12,12,12,18,25,30];
 const main=addSheet(wb,'__CE_임시',head,rows,widths,'월 6회 정기휴무');const daysStart=5,daysEnd=5+dates.length-1,dateA=col(daysStart),dateZ=col(daysEnd);
 const offCol=col(daysEnd+1),diffCol=col(daysEnd+2),subCol=col(daysEnd+3),annualCol=col(daysEnd+4),halfCol=col(daysEnd+5),lateCol=col(daysEnd+8),miCol=col(daysEnd+9),moCol=col(daysEnd+10),scoreCol=col(daysEnd+11),warnCol=col(daysEnd+12),statusCol=col(daysEnd+13);
 for(let i=0;i<rows.length;i++){let rr=6+i,s=summary[i],dateRange=`${dateA}${rr}:${dateZ}${rr}`;
 formula(main,`${offCol}${rr}`,`COUNTIF(${dateRange},"휴무*")+COUNTIF(${dateRange},"정기휴무*")`,s.rest);
 formula(main,`${diffCol}${rr}`,`${offCol}${rr}-6`,s.rest-6);
 formula(main,`${subCol}${rr}`,`COUNTIF(${dateRange},"*대체휴무*")+COUNTIF(${dateRange},"*대체휴일*")`,s.sub);
 formula(main,`${annualCol}${rr}`,`COUNTIF(${dateRange},"*연차*")`,s.annual);
 formula(main,`${halfCol}${rr}`,`COUNTIF(${dateRange},"*반차*")*0.5`,s.half);
 formula(main,`${lateCol}${rr}`,count('지각',`$B${rr}`),s.late);
 formula(main,`${miCol}${rr}`,count('출근 미등록',`$B${rr}`),s.missingIn);
 formula(main,`${moCol}${rr}`,count('퇴근 미등록',`$B${rr}`),s.missingOut);
 formula(main,`${scoreCol}${rr}`,`SUMIF(${R('C')},$B${rr},${R('K')})`,s.penalty);
 formula(main,`${warnCol}${rr}`,`IF(${scoreCol}${rr}<=-5,"경고장 검토","-")`,s.penalty<=-5?'경고장 검토':'-',true);
 let first=+m.slice(0,4),second=+m.slice(5),month1=`DATE(${first},${second},1)`,status=`IF(AND($D${rr}<>"",IFERROR(DATEVALUE($D${rr}),${month1})>${month1}),"중도입사 · 확인",IF(COUNTBLANK(${dateRange})>0,"계획 미기입 · 확인",IF(${offCol}${rr}=6,"정상",IF(${offCol}${rr}<6,"정기휴무 부족","정기휴무 초과"))))`;
 formula(main,`${statusCol}${rr}`,status,s.restStatus,true);
 for(let j=0;j<dates.length;j++){let date=dates[j],plan=s.person.days[date]||'',v=s.dayValues[date],rgb=CE.kind(plan)==='정기휴무'?'E5F4ED':CE.kind(plan)==='대체휴일'?'DCEAFE':CE.kind(plan)==='연차'?'FFF4D8':v==='출근 미등록'?'FCE5E5':null;if(rgb)colored(main,`${col(daysStart+j)}${rr}`,rgb);}
 }
 // Mirror the original three operational tabs (CE / leave raw / staffing plan)
 const leaveRows=d.leaves.map(x=>[x.erp,x.name,x.id,x.status,x.request,x.start,x.end,x.qty,x.kind,x.where,x.contact,x.memo]);
 buildCEAlignedLeave(wb,d);
 let planRows=d.people.map(p=>[p.store,p.id,'',p.name,p.status||'','', '', 'CE',...dates.map(x=>p.days[x]||'')]);
 addSheet(wb,'근무계획표',['매장명','사번','고객사ID','이름','재직상태','직위','직책','직무',...dates.map(x=>`${+x.slice(8)}일`)],planRows,[20,15,16,14,14,12,12,12,...dates.map(()=>13)],'입력 CE 근무계획만 표시. 정기휴무/대체휴일/연차 분류와 근무조를 원본에서 보존합니다.');
 const issueRows=d.issues.map(x=>[x.kind,x.date,x.id,x.name,x.detail]);addSheet(wb,'검증 필요',['유형','일자','사번','이름','내용'],issueRows,[25,15,16,14,95],'원본이 불명확할 때는 임의로 수정·감점하지 않고 확인 대상으로 기록합니다.');
 addSheet(wb,'이용 안내',['항목','내용'],[
 ['운영 기준','CE 상담사 · 월 6회 정기휴무. MX 주 2회 기준 적용하지 않음.'],['누적 이력','없음. 매월 원본을 새로 올려 해당 월 보고서만 생성합니다.'],['근무계획','매장근무계획관리 또는 웍스스케줄 형식을 읽습니다. CE 인력DB 업로드 시 CE 직원만 필터링합니다.'],['점포 기준','근무계획의 매장명/인력DB 기준. 다른 매장 출근 기록은 순환근무일 수 있어 오류로 보지 않습니다.'],['정기휴무','휴무/휴무(DIDA) 등을 월 6회로 검사. 대체휴일·연차·반차는 포함하지 않음.'],['중도입사','입사월 정기휴무 6회 일괄 부족 판정 대신 확인 필요. 비례산정 기준 미확정.'],['지각','기준시간에 딱 맞게 찍어도 지각. 월 전체 1~2회라면 10분 이내 지각 감점 0. 3회부터 10분 이내 건당 -1, 11~59분 -2, 60분 이상 -3.'],['퇴근미등록','월 1~2회 0점. 월 3회면 총 -3점, 4회면 총 -4점, 이후 누락 횟수만큼 감점.'],['소명 인정','소명 및 판정 H열 확인자에 제외 입력. 엑셀 자동 계산으로 근태현황 점수 및 경고장 판정 갱신.'],['무단결근','출근미등록은 자동으로 무단결근 처리하지 않음. 승인된 확인자가 해당 행 H열에 무단결근 확정 기입하면 -20점.'],['교육','교육·연수 계획은 지각 검사 제외. 근무조가 없으면 지각 감점 추정 금지.'],['연차 신청','연차RAW의 원본 상태/수량 유지. 신청원본 없는 경우에는 없는 것으로 임의 처리하지 않음.'],['개인정보','원본 파일과 생성 보고서는 브라우저 메모리에서만 처리. 서버·GitHub 자동 업로드 없음.'],['데이터 확인','최종 마감 전 근태 중복, 근무조, 직원 매칭, 휴가 내역의 검증 필요 항목 확인.']
 ],[25,105],'CE 월간 단일 마감용 · 6개 탭 중 CE 출퇴근현황/연차RAW/근무계획표가 주요 결과입니다.');
 buildCEAlignedMain(wb,d,summary,R,count);delete wb.Sheets['__CE_임시'];wb.SheetNames=['CE','연차RAW','근무계획표','소명 및 판정','검증 필요','이용 안내'];wb.Workbook=wb.Workbook||{};wb.Workbook.CalcPr={calcMode:'auto',fullCalcOnLoad:true,forceFullCalc:true};wb.Props={Title:`ZENIEL CE 근태 마감 ${m}`,Author:'ZENIEL CE Attendance',Subject:'CE 월 6회 휴무·근태 단월 마감'};return wb;
}
function downloadClick(){try{if(!last)throw Error('먼저 월별 파일 분석을 실행해 주세요.');if(typeof XLSX==='undefined')throw Error('엑셀 생성 라이브러리를 불러오지 못했습니다.');status('CE 마감 엑셀을 생성 중입니다…');let wb=makeWorkbook(),file=`ZENIEL_CE_근태마감_${last.data.month.replace('-','')}.xlsx`;XLSX.writeFile(wb,file,{bookType:'xlsx',compression:true});status(`${file} 다운로드 완료 · 다음달에는 새로운 파일로 분석하면 됩니다.`);}catch(e){console.error(e);status(e.message||String(e),true);}}
$('month').addEventListener('change',()=>{syncCutoff();last=null;$('downloadBtn').disabled=true;});$('analyzeBtn').addEventListener('click',analyzeClick);$('downloadBtn').addEventListener('click',downloadClick);setupMonth();
})();
