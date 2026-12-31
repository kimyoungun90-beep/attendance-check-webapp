/* ZENIEL CE monthly workbook generator - standalone business rules. No persistence. */
(function(root,factory){const api=factory();if(typeof module==='object'&&module.exports)module.exports=api;root.CECore=api;})(typeof globalThis!=='undefined'?globalThis:this,function(){
'use strict';
const t=v=>String(v??'').trim();
const iso=(y,m,d)=>`${String(y).padStart(4,'0')}-${String(m).padStart(2,'0')}-${String(d).padStart(2,'0')}`;
const monthDays=m=>new Date(Number(m.slice(0,4)),Number(m.slice(5,7)),0).getDate();
const serialDate=n=>{let v=new Date(Date.UTC(1899,11,30)+Math.floor(n)*86400000);return iso(v.getUTCFullYear(),v.getUTCMonth()+1,v.getUTCDate());};
function dateOf(x){if(x==null||x==='')return '';if(x instanceof Date)return iso(x.getFullYear(),x.getMonth()+1,x.getDate());if(typeof x==='number'&&Number.isInteger(x)&&x>=19000101&&x<=21001231){let y=String(x);return `${y.slice(0,4)}-${y.slice(4,6)}-${y.slice(6)}`;}if(typeof x==='number'&&x>20000&&x<90000)return serialDate(x);let s=t(x);if(/^\d{8}$/.test(s))return `${s.slice(0,4)}-${s.slice(4,6)}-${s.slice(6)}`;let a=s.match(/^(\d{4})[\-./](\d{1,2})[\-./](\d{1,2})/);if(a)return iso(+a[1],+a[2],+a[3]);return '';}
function dayFromHeader(v,month){let s=t(v);let d=s.match(/^(\d{1,2})일$/);if(d)return +d[1];let date=dateOf(v);if(date)return date.slice(0,7)===month?Number(date.slice(8)):0;let dm=s.match(/^(\d{1,2})\/(\d{1,2})(?:\s|$)/);if(dm&&+dm[1]===+month.slice(5))return +dm[2];return 0;}
const normalizeStore=v=>t(v).replace(/코스트코/g,'').replace(/\s+/g,'').replace(/매장$/,'').replace(/점$/,'');
function clock(v){if(v==null||v==='')return null;if(v instanceof Date)return v.getHours()*60+v.getMinutes();if(typeof v==='number'&&v>=0&&v<1)return Math.round(v*1440)%1440;let s=t(v),r=s.match(/(?:^|\s)(\d{1,2}):(\d{2})(?::\d{2})?(?:$|\s)/);if(!r)r=s.match(/(\d{1,2}):(\d{2})(?::\d{2})?/);if(r&&+r[1]<24&&+r[2]<60)return +r[1]*60+ +r[2];return null;}
const formatClock=v=>v==null?'':`${String(Math.floor(v/60)).padStart(2,'0')}:${String(v%60).padStart(2,'0')}`;
function kind(v){let s=t(v).replace(/\s/g,'');if(!s)return '미기입';if(/무급휴무/.test(s))return '무급휴무';if(/대체휴일|대체휴무|대휴/.test(s))return '대체휴일';if(/보상휴가/.test(s))return '보상휴가';if(/연차/.test(s))return '연차';if(/반차/.test(s))return '반차';if(/교육|연수/.test(s))return '교육';if(/^휴무|^정기휴무|^주휴/.test(s))return '정기휴무';if(/경조|병가|공가|예비군|휴가/.test(s))return '기타휴가';if(/근무|^[ABCＡＢＣ]조$|순환|파견|지원/.test(s))return '근무';return '기타';}
function shiftOf(x){let v=t(x),m=v.match(/근무\s*([ABCＡＢＣ])/i)||v.match(/^\s*([ABCＡＢＣ])\s*조/);return m?({'Ａ':'A','Ｂ':'B','Ｃ':'C'}[m[1]]||m[1].toUpperCase()):'';}
function parseRoster(rows){const out=[];for(let i=1;i<rows.length;i++){let r=rows[i]||[],g=t(r[0]).toUpperCase();if(g!=='CE')continue;let id=t(r[5]),name=t(r[6]);if(!name)continue;out.push({id,name,store:t(r[4]),manager:t(r[1]),region:t(r[2]),hire:dateOf(r[7]),groupHire:dateOf(r[8])});}return out;}
function parseHours(rows){let out={};for(let i=1;i<rows.length;i++){let r=rows[i]||[],store=normalizeStore(r[0]);if(!store)continue;out[store]={A:clock(r[3]),B:clock(r[4]),C:clock(r[5])};}return out;}
function parsePlan(rows,month,roster=[]){let headerIndex=-1,colDates=[],type='';const max=monthDays(month);
 for(let i=0;i<Math.min(rows.length,8);i++){let row=rows[i]||[],cols=[];row.forEach((v,c)=>{let d=dayFromHeader(v,month);if(d>=1&&d<=max&&c>=4)cols.push([c,d]);});if(cols.length>=Math.min(max,7)){headerIndex=i;colDates=cols;type=(t(row[1]).includes('사번')&&t(row[3]).includes('이름'))?'standard':(t(row[3]).includes('성명')?'works':'unknown');break;}}
 if(headerIndex<0||type==='unknown')throw Error('근무계획표 날짜 헤더를 찾지 못했습니다. 매장근무계획관리 또는 웍스스케줄 형식인지 확인해 주세요.');
 let ids=new Map(roster.filter(p=>p.id).map(p=>[p.id,p])),names=new Map();for(let p of roster){if(!names.has(p.name))names.set(p.name,[]);names.get(p.name).push(p);}
 let people=[],issues=[];for(let ri=headerIndex+1;ri<rows.length;ri++){let r=rows[ri]||[];let name=t(r[3]);if(!name||name==='필터용')continue;let id=type==='standard'?t(r[1]):'',store=type==='standard'?t(r[0]):t(r[1]);let match=ids.get(id);if(!match){let candidates=names.get(name)||[];if(candidates.length===1)match=candidates[0];}
 if(roster.length){if(!match){issues.push({kind:'CE 명부 미일치',date:'',id,name,detail:`계획 원본 ${ri+1}행 · CE 직원으로 확인되지 않아 제외`});continue;}if(id&&match.id!==id)issues.push({kind:'사번 불일치',date:'',id,name,detail:`계획 ${id} / 인력DB ${match.id} · 이름만 연결하지 않고 검토`});if(id&&match.id!==id)continue;}
 if(type==='works'&&/curator|lead|mx/i.test(t(r[2]))&&roster.length===0){issues.push({kind:'MX 가능성',date:'',id,name,detail:`근무처 분류 ${t(r[2])} · CE명부 없이 CE 판정 금지`});continue;}
 if(type==='standard'&&r[4]&&/퇴사/.test(t(r[4]))){/* keep historical daily plan */}
 let days={};for(let [col,d] of colDates)days[iso(+month.slice(0,4),+month.slice(5),d)]=t(r[col]);
 let person={id:match?.id||id||name,name,store:store||match?.store||'',manager:match?.manager||'',region:match?.region||'',hire:match?.hire||'',days,sourceRow:ri+1,status:type==='standard'?t(r[4]):''};if(!person.store&&match?.store)person.store=match.store;people.push(person);}
 if(!people.length)throw Error(roster.length?'근무계획과 CE 인력DB에서 일치한 직원이 없습니다. CE 근무계획 파일을 확인해 주세요.':'근무계획에서 직원·날짜 데이터를 찾지 못했습니다.');
 let seen=new Set();people=people.filter(p=>{let key=p.id;if(seen.has(key)){issues.push({kind:'중복 직원',date:'',id:p.id,name:p.name,detail:'계획표에 같은 사번이 복수 행 존재 · 첫 행만 반영'});return false;}seen.add(key);return true;});return{people,issues,planType:type};}
function parseAttendance(rows){let a=[];for(let i=1;i<rows.length;i++){let r=rows[i]||[],date=dateOf(r[1]),name=t(r[0]);if(!date||!name)continue;a.push({id:t(r[3]),name,date,checkin:clock(r[2]),checkout:clock(r[4]),editin:clock(r[5]),editout:clock(r[6]),inStore:t(r[7]),row:i+1});}return a;}
function parseLeave(rows){let a=[];for(let i=1;i<rows.length;i++){let r=rows[i]||[],name=t(r[2]),start=dateOf(r[6]);if(!name||!start)continue;a.push({id:t(r[3]),name,start,end:dateOf(r[7])||start,qty:Number(r[8])||0,kind:t(r[9]),status:t(r[4]),erp:t(r[1]),request:dateOf(r[5]),where:t(r[10]),contact:t(r[11]),memo:t(r[12]),row:i+1});}return a;}
function analyze({people,attendance=[],leaves=[],hours={},month,cutoff,modified=true,initialIssues=[]}){
 const max=monthDays(month),end=iso(+month.slice(0,4),+month.slice(5),max),limit=cutoff&&cutoff<end?cutoff:end;
 let issues=initialIssues.slice(),byId=new Map(people.map(p=>[p.id,p])),byName=new Map();people.forEach(p=>{let x=byName.get(p.name)||[];x.push(p);byName.set(p.name,x)});
 let att=new Map();for(const r of attendance){if(r.date.slice(0,7)!==month)continue;let p=byId.get(r.id);if(!p){let opts=byName.get(r.name)||[];if(!r.id&&opts.length===1)p=opts[0];}
  if(!p){issues.push({kind:'근태 직원 미일치',date:r.date,id:r.id,name:r.name,detail:`근태 원본 ${r.row}행 · CE 계획과 사번/이름 불일치`});continue;}if(p.name!==r.name){issues.push({kind:'사번·이름 충돌',date:r.date,id:r.id,name:r.name,detail:`계획 ${p.name}, 근태 ${r.name}`});continue;}
  let k=p.id+'|'+r.date;if(!att.has(k))att.set(k,[]);att.get(k).push(r);}
 let late=[],missingIn=[],missingOut=[],daily=[],summaries=[];
 for(const p of people){let sums={person:p,rest:0,sub:0,annual:0,half:0,other:0,education:0,work:0,late:0,missingIn:0,missingOut:0,penalty:0,dayValues:{},dayStatus:{},restStatus:'',planComplete:true};
  for(let d=1;d<=max;d++){let date=iso(+month.slice(0,4),+month.slice(5),d),value=p.days[date]||'',k=kind(value);if(!value)sums.planComplete=false;
   if(k==='정기휴무')sums.rest++;if(k==='대체휴일')sums.sub++;if(k==='연차')sums.annual+=/반|0\.5/.test(value)?.5:1;if(k==='반차')sums.half+=.5;if(['기타휴가','보상휴가','무급휴무'].includes(k))sums.other++;if(k==='교육')sums.education++;
   let rows=att.get(p.id+'|'+date)||[],ins=rows.map(r=>modified&&r.editin!=null?r.editin:r.checkin).filter(x=>x!=null).sort((a,b)=>a-b),outs=rows.map(r=>modified&&r.editout!=null?r.editout:r.checkout).filter(x=>x!=null).sort((a,b)=>b-a);let tin=ins.length?ins[0]:null,tout=outs.length?outs[0]:null;
   if(rows.length>1)issues.push({kind:'당일 근태 다중 기록',date,id:p.id,name:p.name,detail:`${rows.length}건 · 출근 최저/퇴근 최고시간 적용, 원본 확인 필요`});
   if(k!=='근무'||date>limit){sums.dayValues[date]=value||'';sums.dayStatus[date]=k;continue;}
   sums.work++;let shift=shiftOf(value),basis=hours[normalizeStore(p.store)]?.[shift]??null;
   if(shift&&!hours[normalizeStore(p.store)])issues.push({kind:'점포 시간DB 미일치',date,id:p.id,name:p.name,detail:`${p.store} · ${shift}조 기준시간 없음`});
   if(!shift)issues.push({kind:'근무조 미확정',date,id:p.id,name:p.name,detail:`${value} · 지각 여부는 보류, 출퇴근 누락은 확인`});
   if(tin==null){let x={type:'출근 미등록',date,id:p.id,name:p.name,store:p.store,plan:value,shift,basis,cin:null,cout:tout,delta:null,key:'출근 미등록|'+p.id+'|'+date,base:-3};missingIn.push(x);sums.dayValues[date]='출근 미등록';}
   else {sums.dayValues[date]=formatClock(tin);if(basis!=null&&tin>=basis){let delta=tin-basis;xCheck(delta);let x={type:'지각',date,id:p.id,name:p.name,store:p.store,plan:value,shift,basis,cin:tin,cout:tout,delta,key:'지각|'+p.id+'|'+date,base:delta<=10?-1:delta<60?-2:-3};late.push(x);}if(tout==null)missingOut.push({type:'퇴근 미등록',date,id:p.id,name:p.name,store:p.store,plan:value,shift,basis,cin:tin,cout:null,delta:null,key:'퇴근 미등록|'+p.id+'|'+date,base:0});}
   sums.dayStatus[date]=k;
  }
  if(p.hire&&p.hire.slice(0,7)===month&&p.hire>month+'-01')sums.restStatus='중도입사 · 휴무 확인';
  else if(!sums.planComplete)sums.restStatus='계획 미기입 · 확인';
  else if(sums.rest===6)sums.restStatus='정상';
  else if(sums.rest<6)sums.restStatus=`정기휴무 ${6-sums.rest}회 부족`;
  else sums.restStatus=`정기휴무 ${sums.rest-6}회 초과`;
  if(/부족|초과/.test(sums.restStatus))issues.push({kind:'월 6회 정기휴무',date:month,id:p.id,name:p.name,detail:`정기휴무 ${sums.rest}회 / 기준 6회 · 연차·대체휴일은 별도`});
  summaries.push(sums);
 }
 function xCheck(d){if(d>500)issues.push({kind:'출근시간 이상',date:'',id:'',name:'',detail:`지각 ${d}분 · 근무조 기준/근무기록 검토`});}
 const byPers=new Map(summaries.map(x=>[x.person.id,x]));let per=new Map();for(let x of late){let s=per.get(x.id)||[];s.push(x);per.set(x.id,s);}
 for(let [id,arr] of per){let s=byPers.get(id);s.late=arr.length;for(let x of arr){x.base=x.delta<=10&&arr.length<=2?0:x.delta<=10?-1:x.delta<60?-2:-3;s.penalty+=x.base;}}
 for(let x of missingIn){let s=byPers.get(x.id);s.missingIn++;s.penalty-=3;}
 let exitBy=new Map();for(let x of missingOut){let s=exitBy.get(x.id)||[];s.push(x);exitBy.set(x.id,s);}
 for(let [id,arr] of exitBy){let s=byPers.get(id);s.missingOut=arr.length;if(arr.length>=3){s.penalty-=arr.length;for(let x of arr)x.base=-1;}}
 const leaveMatches=[];for(let a of leaves){if(a.start>month+'-'+String(monthDays(month)).padStart(2,'0')||a.end<month+'-01')continue;let p=byId.get(a.id);if(!p){let opts=byName.get(a.name)||[];if(!a.id&&opts.length===1)p=opts[0];}if(!p){issues.push({kind:'휴가 신청 직원 미일치',date:a.start,id:a.id,name:a.name,detail:`휴가 원본 ${a.row}행`});continue;}if(p.name!==a.name){issues.push({kind:'휴가 사번·이름 충돌',date:a.start,id:a.id,name:a.name,detail:`계획 ${p.name} / 휴가 ${a.name}`});continue;}leaveMatches.push(a);
  if(a.qty===0&&/대체|연차|반차/.test(a.kind))issues.push({kind:'휴가 신청 사용개수 0',date:a.start,id:p.id,name:p.name,detail:`${a.kind} 사용개수 0 · 원본 그대로 유지, 임의 1일 변환 금지`});
 }
 return{month,limit,people,summaries,late,missingIn,missingOut,issues,leaves:leaveMatches,dates:Array.from({length:max},(_,i)=>iso(+month.slice(0,4),+month.slice(5),i+1))};
}
return{t,iso,monthDays,dateOf,dayFromHeader,normalizeStore,clock,formatClock,kind,shiftOf,parseRoster,parseHours,parsePlan,parseAttendance,parseLeave,analyze};
});
