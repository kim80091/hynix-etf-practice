// 엑셀(xls) → data.js 합치기 (PC용). 올리기.bat 이 자동으로 실행합니다.
// 사용: 엑셀넣는곳 폴더에 HTS에서 받은 xls를 넣고 올리기.bat 실행
'use strict';
const fs=require('fs'),path=require('path'),vm=require('vm');
const XLSX=require('xlsx');
const DIR=__dirname,IN=path.join(DIR,'엑셀넣는곳'),DATA=path.join(DIR,'data.js');
const window={};
{ // 기존 data.js 읽기
  if(!fs.existsSync(DATA)){console.log('✖ data.js 가 없어요. 이 폴더에 data.js 가 있어야 합니다.');process.exit(1);}
  vm.runInNewContext(fs.readFileSync(DATA,'utf8'),{window});
  if(!window.HXP_EMBEDDED||!window.HXP_SEC){console.log('✖ data.js 형식이 올바르지 않아요');process.exit(1);}
}
function tickerOf(name){
  const n=String(name).toUpperCase();
  const k=/KODEX|레버리지/.test(n),s=/SOL|인버스/.test(n);
  return k&&!s?'K':s&&!k?'S':null;
}

function parseBook(buf){
  const wb=XLSX.read(buf,{type:'buffer',codepage:949,dense:true});
  const ws=wb.Sheets[wb.SheetNames[0]];
  // 시트 선언 범위가 A1:IV65536(256열)처럼 크게 잡혀 있으면 빈 칸까지 훑느라 매우 느려서, 실제 데이터 범위로 줄임
  const data=Array.isArray(ws)?ws:(ws['!data']||null);
  if(data){
    let maxR=0,maxC=0;
    for(let r=0;r<data.length;r++){const row=data[r];if(row&&row.length){maxR=r+1;if(row.length>maxC)maxC=row.length;}}
    if(!maxR)throw new Error('시트가 비어 있어요');
    ws['!ref']=XLSX.utils.encode_range({s:{r:0,c:0},e:{r:maxR-1,c:Math.max(maxC-1,0)}});
  }
  const all=XLSX.utils.sheet_to_json(ws,{header:1,raw:true,defval:null});
  let ci=-1;const head=all[0]||[];
  for(let j=0;j<head.length;j++)if(String(head[j]==null?'':head[j]).indexOf('금액_1억이상')>=0)ci=j;
  const bars=[];let skipped=0;
  for(const r of all){
    if(!r||r[0]==null)continue;
    const d=String(r[0]).replace(/\//g,'-'),t=String(r[1]);
    if(!/^\d{4}-\d{2}-\d{2}$/.test(d)||!/^\d{2}:\d{2}:\d{2}$/.test(t))continue;
    const o=r[2],h=r[3],l=r[4],c=r[5];
    if(![o,h,l,c].every(x=>typeof x==='number'&&x>0)){skipped++;continue;}
    const a=(ci>=0&&typeof r[ci]==='number'&&isFinite(r[ci]))?Math.round(r[ci]*1e6)/1e6:null;
    bars.push({t:d+'T'+t,o,h,l,c,a});
  }
  return {bars,skipped,nrows:all.length};
}
function describe(name,pr){
  // 순서·종류·잘림 점검
  const b=pr.bars,notes=[];
  // 순서 순환: HTS 파일은 보통 최신→과거(내림차순). 한 방향이 대부분이면 그 반대로 꺾이는 곳이 순환 지점
  let ups=0,downs=0;for(let i=1;i<b.length;i++){if(b[i].t>b[i-1].t)ups++;else if(b[i].t<b[i-1].t)downs++;}
  const up=ups>downs?downs:ups;
  const secLike=b.filter(x=>x.t.slice(17,19)!=='00').length;
  const kind=b.length&&secLike/b.length>0.02?'sec':'min';
  const sorted=b.slice().sort((x,y)=>x.t<y.t?-1:x.t>y.t?1:0);
  let dup=0;const uniq=[];
  for(const x of sorted){if(uniq.length&&uniq[uniq.length-1].t===x.t){uniq[uniq.length-1]=x;dup++;}else uniq.push(x);}
  if(up>0)notes.push('⚠ 시간 순서가 한 번 순환돼 있어요(엑셀 행 한도 초과 흔적) → 순서는 복원했지만 가장 최근 쪽이 잘렸을 수 있어요');
  if(b.length>=60000)notes.push('⚠ 행 수 '+b.length.toLocaleString()+'개: 엑셀 한도(65,536) 근처예요. 시작/끝 날짜가 원하던 기간에 닿았는지 확인하세요');
  if(dup)notes.push('같은 시각 중복 '+dup+'개는 하나로 합쳤어요');
  if(pr.skipped)notes.push('가격이 비정상인 행 '+pr.skipped+'개 제외');
  return {bars:uniq,kind,notes};
}

// ── 합치기 ──
function decodeSec(S){
  const out=[];if(!S||!S.days)return out;
  for(const d of Object.keys(S.days).sort())for(const m of S.days[d]){const hm=m[0];for(const e of m[1]){
    const t=d+'T'+hm+':'+String(e[0]).padStart(2,'0');
    out.push(e.length===2?{t,o:e[1],h:e[1],l:e[1],c:e[1]}:{t,o:e[1],h:e[2],l:e[3],c:e[4]});}}
  return out;
}
function minuteAgg(secArr){
  const g=new Map();
  for(const b of secArr){const m=b.t.slice(0,16);const x=g.get(m);
    if(!x)g.set(m,{o:b.o,h:b.h,l:b.l,c:b.c});else{if(b.h>x.h)x.h=b.h;if(b.l<x.l)x.l=b.l;x.c=b.c;}}
  return g;
}
function mergeTicker(k,minFiles,secFiles,rep){
  const E0=window.HXP_EMBEDDED[k],S0=window.HXP_SEC[k];
  const label=k==='K'?'KODEX':'SOL';
  // 1분봉
  const minMap=new Map(E0.rows.map(r=>[r[0].slice(0,16),r.slice()]));
  let addedMin=0,changedMin=0;
  for(const f of minFiles)for(const b of f.bars){
    const key=b.t.slice(0,16),old=minMap.get(key);
    const row=[key+':00',b.o,b.h,b.l,b.c,b.a!=null?b.a:(old?old[5]:null)];
    if(!old)addedMin++;else if(old[1]!==b.o||old[2]!==b.h||old[3]!==b.l||old[4]!==b.c)changedMin++;
    minMap.set(key,row);
  }
  // 초
  const secMap=new Map(decodeSec(S0).map(b=>[b.t,b]));
  const before=secMap.size;
  const boundary=new Set();
  for(const f of secFiles){
    for(const b of f.bars)secMap.set(b.t,{t:b.t,o:b.o,h:b.h,l:b.l,c:b.c});
    const a=f.bars[0].t,z=f.bars[f.bars.length-1].t;
    boundary.add(a.slice(0,16));if(z.slice(11,16)<'15:30')boundary.add(z.slice(0,16));
  }
  const sec=[...secMap.values()].sort((x,y)=>x.t<y.t?-1:x.t>y.t?1:0);
  const agg=minuteAgg(sec);
  // 1분봉이 아직 없는 최근 날짜는 초 데이터로 합성 (파일 경계의 잘린 분은 제외)
  let lastMinKey='';for(const key of minMap.keys()){if(key>lastMinKey)lastMinKey=key;}
  const lastSecMin=sec.length?sec[sec.length-1].t.slice(0,16):'';
  let synth=0;
  for(const [m,x] of [...agg.entries()].sort((a,b)=>a[0]<b[0]?-1:1)){
    if(m<=lastMinKey||minMap.has(m))continue; // 마지막 1분봉 이후의 분만 초 데이터로 합성
    if(boundary.has(m)||(m===lastSecMin&&m.slice(11)<'15:30'))continue;
    minMap.set(m,[m+':00',x.o,x.h,x.l,x.c,null]);synth++;
  }
  let rows=[...minMap.values()].sort((a,b)=>a[0]<b[0]?-1:1);
  // 초 ↔ 1분봉 점검: 안 맞는 분은 제외
  const dropped=[];const dropSet=new Set();
  for(const [m,x] of agg){
    const r=minMap.get(m);
    if(!r||r[1]!==x.o||r[2]!==x.h||r[3]!==x.l||r[4]!==x.c){dropSet.add(m);dropped.push(m.replace('T',' ')+(r?'':' (1분봉 없음)'));}
  }
  const days={};let kept=0;
  for(const b of sec){
    if(dropSet.has(b.t.slice(0,16)))continue;
    const d=b.t.slice(0,10),hm=b.t.slice(11,16),s=+b.t.slice(17,19);
    const day=days[d]||(days[d]=[]);
    let m=day.length&&day[day.length-1][0]===hm?day[day.length-1]:null;
    if(!m){m=[hm,[]];day.push(m);}
    m[1].push((b.o===b.h&&b.h===b.l&&b.l===b.c)?[s,b.c]:[s,b.o,b.h,b.l,b.c]);kept++;
  }
  // 초 데이터가 시작되는 날의 직전 거래일 이전 1분봉은 연습에 쓰이지 않으므로 제거
  let prunedMin=0;
  {const dk0=Object.keys(days).sort();
   if(dk0.length){const first=dk0[0];const pd=[...new Set(rows.map(r=>r[0].slice(0,10)))].filter(d=>d<first).sort();const cut=pd.length?pd[pd.length-1]:first;
     const keep=rows.filter(r=>r[0].slice(0,10)>=cut);prunedMin=rows.length-keep.length;rows=keep;}}
  const nm=a=>a.map(f=>f.name).join(', ');
  const stamp=new Date().toISOString().slice(0,10);
  const E1={name:minFiles.length?('갱신 '+stamp+' · '+nm(minFiles)):E0.name,rows};
  const S1={name:secFiles.length?('갱신 '+stamp+' · '+nm(secFiles)):S0.name,days};
  // 보고
  const dayKeys=Object.keys(days).sort();
  const minDays=new Set(rows.map(r=>r[0].slice(0,10)));
  rep.push('■ '+label);
  if(prunedMin)rep.push('  오래된 1분봉 '+prunedMin.toLocaleString()+'개 정리 (초 데이터 시작일 직전 거래일 이전)');
  rep.push('  1분봉 '+rows.length.toLocaleString()+'개 · '+rows[0][0].slice(0,10)+' ~ '+rows[rows.length-1][0].slice(0,10)+' ('+minDays.size+'일)'+(minFiles.length?' — 새로 '+addedMin.toLocaleString()+'개 추가, '+changedMin+'개 값 수정':'')+(synth?', 초 데이터로 '+synth+'개 합성':''));
  rep.push('  초 데이터 '+kept.toLocaleString()+'개 · '+(dayKeys.length?dayKeys[0]+' ~ '+dayKeys[dayKeys.length-1]+' ('+dayKeys.length+'일)':'없음')+(secFiles.length?' — 새로 '+(secMap.size-before).toLocaleString()+'개 추가':''));
  if(dropped.length)rep.push('  제외한 분 '+dropped.length+'개(파일 경계로 일부 초만 있거나 1분봉과 안 맞음): '+dropped.slice(0,6).join(', ')+(dropped.length>6?' …':''));
  const noSec=[...minDays].filter(d=>!days[d]).length;
  if(noSec)rep.push('  1분봉만 있는 날 '+noSec+'일 (초 데이터 없음 → 연습은 가능, 분 끝에 한꺼번에 표시)');
  return {E1,S1};
}



// 점검: KODEX·SOL 중 한쪽이라도 그날 1분봉이 280개 이하인 날은 두 종목 모두에서 제외 (정상 하루 ≈ 380개)
function dropShortDays(newE,newS,rep){
  const MIN=280,cnt={};
  for(const k of ['K','S'])for(const r of newE[k].rows){const d=r[0].slice(0,10);(cnt[d]||(cnt[d]={K:0,S:0}))[k]++;}
  const bad=Object.keys(cnt).filter(d=>cnt[d].K<=MIN||cnt[d].S<=MIN).sort();
  if(!bad.length)return;
  const bs=new Set(bad);
  for(const k of ['K','S']){
    newE[k]={name:newE[k].name,rows:newE[k].rows.filter(r=>!bs.has(r[0].slice(0,10)))};
    const days={};for(const d of Object.keys(newS[k].days))if(!bs.has(d))days[d]=newS[k].days[d];
    newS[k]={name:newS[k].name,days};
  }
  rep.push('■ 데이터가 부족해 제외한 날 (KODEX 또는 SOL 1분봉이 '+MIN+'개 이하)');
  bad.forEach(d=>rep.push('  '+d+' — KODEX '+cnt[d].K+'개 · SOL '+cnt[d].S+'개'));
}

// ── 실행 ──
if(!fs.existsSync(IN))fs.mkdirSync(IN,{recursive:true});
const files=fs.readdirSync(IN).filter(f=>/\.xlsx?$/i.test(f)&&!f.startsWith('~$')).sort((a,b)=>fs.statSync(path.join(IN,a)).mtimeMs-fs.statSync(path.join(IN,b)).mtimeMs); // 오래된 파일부터 합쳐서, 같은 시각이면 나중에 받은 파일 값이 남음
if(!files.length){console.log('새 엑셀 파일이 없어서 데이터는 그대로 둡니다.');process.exit(0);}
const parsed=[];
for(const f of files){
  const tk=tickerOf(f);
  if(!tk){console.log('✖ '+f+': 파일명에서 종목을 구분하지 못했어요 (KODEX/레버리지 또는 SOL/인버스가 이름에 있어야 해요) → 건너뜀');continue;}
  console.log('읽는 중: '+f);
  const pr=parseBook(fs.readFileSync(path.join(IN,f)));
  if(!pr.bars.length){console.log('✖ '+f+': 날짜·시간·시가·고가·저가·종가 형식의 행을 찾지 못했어요 → 건너뜀');continue;}
  const d=describe(f,pr);
  parsed.push({name:f,tk,kind:d.kind,bars:d.bars,notes:d.notes});
  console.log('   '+(tk==='K'?'KODEX':'SOL')+' · '+(d.kind==='sec'?'초 데이터':'1분봉')+' · '+d.bars.length.toLocaleString()+'개 · '+d.bars[0].t.replace('T',' ')+' ~ '+d.bars[d.bars.length-1].t.replace('T',' '));
  d.notes.forEach(n=>console.log('   '+n));
}
if(!parsed.length){console.log('합칠 수 있는 파일이 없어요.');process.exit(2);}
const E=window.HXP_EMBEDDED,S=window.HXP_SEC;
const rep=['','합친 결과'];
const newE={K:E.K,S:E.S},newS={K:S.K,S:S.S};
for(const k of ['K','S']){
  const mf=parsed.filter(p=>p.tk===k&&p.kind==='min'),sf=parsed.filter(p=>p.tk===k&&p.kind==='sec');
  if(!mf.length&&!sf.length){rep.push('■ '+(k==='K'?'KODEX':'SOL')+': 새 파일 없음 → 그대로 유지');continue;}
  const r=mergeTicker(k,mf,sf,rep);newE[k]=r.E1;newS[k]=r.S1;
}
  dropShortDays(newE,newS,rep);
console.log(rep.join('\n'));
const text='window.HXP_EMBEDDED='+JSON.stringify(newE)+';\nwindow.HXP_SEC='+JSON.stringify(newS)+';\n';
fs.writeFileSync(DATA+'.tmp',text);fs.renameSync(DATA+'.tmp',DATA);
console.log('\n✔ data.js 를 갱신했어요 ('+(text.length/1048576).toFixed(1)+'MB). 엑셀 파일은 그대로 두었어요(계속 쌓아 두면 됩니다).');
