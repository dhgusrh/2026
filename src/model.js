export const questions=['참여 동기','활동 내용 및 나의 역할','알게 된 점 및 느낀 점','생각의 변화 및 후속 탐구'];
export const number=s=>`${s[2]}${String(s[3]).padStart(2,'0')}${String(s[4]).padStart(2,'0')}`;
export function activities(d,id){const links=new Set((d.apps||[]).filter(a=>a[1]===id).map(a=>a[2]));const refs=new Map((d.reflections||[]).filter(r=>r[1]===id).map(r=>[r[2],r]));const selections=new Map((d.reviewSelections||[]).filter(r=>r[1]===id).map(r=>[r[2],r[3]]));return (d.programs||[]).filter(p=>links.has(p[0])).map(p=>{const r=refs.get(p[0]);const status=r?.[7]||'';return {id:p[0],name:p[1],category:p[11]||'미분류',subject:p[12]||'',date:p[3]||'',intro:p[6]||'',poster:p[7]||'',status,answers:r?r.slice(3,7):['','','',''],chosen:status==='제출'||(selections.has(p[0])?selections.get(p[0])==='선택':!!r),legacy:(d.legacyPairs||[]).some(x=>x[0]===id&&x[1]===p[0]),count:d.programParticipantCounts?.[p[0]]};});}
export function updateSelection(d,sid,pid,selected){return {...d,reviewSelections:[...(d.reviewSelections||[]).filter(r=>!(r[1]===sid&&r[2]===pid)),['',sid,pid,selected?'선택':'해제','']]};}
export function updateReflection(d,sid,pid,answers,submit){return {...d,reflections:[...(d.reflections||[]).filter(r=>!(r[1]===sid&&r[2]===pid)),['',sid,pid,...answers.map(x=>x.trim()),submit?'제출':'임시저장','','']]};}
export function reflectionPayload(pid,answers,submit){if(submit&&answers.slice(0,3).some(a=>!a.trim()))throw Error('필수 문항 3개를 모두 작성해 주세요.');if(answers.some(a=>a.length>45000))throw Error('문항별 45,000자 이하로 작성해 주세요.');return {program:pid,motive:answers[0],content:answers[1],learning:answers[2],follow:answers[3],submit};}
export function csv(rows){return '\uFEFF'+rows.map(row=>row.map(v=>{let s=String(v??'');if(/^\s*[=+\-@\t\r]/.test(s))s="'"+s;return '"'+s.replaceAll('"','""')+'"';}).join(',')).join('\r\n');}
export function exportRows(list,intro,draft){return list.map(a=>[a.name,a.category,a.subject,...(intro?[a.intro]:[]),...(a.status==='제출'||(draft&&a.status==='임시저장')?a.answers:['','','',''])]);}

// v83: use the recorded program field; never infer a field from its title.
export const subjectName=value=>String(value??'').trim()||'미분류';
export function subjectOptions(values){const order=['국어','수학','영어','사회','과학','정보','예술','체육','융합','기타','미분류'];const seen=new Set(values.map(subjectName));return ['전체 분야',...order.filter(x=>seen.delete(x)),...[...seen].sort((a,b)=>a.localeCompare(b,'ko'))];}
export function matchActivity(a,subject,query){const q=String(query??'').trim().toLowerCase();return (subject==='전체 분야'||subjectName(a.subject)===subject)&&(!q||[a.name,a.subject,a.category].some(v=>String(v??'').toLowerCase().includes(q)));}
export function programCatalog(d,role){return (d.programs||[]).filter(p=>p[0]&&p[1]&&(role!=='student'||!p[10]||p[10]==='공개')).map(p=>({id:p[0],name:p[1],category:p[11]||'미분류',subject:subjectName(p[12]),date:p[3]||'',intro:role==='teacher'?p[6]||'':'',count:role==='teacher'?d.programParticipantCounts?.[p[0]]:undefined}));}

// Sort spreadsheet display dates numerically, including unpadded Korean dates.
export function programDateKey(value){
 const text=String(value??'').trim();
 const m=text.match(/^(\d{4})\s*(?:[-./]|년)\s*(\d{1,2})\s*(?:[-./]|월)\s*(\d{1,2})(?=$|[\s.T일])/);
 if(!m)return Infinity;
 const [y,month,day]=m.slice(1).map(Number);
 const d=new Date(Date.UTC(y,month-1,day));
 return d.getUTCFullYear()===y&&d.getUTCMonth()===month-1&&d.getUTCDate()===day?y*10000+month*100+day:Infinity;
}
export function compareProgramDates(a,b){
 const x=programDateKey(a.date),y=programDateKey(b.date);
 return (x===y?0:x<y?-1:1)||String(a.name??'').localeCompare(String(b.name??''),'ko')||String(a.id??'').localeCompare(String(b.id??''));
}
export function groupSubjects(list){return subjectOptions(list.map(a=>a.subject)).slice(1).map(name=>({name,items:list.filter(a=>subjectName(a.subject)===name).sort((a,b)=>compareProgramDates(a,b))}));}
export function reviewState(a){return a.status==='제출'?['제출 완료','done']:a.status==='임시저장'?['작성 중','draft']:a.chosen?['작성 예정','planned']:['미작성','empty'];}
export function classStarred(data){return (data.students||[]).map(s=>({student:s,career:data.careerFields?.[s[0]]||'',items:activities(data,s[0]).filter(a=>a.chosen)}));}
