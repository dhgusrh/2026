// 기존 Code.gs의 doGet은 그대로 유지. 이 파일은 새 스크립트 파일로 추가.
function activityInit() {
  const p=PropertiesService.getScriptProperties();
  if(p.getProperty('ADMIN_HASH')) throw new Error('이미 관리자 코드가 생성되었습니다.');
  p.setProperty('ACTIVITY_DB', SpreadsheetApp.getActiveSpreadsheet().getId());
  const code=Utilities.getUuid()+Utilities.getUuid();
  p.setProperty('ADMIN_HASH',activityHash_(code));
  Logger.log('관리자 인증코드 (비공개 보관): '+code);
}
function activityHash_(s){return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,String(s)).map(x=>('0'+((x+256)%256).toString(16)).slice(-2)).join('');}
let activityRequestDb_=null;
let activityPerf_=null;
function activityMeasure_(key,fn){if(!activityPerf_)return fn();const start=Date.now();try{return fn();}finally{activityPerf_[key]=(activityPerf_[key]||0)+Date.now()-start;}}
function activityDb_(){return activityRequestDb_||(activityRequestDb_=SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('ACTIVITY_DB')));}
function activityRows_(n){return activityMeasure_('read_'+n,()=>{const sh=activityDb_().getSheetByName(n),range=sh.getDataRange(),out=range.getDisplayValues().slice(1);if(n==='Sessions'){const raw=range.getValues().slice(1);out.forEach((r,i)=>{if(raw[i][2] instanceof Date)r[2]=Utilities.formatDate(raw[i][2],activityDb_().getSpreadsheetTimeZone(),'yyyy-MM-dd');});}return out;});}
function activityAppend_(n,row){activityDb_().getSheetByName(n).appendRow(row.map(v=>typeof v==='string'&&/^[=+\-@]/.test(v)?"'"+v:v));}
function activityId_(){return Utilities.getUuid();}
function activityNow_(){return new Date().toISOString();}
function activityText_(v,max){return String(v??'').trim().slice(0,max||5000);}
function activityPinHash_(id,role,code){
 const p=PropertiesService.getScriptProperties();let pepper=p.getProperty('PIN_PEPPER');
 if(!pepper){pepper=Utilities.getUuid()+Utilities.getUuid();p.setProperty('PIN_PEPPER',pepper);}
 return activityHash_(pepper+'|'+role+'|'+id+'|'+code);
}
function activityLimit_(role,id){
 const p=PropertiesService.getScriptProperties(),k='LOGIN_LIMIT_'+activityHash_(role+'|'+id).slice(0,32),now=Date.now();
 let v;try{v=JSON.parse(p.getProperty(k)||'null')}catch(e){};
 if(!v||now-v.start>=900000)v={start:now,count:0};
 if(v.count>=5)throw new Error('로그인 시도 횟수 초과. 15분 후 다시 시도하세요.');
 return {fail:()=>{v.count++;p.setProperty(k,JSON.stringify(v));throw new Error('로그인 정보를 확인하세요.');},clear:()=>p.deleteProperty(k)};
}
function activitySession_(token,authRows){
 if(typeof token!=='string'||token.length!==72)throw new Error('인증 필요');
 const h=activityHash_(token),r=(authRows||activityRows_('Auth')).find(x=>x[3]===h&&x[5]==='active10'&&new Date(x[4]).getTime()>Date.now());
 if(!r)throw new Error('로그인이 만료되었습니다. 학생은 관리자에게 재발급을 요청하세요.');
 if(r[1]==='teacher'){
  const p=PropertiesService.getScriptProperties(),head=/^headshared:([123])$/.exec(r[0]);
  if(head){if(!p.getProperty('TEACHER_SHARED_HASH'))throw new Error('공통 담임 코드로 다시 접속하세요.');}
  else if(!/^class:[123]:[1-9][0-9]?$/.test(r[0])||!p.getProperty('TEACHER_SHARED_HASH'))throw new Error('공통 담임 코드로 다시 접속하세요.');
 }
 return {id:String(r[0]),role:String(r[1])};
}
function activityToken_(id,role){return activityMeasure_('sessionWrite',()=>{const token=activityId_()+activityId_();activityAppend_('Auth',[id,role,'',activityHash_(token),new Date(Date.now()+(role==='admin'?8*3600000:7*86400000)).toISOString(),'active10']);return token;});}
function activityLogin_(q){
 const role=String(q.role||''),code=String(q.code||'').trim(),p=PropertiesService.getScriptProperties();
 if(role==='admin'){if(code.length<32||activityHash_(code)!==p.getProperty('ADMIN_HASH'))throw new Error('로그인 정보를 확인하세요.');return {token:activityToken_('admin',role),role};}
 let id;
 if(role==='student'){
  const rows=activityRows_('Auth');
  const g=String(q.grade||''),c=String(q.cls||''),name=String(q.name||'').trim().normalize('NFC');
  if(!activityKey_(g,c,1)||!name||name.length>100||!/^\d{6}$/.test(code))throw new Error('로그인 정보를 확인하세요.');
  const candidates=activityRoster_().rows.filter(r=>+r[2]===+g&&+r[3]===+c&&String(r[5]).trim().normalize('NFC')===name);
  if(!candidates.length)throw new Error('로그인 정보를 확인하세요.');
  const limit=activityLimit_(role,candidates.map(r=>r[0]).sort().join('|'));
  const matched=activityMeasure_('credentialCheck',()=>candidates.filter(r=>{const hash=activityPinHash_(r[0],role,code);return rows.some(x=>x[0]===r[0]&&x[1]===role&&x[5]==='credential10'&&x[2]===hash);}));
  if(matched.length!==1)limit.fail();id=matched[0][0];
  activityMeasure_('credentialConsume',()=>{activityRevoke_(id,role,rows);activityAppend_('Auth',[id,role,'','','','enrolled10']);});limit.clear();
 }else if(role==='teacher'){
  const g=String(q.grade||'').trim(),c=String(q.cls||'').trim();
  if(c===''||c==='all'){
   if(!/^[123]$/.test(g))throw new Error('학년을 확인하세요.');
   const headId='headshared:'+g,limit=activityLimit_(role,'shared'),hash=p.getProperty('TEACHER_SHARED_HASH');
   if(!hash||!/^[A-Za-z0-9]{10,32}$/.test(code)||activityPinHash_('shared',role,code)!==hash)limit.fail();
   if(!activityRoster_().rows.some(r=>+r[2]===+g))throw new Error('등록된 학년을 확인하세요.');
   limit.clear();return {token:activityToken_(headId,role),role};
  }
  const limit=activityLimit_(role,'shared'),hash=p.getProperty('TEACHER_SHARED_HASH');
  if(!hash||!/^[A-Za-z0-9]{10,32}$/.test(code)||activityPinHash_('shared','teacher',code)!==hash)limit.fail();
  if(!activityKey_(g,c,1)||!activityRoster_().rows.some(r=>+r[2]===+g&&+r[3]===+c))throw new Error('등록된 학년과 반을 확인하세요.');
  id='class:'+Number(g)+':'+Number(c);limit.clear();
 }else throw new Error('로그인 정보를 확인하세요.');
 return {token:activityToken_(id,role),role};
}
function activityNewCode_(role){const h=Utilities.getUuid().replace(/-/g,'');return role==='student'?String(100000+parseInt(h.slice(0,12),16)%900000):h.slice(0,10);}
function activityClassTeacher_(id){const m=/^class:([123]):([1-9][0-9]?)$/.exec(id);if(!m)throw new Error('담임 권한 없음');return [id,'담임교사','',m[1],m[2],'teacher','active'];}
function activityStudents_(u,roster){const all=(roster||activityRoster_()).rows;if(u.role==='admin')return all;if(u.role==='student')return all.filter(x=>x[0]===u.id);const t=activityClassTeacher_(u.id);return all.filter(x=>+x[2]===+t[3]&&+x[3]===+t[4]);}
function activityCredential_(id,role){
 const code=activityNewCode_(role);
 activityAppend_('Auth',[id,role,activityPinHash_(id,role,code),'','','credential10']);
 if(role==='teacher')PropertiesService.getScriptProperties().deleteProperty('LOGIN_LIMIT_'+activityHash_(role+'|shared').slice(0,32));return code;
}
function activityDispatch_(q){if(q.action==='login')return activityMeasure_('loginProcessing',()=>activityLogin_(q));const listAuth=q.action==='list'&&typeof q.token==='string'&&q.token.length===72?activityRows_('Auth'):null;const u=activityMeasure_('sessionValidation',()=>activitySession_(q.token,listAuth));if(!['admin','teacher','student'].includes(u.role))throw new Error('권한 없음');const head=u.role==='teacher'?/^headshared:([123])$/.exec(u.id):null;
 const listRoster=q.action==='list'||head?activityRoster_():null;
 let headClasses=[],viewClass='';
 if(head){
  headClasses=[...new Set(listRoster.rows.filter(r=>+r[2]===+head[1]).map(r=>String(+r[3])))].sort((a,b)=>+a-+b);
  viewClass=String(q.viewClass??'');if(!viewClass)viewClass=headClasses[0]||'';
  if(!headClasses.includes(viewClass))throw new Error('담당 학년의 등록 학급만 조회할 수 있습니다.');
 }
 const scopedUser=head?{id:'class:'+head[1]+':'+viewClass,role:'teacher'}:u;
 const students=activityStudents_(scopedUser,listRoster);if(u.role==='student'&&!students.length)throw new Error('학생 권한 없음');const ids=new Set(students.map(x=>x[0]));const teacher=u.role==='admin'||u.role==='teacher';const admin=u.role==='admin';if(u.role==='teacher'&&!['list','posterGet','logout','apply','program','reviewRelink','teacherReviewSelect','programDescriptionUpdate'].includes(q.action))throw new Error('담임교사는 담당 학급 누락 활동 등록 및 조회만 가능합니다.');switch(q.action){
case 'gradeHeadCode': throw new Error('공통 담임 코드를 설정하세요.');
case 'teacherSharedCode': {
 if(!admin)throw new Error('관리자 전용');
 const code=String(q.code||'').trim();
 if(!/^[A-Za-z0-9]{10,32}$/.test(code)||!/[A-Za-z]/.test(code)||!/[0-9]/.test(code))throw new Error('영문과 숫자를 섞어 10~32자리로 입력하세요.');
 const p=PropertiesService.getScriptProperties(),auth=activityDb_().getSheetByName('Auth');
 activityRows_('Auth').forEach((r,i)=>{if(r[1]==='teacher'&&['active','active10','credential10'].includes(r[5]))auth.getRange(i+2,6).setValue('revoked');});
 p.setProperty('TEACHER_SHARED_HASH',activityPinHash_('shared','teacher',code));
 p.deleteProperty('LOGIN_LIMIT_'+activityHash_('teacher|shared').slice(0,32));
 return {sharedCodeSaved:true};
}
case 'teacherSetCode': throw new Error('공통 담임 코드를 설정하세요.');
case 'issueBatch': {if(q.role==='teacher')throw new Error('공통 담임 코드를 설정하세요.');if(!admin)throw new Error('관리자 전용');return activityIssueBatch_(q.role);}
case 'list': {
 const applicationRows=activityRows_('Applications');
 const allApps=applicationRows.filter(x=>ids.has(x[1]));
 const ownLinks=new Set(allApps.map(a=>a[2]).filter(Boolean));
 const allPrograms=activityRows_('Programs');
 const programs=allPrograms.filter(x=>x[0]&&x[1]&&(admin||activityPublished_(x)||(u.role==='teacher'&&x[10]!=='보관'&&ownLinks.has(x[0]))));
 const visible=new Set(programs.map(p=>p[0]));
 const apps=allApps.filter(a=>visible.has(a[2]));
 // School-wide registered headcounts only; no out-of-scope student identifiers returned.
 const programParticipantCounts=Object.create(null);
 if(u.role==='teacher'){
  const rosterIds=new Set(listRoster.rows.map(r=>r[0])), byProgram=new Map();
  for(const a of applicationRows){if(!visible.has(a[2])||!rosterIds.has(a[1]))continue;if(!byProgram.has(a[2]))byProgram.set(a[2],new Set());byProgram.get(a[2]).add(a[1]);}
  for(const p of programs)programParticipantCounts[p[0]]=byProgram.get(p[0])?.size||0;
 }
 const programIds=new Set(allPrograms.filter(p=>p[0]&&p[1]).map(p=>p[0]));
 const hiddenIds=new Set(allPrograms.filter(p=>p[0]&&p[1]&&!activityPublished_(p)).map(p=>p[0]));
 const activityCheck=u.role==='student'?{linked:ownLinks.size,visible:new Set(apps.map(a=>a[2])).size,hidden:[...ownLinks].filter(id=>hiddenIds.has(id)).length,missing:[...ownLinks].filter(id=>!programIds.has(id)).length}:null;
 const relevant=x=>ids.has(x[1])&&visible.has(x[2]);
 // Read Reflections once; both status and content use the same snapshot.
 const reflections=activityRows_('Reflections').filter(relevant);
 const rosterWarnings=admin?listRoster.warnings:null;
 const legacyPairs=activityLegacyPairs_(ids,visible);
 return {serverVersion:71,programParticipantCounts,gradeHead:!!head,gradeHeadClasses:headClasses,reviewRelinkVersion:teacher?1:0,legacyPairs:teacher?legacyPairs:[],teacherSharedConfigured:admin&&!!PropertiesService.getScriptProperties().getProperty('TEACHER_SHARED_HASH'),legacyImported:u.role==='student'?legacyPairs.map(r=>r[1]):[],reviewSelectionVersion:3,reviewSelections:activityReviewSelections_().filter(relevant),reviewDrafts:reflections.filter(x=>x[7]==='임시저장').map(x=>[x[1],x[2]]),activityCheck,role:u.role,accountStatus:admin?listAuth.filter(r=>['enrolled10','credential10'].includes(r[5])).map(r=>[r[0],r[1],r[5]]):[],profile:u.role==='teacher'?activityClassTeacher_(scopedUser.id).slice(0,5).filter((_,i)=>i!==2):null,teachers:admin?activityRows_('Teachers').filter(r=>r[0]).map(r=>[r[0],r[1],r[3],r[4],r[6]]):[],students,programs:u.role==='student'?programs.map(p=>p.map((v,i)=>i===8||i===9?'':v)):programs,apps,rosterWarnings,sessions:activityRows_('Sessions').filter(x=>visible.has(x[1])&&(teacher||ownLinks.has(x[1]))),attendance:activityRows_('Attendance').filter(relevant),reflections:reflections.filter(x=>u.role==='student'||u.role==='teacher'||x[7]==='제출')};
}
case 'issueStudentCode': {if(!teacher||!ids.has(String(q.student)))throw new Error('담당 학생만 인증코드 발급 가능');activityRevoke_(String(q.student),'student');return {code:activityCredential_(String(q.student),'student')};}
case 'logout': {const sh=activityDb_().getSheetByName('Auth');const h=activityHash_(q.token);activityRows_('Auth').forEach((r,i)=>{if(r[3]===h)sh.getRange(i+2,6).setValue('revoked')});return {};}
case 'importPreview': case 'importApplications': {if(!teacher)throw new Error('교사 전용');return activityImport_(q,students,u,q.action==='importApplications');}
case 'legacyReviewImport': {if(!admin)throw new Error('관리자 전용');return activityLegacyImport_(q,u);}
case 'rosterPreview': case 'rosterImport': {if(!admin)throw new Error('관리자 전용');return activityRosterImport_(q.rows,q.action==='rosterImport');}
case 'student': {if(!admin)throw new Error('관리자 전용');const g=String(q.grade),c=String(q.cls),n=String(q.num),name=activityText_(q.name,100);if(!/^[123]$/.test(g)||!/^\d{1,2}$/.test(c)||!/^\d{1,2}$/.test(n)||!name||+c<1||+n<1)throw new Error('학생 정보 확인');if(students.some(x=>+x[2]===+g&&+x[3]===+c&&+x[4]===+n))throw new Error('이미 등록된 학생');const id=activityId_();activityAppend_('Students',[id,'2026',g,String(+c),String(+n),name]);return {code:activityCredential_(id,'student')};}
case 'teacher': {if(!admin)throw new Error('관리자 전용');const g=String(q.grade),c=String(q.cls),name=activityText_(q.name,100);if(!/^[123]$/.test(g)||!/^\d{1,2}$/.test(c)||+c<1||!name)throw new Error('교사 정보 확인');activityCheckClass_(g,c,'');const id=activityId_();activityAppend_('Teachers',[id,name,'',g,String(+c),'teacher','active']);return {code:activityCredential_(id,'teacher')};}
case 'teacherUpdate': case 'teacherReset': case 'teacherDisable': {if(!admin)throw new Error('관리자 전용');const id=String(q.teacher||''),rows=activityRows_('Teachers'),i=rows.findIndex(r=>r[0]===id);if(i<0)throw new Error('교사 없음');const sh=activityDb_().getSheetByName('Teachers');if(q.action==='teacherDisable'){sh.getRange(i+2,7).setValue('inactive');activityRevoke_(id,'teacher');return {};}if(q.action==='teacherReset'){activityTeacher_(id);activityRevoke_(id,'teacher');return {code:activityCredential_(id,'teacher')};}const g=String(q.grade),c=String(q.cls),name=activityText_(q.name,100);if(!name)throw new Error('이름 입력');activityCheckClass_(g,c,id);sh.getRange(i+2,2,1,6).setValues([[/^[=+\-@]/.test(name)?"'"+name:name,rows[i][2],g,String(+c),'teacher','active']]);const hasCode=activityRows_('Auth').some(r=>r[0]===id&&r[1]==='teacher'&&r[5]==='credential10');if(rows[i][6]==='active'&&hasCode){const auth=activityDb_().getSheetByName('Auth');activityRows_('Auth').forEach((r,j)=>{if(r[0]===id&&r[1]==='teacher'&&['active','active10'].includes(r[5]))auth.getRange(j+2,6).setValue('revoked');});return {codePreserved:true};}activityRevoke_(id,'teacher');return {code:activityCredential_(id,'teacher')};}
case 'posterGet': {
 const pid=String(q.program||'');
 const p=activityRows_('Programs').find(r=>r[0]===pid);
 if(!p||(!admin&&!activityPublished_(p)&&!(u.role==='teacher'&&p[10]!=='보관'&&activityRows_('Applications').some(r=>ids.has(r[1])&&r[2]===pid)))||(!teacher&&!activityRows_('Applications').some(r=>r[1]===u.id&&r[2]===pid)))throw new Error('열람 권한 없음');
 return {image:activityPosterRead_(p[7])};
}
case 'posterSave': {
 if(!teacher)throw new Error('교사 전용');
 const pid=String(q.program||''), rows=activityRows_('Programs'), i=rows.findIndex(r=>r[0]===pid);
 if(i<0)throw new Error('프로그램 없음');
 if(!admin&&rows[i][8]!==u.id)throw new Error('등록 교사 또는 관리자만 포스터를 수정할 수 있습니다.');
 const ref=activityPosterStore_(q.poster);
 activityDb_().getSheetByName('Programs').getRange(i+2,8).setValue(ref);
 activityPosterCleanup_(rows[i][7]);
 return {};
}
case 'publishRegistered': {
 if(!admin)throw new Error('관리자 전용');
 const rows=activityRows_('Programs'), linked=new Set(activityRows_('Applications').map(a=>a[2])), sh=activityDb_().getSheetByName('Programs');
 const pending=rows.map((r,i)=>({r,i})).filter(({r})=>r[0]&&r[1]&&r[10]==='비공개'&&linked.has(r[0]));
 if(!q.confirm)return {programs:pending.map(({r})=>[r[0],r[1]])};
 const expected=JSON.stringify(pending.map(({r})=>r[0]).sort());if(JSON.stringify((Array.isArray(q.programs)?q.programs:[]).sort())!==expected)throw new Error('공개 대상이 변경되었습니다. 다시 확인하세요.');
 activityProgramColumn_(sh);pending.forEach(({i})=>sh.getRange(i+2,11).setValue('공개'));return {count:pending.length};
}
case 'programDeletePreview': case 'programDelete': {
 if(!admin)throw new Error('관리자 전용');
 const pid=String(q.program||''), programs=activityRows_('Programs'), i=programs.findIndex(p=>p[0]===pid);
 if(!pid||i<0)throw new Error('프로그램 없음');
 const counts={applications:activityRows_('Applications').filter(r=>r[2]===pid).length,sessions:activityRows_('Sessions').filter(r=>r[1]===pid).length,attendance:activityRows_('Attendance').filter(r=>r[2]===pid).length,reflections:activityRows_('Reflections').filter(r=>r[2]===pid).length};
 const blocked=counts.attendance>0||counts.reflections>0;
 if(q.action==='programDeletePreview')return {counts,blocked,name:programs[i][1]};
 if(blocked)throw new Error('참여 응답 또는 자기평가서가 있어 삭제할 수 없습니다. 보관 기능을 사용하세요.');
 if(q.confirmName!==programs[i][1]||JSON.stringify(q.counts)!==JSON.stringify(counts))throw new Error('프로그램 또는 연결 자료가 변경되었습니다. 다시 확인하세요.');
 const db=activityDb_();
 for(const [name,col] of [['Applications',2],['Sessions',1]]){const rows=activityRows_(name),sh=db.getSheetByName(name);for(let j=rows.length-1;j>=0;j--)if(rows[j][col]===pid)sh.deleteRow(j+2);}
 db.getSheetByName('Programs').deleteRow(i+2);
 if(!activityRows_('Programs').some(p=>p[7]===programs[i][7]))activityPosterCleanup_(programs[i][7]);
 activityAppend_('Logs',[activityNow_(),u.id,'프로그램 삭제',pid+' / '+counts.applications+'건']);return {removed:true};
}
case 'programBulkPreview': case 'programBulkSave': {if(!admin)throw new Error('관리자 전용');return activityProgramBulk_(q.rows,q.action==='programBulkSave',u);}
case 'programDescriptionUpdate': {
 if(!teacher)throw new Error('교사 전용');
 if(typeof q.program!=='string'||typeof q.intro!=='string'||typeof q.expected!=='string'||q.intro.length>5000)throw new Error('설명은 5000자 이내로 입력하세요.');
 const rows=activityRows_('Programs'),i=rows.findIndex(p=>p[0]===q.program&&p[1]);
 if(i<0||!activityPublished_(rows[i]))throw new Error('공개 프로그램만 설명을 수정할 수 있습니다.');
 const old=String(rows[i][6]||''),intro=q.intro.trim();
 if(old!==q.expected)throw new Error('다른 교사가 설명을 수정했습니다. 새로고침 후 다시 확인하세요.');
 if(old===intro)return {intro:old};
 const cell=activityDb_().getSheetByName('Programs').getRange(i+2,7);
 cell.setValue(intro?"'"+intro:'');
 try{activityAppend_('Logs',[activityNow_(),u.id,'프로그램 설명 수정',q.program]);}catch(e){return {intro,logWarning:true};}
 return {intro};
}
case 'programSubject': {if(!admin)throw new Error('관리자 전용');const subject=activitySubject_(q.subject),rows=activityRows_('Programs'),i=rows.findIndex(p=>p[0]===String(q.program||''));if(i<0)throw new Error('프로그램 없음');const sh=activityDb_().getSheetByName('Programs');activitySubjectColumn_(sh);sh.getRange(i+2,13).setValue(subject);return {subject};}
case 'programCategory': {if(!admin)throw new Error('관리자 전용');const category=activityCategory_(q.category),rows=activityRows_('Programs'),i=rows.findIndex(p=>p[0]===String(q.program||''));if(i<0)throw new Error('프로그램 없음');const sh=activityDb_().getSheetByName('Programs');activityCategoryColumn_(sh);sh.getRange(i+2,12).setValue(category);return {category};}
case 'programUpdate': case 'programStatus': {if(!admin)throw new Error('관리자 전용');const rows=activityRows_('Programs'),i=rows.findIndex(p=>p[0]===String(q.program||''));if(i<0)throw new Error('프로그램 없음');const sh=activityDb_().getSheetByName('Programs');if(q.action==='programStatus'){if(!['공개','비공개','보관'].includes(q.status))throw new Error('상태 확인');activityProgramColumn_(sh);sh.getRange(i+2,11).setValue(q.status);return {};}const values=activityProgramFields_(q),category=activityCategory_(q.category);if(q.subject!==undefined){activitySubject_(q.subject);activitySubjectColumn_(sh);}activityCategoryColumn_(sh);sh.getRange(i+2,2,1,6).setValues([values.map(v=>/^[=+\-@]/.test(v)?"'"+v:v)]);sh.getRange(i+2,12).setValue(category);if(q.subject!==undefined){activitySubjectColumn_(sh);sh.getRange(i+2,13).setValue(activitySubject_(q.subject));}return {};}
case 'program': {if(!teacher)throw new Error('교사 전용');const values=activityProgramFields_(q),category=activityCategory_(q.category);if(!category)throw new Error('활동 구분을 선택하세요.');const sh=activityDb_().getSheetByName('Programs');activityProgramColumn_(sh);activityCategoryColumn_(sh);activitySubjectColumn_(sh);const subject=activitySubject_(q.subject);if(activityRows_('Programs').some(p=>String(p[1]).normalize('NFKC').replace(/\s+/g,'').toLowerCase()===values[0].normalize('NFKC').replace(/\s+/g,'').toLowerCase()&&p[3]===values[2]&&p[10]!=='보관'))throw new Error('같은 이름과 시작일의 프로그램이 이미 있습니다.');const id=activityId_();activityAppend_('Programs',[id,...values,admin&&q.poster?activityPosterStore_(q.poster):'',u.id,activityNow_(),admin&&q.visibility==='비공개'?'비공개':'공개',category,subject]);activityAppend_('Logs',[activityNow_(),u.id,'프로그램 등록',id]);return {program:id};}
case 'applyAllStudents': {
 if(!admin)throw new Error('관리자 전용');
 const pid=String(q.program||''),p=activityRows_('Programs').find(x=>x[0]===pid&&x[1]);
 if(!p||p[10]==='보관')throw new Error('등록 가능한 프로그램이 아닙니다.');
 const existing=new Set(activityRows_('Applications').filter(x=>x[2]===pid).map(x=>x[1]));
 const eligible=students.filter(x=>!existing.has(x[0]));
 const rows=eligible.map(x=>[activityId_(),x[0],pid,'','전체 학생 참여 등록',activityNow_()]);
 activityBatch_('Applications',rows);
 activityAppend_('Logs',[activityNow_(),u.id,'전체 학생 참여 등록',pid+' / '+rows.length+'건']);
 return {added:rows.length,total:students.length,existing:students.length-rows.length};
}
case 'apply': {
 if(!ids.has(String(q.student))||(u.role==='student'&&String(q.student)!==u.id))throw new Error('본인 또는 담당 학생만 등록할 수 있습니다.');
 const sid=String(q.student),pid=String(q.program),p=activityRows_('Programs').find(x=>x[0]===pid&&x[1]);
 if(!p||p[10]==='보관'||(!admin&&!activityPublished_(p)))throw new Error('등록 가능한 프로그램이 아닙니다.');
 if(activityRows_('Applications').some(x=>x[1]===sid&&x[2]===pid))throw new Error('이미 등록된 활동입니다.');
 activityAppend_('Applications',[activityId_(),sid,pid,'',u.role==='student'?'학생 직접 추가 · 교사 확인 필요':activityText_(q.detail,1000),activityNow_()]);
 activityAppend_('Logs',[activityNow_(),u.id,u.role==='student'?'학생 직접 활동 추가':'개별 신청 추가',pid+' / '+sid]);return {};
}
case 'removeApplication': {
 if(!admin)throw new Error('관리자 전용');
 const sid=String(q.student),pid=String(q.program);
 if(!ids.has(sid)||!activityRows_('Programs').some(p=>p[0]===pid))throw new Error('학생 또는 프로그램 없음');
 if(['Attendance','Reflections'].some(n=>activityRows_(n).some(r=>r[1]===sid&&r[2]===pid)))throw new Error('참여 응답 또는 자기평가서가 있는 학생은 기록 보호를 위해 제외할 수 없습니다.');
 const rows=activityRows_('Applications'),sh=activityDb_().getSheetByName('Applications');let count=0;
 for(let i=rows.length-1;i>=0;i--)if(rows[i][1]===sid&&rows[i][2]===pid){sh.deleteRow(i+2);count++;}
 if(!count)throw new Error('신청 내역 없음');
 activityAppend_('Logs',[activityNow_(),u.id,'개별 신청 제외',pid+' / '+sid+' / '+count+'건']);return {removed:count};
}
case 'reviewRelink': {if(!teacher)throw new Error('관리자 및 담임교사 전용 기능입니다.');const sid=String(q.student||'');if(!ids.has(sid))throw new Error('본인 또는 담당 학급만 변경할 수 있습니다.');return activityReviewRelink_(q,u,sid);}
case 'teacherReviewSelect': {if(u.role!=='teacher'||typeof q.student!=='string'||!ids.has(q.student))throw new Error('담당 학급 학생만 변경할 수 있습니다.');if(typeof q.program!=='string'||typeof q.selected!=='boolean')throw new Error('잘못된 선택');return activityReviewBatch_(q.student,[{program:q.program,selected:q.selected}]);}
case 'reviewSelectBatch': {if(u.role!=='student')throw new Error('학생 전용');return activityReviewBatch_(u.id,q.changes);}
case 'reviewSelect': {if(u.role!=='student')throw new Error('학생 전용');const pid=String(q.program||'');if(typeof q.selected!=='boolean')throw new Error('잘못된 선택');if(!activityRows_('Programs').some(p=>p[0]===pid&&activityPublished_(p))||!activityRows_('Applications').some(a=>a[1]===u.id&&a[2]===pid))throw new Error('등록 활동 없음');if(!q.selected&&activityRows_('Reflections').some(r=>r[1]===u.id&&r[2]===pid&&r[7]==='제출'))throw new Error('제출 완료한 활동은 선택을 해제할 수 없습니다.');activityReviewSet_(u.id,pid,q.selected);return {};}
case 'reflect': {if(u.role!=='student')throw new Error('학생 전용');if(!activityRows_('Programs').some(p=>p[0]===q.program&&activityPublished_(p))||!activityRows_('Applications').some(x=>x[1]===u.id&&x[2]===q.program))throw new Error('신청 내역 없음');if(!activityReviewChosen_(u.id,q.program))throw new Error('먼저 작성할 활동을 선택하세요.');if(!['참여','불참'].includes(q.attendance))throw new Error('참여 여부 선택');const status=q.submit?'제출':'임시저장';const rawVals=q.attendance==='불참'?['','','','']:[q.motive,q.content,q.learning,q.follow].map(x=>String(x??'').trim());if(rawVals.some(x=>x.length>45000))throw new Error('한 항목이 저장 가능한 길이(45,000자)를 초과했습니다.');const vals=rawVals;if(q.submit&&q.attendance==='참여'&&(!vals[0]||!vals[1]||!vals[2]))throw new Error('참여 동기, 활동 내용 및 나의 역할, 알게 된 점 및 느낀 점을 모두 작성하세요.');activityUpsert_('Attendance',u.id,q.program,[activityId_(),u.id,q.program,'',q.attendance,'미확인',activityNow_()]);activityUpsert_('Reflections',u.id,q.program,[activityId_(),u.id,q.program,...vals,status,q.submit?activityNow_():'',activityNow_()]);return {};}
 default:throw new Error('지원하지 않는 요청');}}
function activityUpsert_(name,id,program,row){const rows=activityRows_(name);const i=rows.findIndex(x=>x[1]===id&&x[2]===program);if(i<0)return activityAppend_(name,row);row[0]=rows[i][0];activityDb_().getSheetByName(name).getRange(i+2,1,1,row.length).setValues([row.map(v=>typeof v==='string'&&/^[=+\-@]/.test(v)?"'"+v:v)]);}
function doPost(e){
 activityRequestDb_=null;activityPerf_=null;let result,perf=null;const started=Date.now(),lock=LockService.getScriptLock();
 try{const q=JSON.parse(e.postData.contents);if(q.action==='login'||q.action==='list'){perf={};activityPerf_=perf;}const beforeLock=Date.now();lock.waitLock(10000);if(perf)perf.lockWait=Date.now()-beforeLock;
 const data=activityMeasure_('dispatch',()=>activityDispatch_(q));result={success:true,data};
 }catch(err){result={success:false,message:String(err.message||err)};}
 finally{activityRequestDb_=null;activityPerf_=null;if(lock.hasLock())lock.releaseLock();}
 if(perf&&result.success){perf.serverTotal=Date.now()-started;result.timing=perf;}
 return ContentService.createTextOutput(JSON.stringify(result)).setMimeType(ContentService.MimeType.JSON);
}

// v2: 학번은 학생 ID를 바꾸지 않고 학년/반/번호로 매칭한다.
function activityKey_(g,c,n){
  if(!/^[123]$/.test(String(g).trim())||!/^\d{1,2}$/.test(String(c).trim())||!/^\d{1,2}$/.test(String(n).trim())||+c<1||+n<1)return '';
  return String(+g)+String(+c).padStart(2,'0')+String(+n).padStart(2,'0');
}
function activityRevoke_(id,role,authRows){
  const sh=activityDb_().getSheetByName('Auth');
  const cells=[];(authRows||activityRows_('Auth')).forEach((r,i)=>{if(r[0]===id&&r[1]===role&&['active','active10','credential','credential10','password','setup','setupTest','enrolled10'].includes(r[5]))cells.push('F'+(i+2));});if(cells.length)sh.getRangeList(cells).setValue('revoked');
}
function activityImport_(q,students,u,write){
  const pid=String(q.program||'');
  const programRows=activityRows_('Programs'),programIndex=programRows.findIndex(r=>r[0]===pid&&r[1]);if(programIndex<0)throw new Error('프로그램을 선택하세요.');const program=programRows[programIndex];if(String(program[10]||'').trim()==='보관')throw new Error('보관된 프로그램은 먼저 복원하세요.');
  if(!Array.isArray(q.rows)||q.rows.length<1||q.rows.length>2500)throw new Error('한 번에 1~2500건만 등록할 수 있습니다.');
  const byKey=new Map();
  for(const s of students){const k=activityKey_(s[2],s[3],s[4]);if(!byKey.has(k))byKey.set(k,[]);byKey.get(k).push(s);}
  const sessions=activityRows_('Sessions').filter(r=>r[1]===pid);
  const sessionMap=new Map(sessions.map(r=>[r[2]+'|'+r[5],r[0]]));
  const allAppRows=activityRows_('Applications');
  const apps=allAppRows.filter(r=>r[2]===pid);
  const originalMotives=new Set(apps.filter(r=>r[6]).map(r=>r[1]));
  const motiveUpdates=[];
  const existing=new Set(apps.map(r=>r[1]+'|'+r[3]));
  const plannedSessions=[],plannedApps=[],results=[];
  const normalizeName=v=>String(v||'').replace(/\s/g,'');
  for(const raw of q.rows){
    const key=String(raw.key||'').trim(),name=activityText_(raw.name,100),detail=activityText_(raw.detail,1000),date=activityText_(raw.date,20);
    const motive=String(raw.motive??'').trim();
    const result={key,name,date,detail,motive,status:'',matchedName:''};
    results.push(result);
    if(!/^[123]\d{4}$/.test(key)){result.status='학번 형식 오류';continue;}
    const candidates=byKey.get(key)||[];
    if(candidates.length!==1){result.status=candidates.length?'학생 명단 중복':'명단 없음 또는 권한 밖';continue;}
    const s=candidates[0];result.matchedName=s[5];
    if(motive.length>45000){result.status='참여 동기 길이 초과';continue;}
    if(name&&normalizeName(name)!==normalizeName(s[5])){result.status='이름 불일치';continue;}
    if(date){const d=new Date(date+'T00:00:00Z');if(!/^2026-\d{2}-\d{2}$/.test(date)||!Number.isFinite(d.getTime())||d.toISOString().slice(0,10)!==date){result.status='날짜 형식 오류';continue;}}
    const sk=date+'|'+detail;
    let sid='';
    if(date){if(!sessionMap.has(sk)){const newId=activityId_();sessionMap.set(sk,newId);plannedSessions.push([newId,pid,date,'','',detail||'세부 활동']);}sid=sessionMap.get(sk);}
    const appKey=s[0]+'|'+sid;
    if(existing.has(appKey)){
      const oldIndex=allAppRows.findIndex(r=>r[1]===s[0]&&r[2]===pid&&r[3]===sid);
      if(motive&&oldIndex>=0&&!originalMotives.has(s[0])){motiveUpdates.push([oldIndex+2,motive]);originalMotives.add(s[0]);result.status='참여 동기 추가 가능';}else result.status='이미 등록 또는 중복';continue;
    }
    existing.add(appKey);
    const keep=motive&&!originalMotives.has(s[0])?motive:'';if(keep)originalMotives.add(s[0]);
    plannedApps.push([activityId_(),s[0],pid,sid,detail,activityNow_(),keep]);result.status='등록 가능';
  }
  if(write){
    const sh=activityDb_().getSheetByName('Applications');
    if(sh.getMaxColumns()<7)sh.insertColumnsAfter(sh.getMaxColumns(),7-sh.getMaxColumns());
    const header=sh.getRange(1,7);if(header.getDisplayValue()&&header.getDisplayValue()!=='신청 당시 참여 동기')throw new Error('Applications G열에 기존 자료가 있습니다. 관리자 확인 필요');
    if(!header.getDisplayValue()&&allAppRows.some(r=>r[6]))throw new Error('Applications G열에 기존 자료가 있습니다. 관리자 확인 필요');
    header.setValue('신청 당시 참여 동기');
    activityBatch_('Sessions',plannedSessions);
    activityBatch_('Applications',plannedApps);
    for(const [row,text] of motiveUpdates)sh.getRange(row,7).setValue(/^[=+\-@]/.test(text)?"'"+text:text);
    if(q.publish===true&&u.role==='admin'&&(plannedApps.length||apps.length)){const ps=activityDb_().getSheetByName('Programs');activityProgramColumn_(ps);ps.getRange(programIndex+2,11).setValue('공개');}
    activityAppend_('Logs',[activityNow_(),u.id,'신청내역 일괄 등록',pid+' / '+plannedApps.length+'건']);
  }
  return {results,ready:plannedApps.length+motiveUpdates.length,skipped:results.length-plannedApps.length-motiveUpdates.length,saved:write?plannedApps.length:0,motives:write?motiveUpdates.length+plannedApps.filter(r=>r[6]).length:0,published:write&&(activityPublished_(program)||(q.publish===true&&u.role==='admin'&&!!(plannedApps.length||apps.length)))};
}
function activityBatch_(name,rows){
  if(!rows.length)return;
  const sh=activityDb_().getSheetByName(name),start=sh.getLastRow()+1;
  if(start+rows.length-1>sh.getMaxRows())sh.insertRowsAfter(sh.getMaxRows(),start+rows.length-1-sh.getMaxRows());
  const safe=rows.map(row=>row.map(v=>typeof v==='string'&&/^[=+\-@]/.test(v)?"'"+v:v));
  sh.getRange(start,1,rows.length,rows[0].length).setValues(safe);
}

function activityRoster_(){
 const raw=activityRows_('Students').filter(r=>r.some(v=>String(v).trim()));
 const valid=raw.filter(r=>r[0]&&r[5]&&String(r[1])==='2026'&&activityKey_(r[2],r[3],r[4]));
 const ids=new Map(),keys=new Map();
 valid.forEach(r=>{const k=activityKey_(r[2],r[3],r[4]);ids.set(r[0],(ids.get(r[0])||0)+1);keys.set(k,(keys.get(k)||0)+1);});
 const rows=valid.filter(r=>ids.get(r[0])===1&&keys.get(activityKey_(r[2],r[3],r[4]))===1);
 return {rows,warnings:{invalid:raw.length-valid.length,duplicate:valid.length-rows.length}};
}

// v4: private spreadsheet storage, no Drive sharing or OCR.
function activityPosterStore_(image){
 if(typeof image!=='string'||image.length>400023||!/^data:image\/jpeg;base64,[A-Za-z0-9+/]+={0,2}$/.test(image))throw new Error('JPEG 이미지 크기 또는 형식 오류');
 const b64=image.slice(23),bytes=Utilities.base64Decode(b64);
 if(bytes.length<4||(bytes[0]&255)!==255||(bytes[1]&255)!==216||(bytes[2]&255)!==255||(bytes[bytes.length-2]&255)!==255||(bytes[bytes.length-1]&255)!==217)throw new Error('JPEG 파일 확인 필요');
 const db=activityDb_();let sh=db.getSheetByName('Posters');
 if(!sh){sh=db.insertSheet('Posters');sh.appendRow(['포스터ID','순서','이미지 조각']);sh.setFrozenRows(1);}
 const id=activityId_(),parts=b64.match(/.{1,30000}/g),rows=parts.map((part,i)=>[id,i,'b64:'+part]);
 activityBatch_('Posters',rows);return 'poster:'+id;
}
function activityPosterRead_(ref){
 if(!/^poster:[a-f0-9-]{36}$/.test(String(ref||'')))return '';
 const sh=activityDb_().getSheetByName('Posters');if(!sh)return '';
 const rows=sh.getDataRange().getValues().slice(1).filter(r=>r[0]===ref.slice(7)).sort((a,b)=>a[1]-b[1]);
 if(!rows.length)return '';
 return 'data:image/jpeg;base64,'+rows.map(r=>String(r[2]).slice(4)).join('');
}
function activityPosterCleanup_(ref){
 if(!/^poster:[a-f0-9-]{36}$/.test(String(ref||'')))return;
 const sh=activityDb_().getSheetByName('Posters');if(!sh)return;
 const rows=sh.getDataRange().getValues();for(let i=rows.length-1;i>0;i--)if(rows[i][0]===ref.slice(7))sh.deleteRow(i+1);
}

function activityTeacher_(id){const rows=activityRows_('Teachers'),matches=rows.filter(x=>x[0]===id),t=matches[0];if(matches.length!==1||!t||!t[1]||t[5]!=='teacher'||t[6]!=='active'||!activityKey_(t[3],t[4],1)||rows.filter(x=>x[6]==='active'&&+x[3]===+t[3]&&+x[4]===+t[4]).length!==1)throw new Error('교사 권한 없음');return t;}
function activityCheckClass_(g,c,id){if(!activityKey_(g,c,1))throw new Error('학년 및 반 확인');if(!activityRoster_().rows.some(r=>+r[2]===+g&&+r[3]===+c))throw new Error('학생 명단에 존재하는 학급을 선택하세요.');if(activityRows_('Teachers').some(r=>r[0]!==id&&r[6]==='active'&&+r[3]===+g&&+r[4]===+c))throw new Error('이미 해당 학급의 활성 담임이 있습니다. 기존 계정을 변경하거나 비활성화하세요.');}

function activityIssueBatch_(role){
 if(!['student','teacher'].includes(role))throw new Error('사용자 유형 오류');
 const rows=role==='student'?activityRoster_().rows:activityRows_('Teachers').filter(r=>r[0]&&r[5]==='teacher'&&r[6]==='active');
 const existing=new Set(activityRows_('Auth').filter(r=>r[1]===role&&['credential10','enrolled10'].includes(r[5])).map(r=>r[0]));
 const issued=[],records=[]; const seen=new Set();
 for(const r of rows){
  const id=r[0]; if(existing.has(id)||seen.has(id))continue;
  if(role==='teacher'){try{activityTeacher_(id)}catch(e){continue;}}
  seen.add(id);
  const code=activityNewCode_(role);
  records.push([id,role,activityPinHash_(id,role,code),'','','credential10']);
  issued.push(role==='student'?[activityKey_(r[2],r[3],r[4]),r[5],r[2],r[3],code]:[id,r[1],r[3],r[4],code]);
 }
 if(records.length){const sh=activityDb_().getSheetByName('Auth');const start=sh.getLastRow()+1;if(start+records.length-1>sh.getMaxRows())sh.insertRowsAfter(sh.getMaxRows(),start+records.length-1-sh.getMaxRows());sh.getRange(start,1,records.length,6).setNumberFormat('@').setValues(records);}
 return {issued};
}

function activityPublished_(p){const status=String(p[10]||'').trim();return !status||status==='공개';}
function activityProgramColumn_(sh){const h=sh.getRange(1,11);if(!h.getValue())h.setValue('공개상태');else if(h.getValue()!=='공개상태')throw new Error('Programs K열을 확인하세요.');}
function activityProgramFields_(q){const name=activityText_(q.name,200),date=activityText_(q.date,30),end=activityText_(q.end,30);if(!name)throw new Error('프로그램명 입력');if(date&&end&&end<date)throw new Error('종료일은 시작일 이후여야 합니다.');return [name,activityText_(q.type,50),date,end,activityText_(q.place,200),activityText_(q.intro)];}

// v18: append only; existing student IDs, credentials and linked records are preserved.
function activityRosterImport_(input,write){
 if(!Array.isArray(input)||!input.length||input.length>3000)throw new Error('학생 명단은 1~3000행으로 등록하세요.');
 const existing=new Map(),seen=new Map(),raw=activityRows_('Students');
 raw.forEach(r=>{if(String(r[1])!=='2026')return;const k=activityKey_(r[2],r[3],r[4]);if(k){if(!existing.has(k))existing.set(k,[]);existing.get(k).push(r);}});
 const items=input.map(r=>{const key=String(r.key||'').trim(),name=String(r.name||'').trim();return {key,name,valid:/^[123][0-9]{4}$/.test(key)&&!!activityKey_(key[0],key.slice(1,3),key.slice(3))&&!!name&&name.length<=100};});
 items.forEach(r=>seen.set(r.key,(seen.get(r.key)||0)+1));
 const pending=[],results=items.map(r=>{let status;const old=existing.get(r.key)||[];if(!r.valid)status='정보 오류';else if(seen.get(r.key)>1)status='파일 내 중복';else if(old.length>1)status='DB 중복';else if(old.length===1)status=old[0][0]&&String(old[0][5]).trim()===r.name?'기존 등록':'기존 정보 충돌';else{status='신규 등록';pending.push([activityId_(),'2026',r.key[0],String(+r.key.slice(1,3)),String(+r.key.slice(3)),r.name]);}return {key:r.key,name:r.name,status};});
 const errors=results.filter(r=>!['신규 등록','기존 등록'].includes(r.status)).length;
 if(write){if(errors)throw new Error('오류 또는 중복 행을 수정한 뒤 다시 확인하세요.');activityBatch_('Students',pending);}
 return {results,ready:pending.length,existing:results.filter(r=>r.status==='기존 등록').length,errors,added:write?pending.length:0};
}

function activityCategory_(v){const c=String(v||'');if(!['','자율활동','진로활동'].includes(c))throw new Error('활동 구분 확인');return c;}
function activityCategoryColumn_(sh){const r=sh.getRange(1,12);if(!r.getValue())r.setValue('활동구분');else if(r.getValue()!=='활동구분')throw new Error('Programs L열을 확인하세요.');}

function activitySubject_(v){const s=String(v||'');if(!['','국어','수학','영어','사회','과학','정보','예술','체육','융합','기타'].includes(s))throw new Error('분야 확인');return s;}
function activitySubjectColumn_(sh){const r=sh.getRange(1,13);if(!r.getValue()){if(sh.getLastRow()>1&&sh.getRange(2,13,sh.getLastRow()-1,1).getDisplayValues().some(x=>x[0]))throw new Error('Programs M열 기존 자료 확인');r.setValue('활동분야');}else if(r.getValue()!=='활동분야')throw new Error('Programs M열 확인');}

// v29: administrator-only batch registration; never updates existing programs.
function activityProgramBulk_(input,write,u){
 if(!Array.isArray(input)||!input.length||input.length>500)throw new Error('프로그램 1~500행을 입력하세요.');
 const existing=new Set(activityRows_('Programs').filter(p=>p[0]&&p[1]).map(p=>JSON.stringify([String(p[1]).trim(),String(p[3]||'').trim()]))),seen=new Set(),ready=[],results=[];
 function validDate(v){if(!v)return true;if(!/^2026-\d{2}-\d{2}$/.test(v))return false;const d=new Date(v+'T00:00:00Z');return !isNaN(d.getTime())&&d.toISOString().slice(0,10)===v;}
 input.forEach((q,i)=>{let status='오류',message='';try{if(!q||typeof q!=='object')throw new Error('행 형식 오류');const limits={name:200,type:50,date:30,end:30,place:200,intro:5000};for(const k in limits)if(String(q[k]??'').trim().length>limits[k])throw new Error(k+' 길이 초과');const v=activityProgramFields_(q),c=activityCategory_(q.category),f=activitySubject_(q.subject),vis=String(q.visibility||'비공개');if(!c)throw new Error('자율활동 또는 진로활동을 선택하세요.');if(!validDate(v[2])||!validDate(v[3]))throw new Error('날짜는 2026-01-01 형식으로 입력하세요.');if(!['공개','비공개'].includes(vis))throw new Error('공개 상태 확인');const key=JSON.stringify([v[0],v[2]]);if(existing.has(key)||seen.has(key)){status='중복';message='동일 프로그램명과 시작일';}else{seen.add(key);ready.push({v,c,f,vis});status='신규';}}catch(e){message=String(e.message||e);}results.push({row:Number.isInteger(q?.row)&&q.row>=2?q.row:i+2,name:String(q?.name||'').slice(0,200),status,message});});
 const errors=results.filter(x=>x.status==='오류').length;
 if(write){if(errors)throw new Error('오류 행을 수정한 뒤 등록하세요.');if(ready.length){const db=activityDb_(),sh=db.getSheetByName('Programs');activityProgramColumn_(sh);activityCategoryColumn_(sh);activitySubjectColumn_(sh);const rows=ready.map(x=>[activityId_(),...x.v,'',u.id,activityNow_(),x.vis,x.c,x.f].map(v=>typeof v==='string'&&/^[=+\-@]/.test(v)?"'"+v:v));const first=sh.getLastRow()+1;if(first+rows.length-1>sh.getMaxRows())sh.insertRowsAfter(sh.getMaxRows(),first+rows.length-1-sh.getMaxRows());sh.getRange(first,1,rows.length,13).setValues(rows);}}
 return {ready:ready.length,errors,duplicates:results.filter(x=>x.status==='중복').length,results};
}

function activityReviewSelections_(){const sh=activityDb_().getSheetByName('ReviewSelections');return sh?sh.getDataRange().getDisplayValues().slice(1):[];}
function activityReviewSet_(id,pid,selected){const db=activityDb_();let sh=db.getSheetByName('ReviewSelections');if(!sh){sh=db.insertSheet('ReviewSelections');sh.appendRow(['선택ID','학생ID','프로그램ID','선택상태','수정시간']);}activityUpsert_('ReviewSelections',id,pid,[activityId_(),id,pid,selected?'선택':'해제',activityNow_()]);}

// v36: administrator-only historical self-evaluation import.
function activityLegacyImport_(q,u){
 const input=q.rows;if(!Array.isArray(input)||!input.length||input.length>50)throw new Error('한 번에 1~50건씩 등록하세요.');
 const roster=activityRoster_().rows, sm=new Map(roster.map(s=>[s[0],s])), pm=new Map(activityRows_('Programs').map(p=>[p[0],p]));
 const k=(s,p)=>JSON.stringify([s,p]);
 const apps=new Set(activityRows_('Applications').map(r=>k(r[1],r[2]))), refs=new Set(activityRows_('Reflections').map(r=>k(r[1],r[2]))), ats=new Map(activityRows_('Attendance').map(r=>[k(r[1],r[2]),r[4]]));
 const db=activityDb_();let archive=db.getSheetByName('LegacyReviews');
 const saved=new Set(archive&&archive.getLastRow()>1?archive.getRange(2,1,archive.getLastRow()-1,1).getDisplayValues().map(r=>r[0]):[]);
 const selections=new Map(activityReviewSelections_().map((r,i)=>[k(r[1],r[2]),{r,i}]));
 const out=[],ap=[],rf=[],ar=[],sl=[],updates=[];const now=activityNow_();
 for(const x of input){
  const sid=String(x.student||''),pid=String(x.program||''),s=sm.get(sid),p=pm.get(pid),pair=k(sid,pid);
  const number=String(x.studentNumber||'').trim();
  const name=String(x.studentName||x.sourceStudent||'').replace(/^\s*\d+\s*번\s*/,'').trim().replace(/\s/g,'');
  const vals=Array.isArray(x.answers)?x.answers.map(v=>String(v??'')):[];
  const original=String(x.original??''),source=String(x.sourceStudent??''),title=String(x.title??''),rank=String(x.rank??'');
  let reason='';if(!s||!name||String(s[5]).replace(/\s/g,'')!==name||String(s[2])!==String(q.grade)||(number&&activityKey_(s[2],s[3],s[4])!==number))reason='학생 식별 불일치';else if(!p||!activityPublished_(p)||!p[1])reason='공개 프로그램을 확인하세요';else if(!title||vals.length!==4||[...vals,original,source,title,rank].some(v=>v.length>45000))reason='원문 또는 문항 형식 오류';else if(ats.get(pair)==='불참')reason='기존 불참 기록 보호';else if(refs.has(pair))reason='기존 자기평가서 보호';
  const fingerprint=activityHash_(JSON.stringify([sid,pid,source,rank,title,vals,original]));
  if(!reason&&saved.has(fingerprint))reason='이미 가져온 자료';
  if(reason){out.push({row:x.row,status:'제외',reason});continue;}
  if(!apps.has(pair)){ap.push([activityId_(),sid,pid,'','기존 자기평가서 기반 추가 · 교사 확인 필요',now]);apps.add(pair);}
  if(vals.some(v=>v.trim())){rf.push([activityId_(),sid,pid,...vals,'임시저장','',now]);refs.add(pair);}
  const sel=selections.get(pair);if(!sel){sl.push([activityId_(),sid,pid,'선택',now]);selections.set(pair,{r:['',sid,pid,'선택'],i:-1});}else if(sel.r[3]!=='선택'){updates.push(sel.i+2);sel.r[3]='선택';}
  ar.push([fingerprint,sid,pid,source,rank,title,...vals,original,now]);saved.add(fingerprint);out.push({row:x.row,status:'등록',reason:''});
 }
 if(!archive){archive=db.insertSheet('LegacyReviews');archive.appendRow(['가져오기키','학생ID','프로그램ID','원본 학생 표기','순위','원본 활동명','참여 동기','활동 내용 및 나의 역할','알게 된 점 및 느낀 점','생각의 변화 및 후속 탐구','원문','등록시간']);}
 let sh=db.getSheetByName('ReviewSelections');if(!sh){sh=db.insertSheet('ReviewSelections');sh.appendRow(['선택ID','학생ID','프로그램ID','선택상태','수정시간']);}
 activityBatch_('Applications',ap);activityBatch_('Reflections',rf);activityBatch_('ReviewSelections',sl);updates.forEach(i=>sh.getRange(i,4,1,2).setValues([['선택',now]]));activityBatch_('LegacyReviews',ar);
 activityAppend_('Logs',[now,u.id,'기존 자기평가서 등록',String(ar.length)+'건']);return {results:out};
}

function activityReviewChosen_(id,pid){const sel=activityReviewSelections_().find(x=>x[1]===id&&x[2]===pid);return sel?sel[3]==='선택':activityRows_('Reflections').some(x=>x[1]===id&&x[2]===pid);}

// v44: read only student/program keys, never legacy answer text on student list.
function activityLegacyIds_(id,visible){
 const sh=activityDb_().getSheetByName('LegacyReviews');
 if(!sh||sh.getLastRow()<2)return [];
 return sh.getRange(2,2,sh.getLastRow()-1,2).getDisplayValues().filter(r=>r[0]===id&&visible.has(r[1])).map(r=>r[1]);
}
// Editor-only maintenance: not exposed by activityDispatch_. No student records are removed.
function activityAuthCleanupCandidates_(rows,now){
 return rows.map((r,i)=>({r,i:i+2})).filter(({r})=>{
  const expiry=Date.parse(r[4]);
  return ['admin','teacher','student'].includes(r[1])&&!!r[3]&& !r[2] && ['active10','revoked'].includes(r[5])&&Number.isFinite(expiry)&&expiry<now-30*86400000;
 }).map(x=>x.i);
}
function activityMaintenancePreview(){
 activityRequestDb_=null;const db=activityDb_();
 const report=db.getSheets().map(sh=>({sheet:sh.getName(),rows:Math.max(0,sh.getLastRow()-1),columns:sh.getLastColumn()}));
 const candidates=activityAuthCleanupCandidates_(activityRows_('Auth'),Date.now());
 Logger.log(JSON.stringify({sheets:report,expiredSessionsOlderThan30Days:candidates.length}));
 return {sheets:report,expiredSessionsOlderThan30Days:candidates.length};
}
function activityCleanupExpiredSessions(){
 const lock=LockService.getScriptLock();lock.waitLock(10000);activityRequestDb_=null;
 try{
  const rows=activityAuthCleanupCandidates_(activityRows_('Auth'),Date.now());
  const sh=activityDb_().getSheetByName('Auth');
  // Work backwards, coalescing contiguous rows to minimize Sheets calls.
  for(let i=rows.length-1;i>=0;){const end=rows[i];let start=end;i--;while(i>=0&&rows[i]===start-1){start=rows[i--];}sh.deleteRows(start,end-start+1);}
  Logger.log('만료 세션 정리: '+rows.length+'건');return {removed:rows.length};
 }finally{activityRequestDb_=null;lock.releaseLock();}
}

// v47: read only the keys, scoped to the authorized students and visible programs.
function activityLegacyPairs_(ids,visible){
 const sh=activityDb_().getSheetByName('LegacyReviews');
 return !sh||sh.getLastRow()<2?[]:sh.getRange(2,2,sh.getLastRow()-1,2).getDisplayValues().filter(r=>ids.has(r[0])&&visible.has(r[1]));
}
// Called only through authenticated dispatch, under the existing script lock.
function activityReviewRelink_(q,u,sid){
 const old=String(q.from||''),dest=String(q.to||'');
 if(!old||!dest||old===dest)throw new Error('다른 프로그램을 선택하세요.');
 const db=activityDb_(), programs=activityRows_('Programs'), a=programs.find(p=>p[0]===old&&p[1]), b=programs.find(p=>p[0]===dest&&p[1]);
 if(!a||!b||!activityPublished_(b)||(u.role==='student'&&!activityPublished_(a))||a[10]==='보관')throw new Error('변경할 공개 프로그램을 확인하세요.');
 const archive=db.getSheetByName('LegacyReviews');if(!archive)throw new Error('일괄 등록 자료가 없습니다.');
 const pick=(rows,pid)=>rows.map((r,i)=>({r,n:i+2})).filter(x=>x.r[1]===sid&&x.r[2]===pid);
 const legacy=archive.getLastRow()>1?archive.getRange(2,1,archive.getLastRow()-1,3).getDisplayValues():[],refs=activityRows_('Reflections'),apps=activityRows_('Applications'),ats=activityRows_('Attendance'),sels=activityReviewSelections_();
 const la=pick(legacy,old),ra=pick(refs,old),aa=pick(apps,old),sa=pick(sels,old),st=pick(sels,dest),at=pick(ats,old),bt=pick(ats,dest),ab=pick(apps,dest);
 if(!la.length||!aa.length)throw new Error('기존 자기평가서 기반 등록 활동만 변경할 수 있습니다.');
 if(pick(legacy,dest).length||pick(refs,dest).length)throw new Error('변경할 활동에 이미 자기평가서가 있습니다. 기존 응답 보호를 위해 변경하지 않았습니다.');
 if(bt.some(x=>x.r[4]==='불참'))throw new Error('변경할 활동에 불참 기록이 있습니다. 먼저 담당 교사에게 확인하세요.');
 if(ra.length>1||sa.length>1||st.length>1)throw new Error('중복 기록이 있습니다. 관리자에게 확인하세요.');
 // Keep genuine applications, application motives, sessions and all attendance records.
 const removable=aa.filter(x=>!at.length&&!x.r[3]&&!x.r[6]&&x.r[4]==='기존 자기평가서 기반 추가 · 교사 확인 필요');
 const now=activityNow_(), selected=ra.some(x=>x.r[7]==='제출')|| (sa.length?sa[0].r[3]==='선택':true)||st.some(x=>x.r[3]==='선택');
 const undo=[];
 function set(n,row,col,values){const range=db.getSheetByName(n).getRange(row,col,1,values.length),before=range.getValues();undo.push(()=>range.setValues(before));range.setValues([values]);}
 function add(n,row){const sh=db.getSheetByName(n),i=sh.getLastRow()+1;activityAppend_(n,row);undo.push(()=>sh.deleteRow(i));}
 try{
  if(!ab.length)add('Applications',[activityId_(),sid,dest,'','기존 자기평가서 기반 추가 · 교사 확인 필요',now]);
  if(ra.length){set('Reflections',ra[0].n,3,[dest]);set('Reflections',ra[0].n,8,['임시저장','',now]);}
  for(const x of la)set('LegacyReviews',x.n,3,[dest]); // original text, rank, fingerprint unchanged
  if(!db.getSheetByName('ReviewSelections')){const sh=db.insertSheet('ReviewSelections');sh.appendRow(['선택ID','학생ID','프로그램ID','선택상태','수정시간']);}
  if(st.length)set('ReviewSelections',st[0].n,4,[selected?'선택':'해제',now]);else add('ReviewSelections',[activityId_(),sid,dest,selected?'선택':'해제',now]);
  if(sa.length)set('ReviewSelections',sa[0].n,4,['해제',now]);
  // Clear only proven import-only application rows, rather than shifting existing row indexes.
  for(const x of removable){const sh=db.getSheetByName('Applications'),range=sh.getRange(x.n,1,1,sh.getLastColumn()),before=range.getValues();undo.push(()=>range.setValues(before));range.clearContent();}
  add('Logs',[now,u.id,'자기평가서 연결 변경',sid+' / '+old+' → '+dest]);
 }catch(e){let failed=false;for(const rollback of undo.reverse())try{rollback();}catch(_){failed=true;}throw new Error(failed?'저장 중 오류 및 복구 실패: 관리자에게 백업 확인을 요청하세요.':'변경 실패: '+e.message);}
 return {oldActivityRetained:aa.length>removable.length,selected};
}

// v50: validate the entire batch with one set of reads, never read reflection text.
function activityReviewBatch_(id,changes){
 if(!Array.isArray(changes)||!changes.length||changes.length>100)throw new Error('선택 요청 형식 오류');
 const unique=new Map();for(const c of changes){if(!c||typeof c.program!=='string'||!c.program||typeof c.selected!=='boolean')throw new Error('선택 요청 형식 오류');unique.set(c.program,c.selected);}
 const db=activityDb_(),publicIds=new Set(activityRows_('Programs').filter(activityPublished_).map(p=>p[0]));
 const linked=new Set(activityRows_('Applications').filter(a=>a[1]===id).map(a=>a[2]));
 const submitted=new Set();
 if([...unique.values()].includes(false)){
  const sh=db.getSheetByName('Reflections'),n=sh.getLastRow()-1;
  if(n>0){const pairs=sh.getRange(2,2,n,2).getDisplayValues(),statuses=sh.getRange(2,8,n,1).getDisplayValues();pairs.forEach((r,i)=>{if(r[0]===id&&statuses[i][0]==='제출')submitted.add(r[1]);});}
 }
 let sh=db.getSheetByName('ReviewSelections');if(!sh){sh=db.insertSheet('ReviewSelections');sh.appendRow(['선택ID','학생ID','프로그램ID','선택상태','수정시간']);}
 const rows=sh.getDataRange().getDisplayValues().slice(1),index=new Map();rows.forEach((r,i)=>{if(r[1]===id&&!index.has(r[2]))index.set(r[2],{r,n:i+2});});
 const results=[];
 for(const [program,selected] of unique){
  if(!publicIds.has(program)||!linked.has(program)){results.push({program,ok:false,message:'등록 활동 없음'});continue;}
  if(!selected&&submitted.has(program)){results.push({program,ok:false,message:'제출 완료한 활동은 선택을 해제할 수 없습니다.'});continue;}
  try{const old=index.get(program),state=selected?'선택':'해제',now=activityNow_();if(old){if(old.r[3]!==state)sh.getRange(old.n,4,1,2).setValues([[state,now]]);}else{activityAppend_('ReviewSelections',[activityId_(),id,program,state,now]);}results.push({program,ok:true,selected});}
  catch(err){results.push({program,ok:false,message:'저장 결과를 확인하지 못했습니다. 새로고침 후 확인하세요.'});}
 }
 return {results};
}
