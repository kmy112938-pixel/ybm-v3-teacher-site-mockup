// 고등 정보(정재화, 2022 개정) 보기용 HTML의 종합 테스트 데이터 구성.
// 실행: node scripts/prepare-full-test-book.mjs <보기용 HTML>
import fs from 'node:fs';
import * as E from '../src/engine.js';
const output=process.argv[2];
if(!output) throw new Error('보기용 HTML 경로를 지정하세요');
let html=fs.readFileSync(output,'utf8');
const snapshot=html.match(/window\.__DB0__ = ([^\r\n]+);/);
if(!snapshot) throw new Error('테스트 데이터가 포함된 보기용 HTML이 아닙니다');
const db=JSON.parse(snapshot[1]);
const tb=db.textbooks.find(t=>t.code==='H0INF'&&t.info?.author==='정재화'&&t.info?.curriculum==='2022 개정');
if(!tb) throw new Error('대상 교과서를 찾을 수 없습니다');
const targetJobs=db.jobs.filter(j=>j.textbookId===tb.id), targetIds=new Set(targetJobs.map(j=>j.id));
const jobId=targetJobs.find(j=>!j.closedAt)?.id;
if(!jobId) throw new Error('대상 교과서의 진행 작업이 없습니다');
db.jobs=db.jobs.filter(j=>!targetIds.has(j.id));
db.files=db.files.filter(f=>!targetIds.has(f.jobId));
db.events=db.events.filter(e=>!targetIds.has(e.jobId));
const startSeq=db.seq;
const now=Date.now(), day=86400000;
const at=(days,h=0)=>new Date(now-days*day+h*3600000).toISOString();
const ctx=(days,org='편집팀',name='이수진',h=0)=>({now:at(days,h),actor:{kind:'person',org,name}});
tb.versions=[
 {version:'V1',items:['1단원 본문 오탈자 수정'],zipSize:1800000,completedAt:at(60),jobId:null,note:'테스트용 이전 이력'},
 {version:'V2',items:['2단원 실습 영상 링크 수정','3단원 확인 문제 정답 수정'],zipSize:2000000,completedAt:at(30),jobId:null,note:'테스트용 이전 이력'},
];
tb.info={...tb.info,vendor:tb.info.vendor||'제작 업체(테스트)',printRun:'2쇄',downloadVersion:'V2',updateVersion:'V2',lastModified:E.kstDate(at(30))};
tb.infoLog=[{at:at(30),by:{org:'편집팀',name:'이수진'},changes:[{key:'printRun',from:'1쇄',to:'2쇄'},{key:'updateVersion',from:'V1',to:'V2'}]}];
const job=E.createJob(db,ctx(12),{textbookId:tb.id,targets:{ebook:true,digital:true,connecting:true},assignee:'이수진',newItems:['1단원 실습 영상 링크 수정','2단원 확인 문제 정답 수정','커넥팅북 페이지 연결 수정']});
const generatedId=job.id;job.id=jobId;
for(const event of db.events) if(event.jobId===generatedId)event.jobId=jobId;
const nameFor={ebook:'ebook.zip',connecting:'connectingbook.zip',web_zip:'web.zip',download_zip:'download.zip',update_zip:'update.zip',update_json:'update.json',admin_form:'admin_bulk.xlsx'};
function put(days,content,slot,size){
 const key=content==='digital'?slot:content, name=nameFor[key], p=E.contentPath(db,job,content,slot)+'/'+name;
 E.registerFile(db,ctx(days,'시스템',''),job,content,content === 'digital' ? slot : 'main',{driveId:'fulltest:'+p,path:p,name,size,modifiedAt:at(days),versionKey:'fulltest:'+key},'auto');
 if(content==='ebook')E.ebookUpdated(db,ctx(days,'블루가 이북','오세린'),job);
}
const act=(days,a,org='편집팀',name='이수진',h=0)=>E.act(db,ctx(days,org,name,h),{jobId:job.id,...a});
put(11,'ebook',null,8800000);
act(10,{type:'deliver'});
for(const [slot,size] of [['web_zip',420000],['download_zip',2600000],['update_zip',1500000],['update_json',2048]])put(9,'digital',slot,size);
put(9,'connecting',null,5200000);
act(8,{type:'stage',content:'digital'},'스퀘어네트','최현우');
act(8,{type:'stage',content:'connecting'},'스퀘어네트','최현우',1);
const update=E.curFiles(db,job,'digital').find(f=>f.slot==='update_zip');
act(7,{type:'cumulative',fileId:update.id});
act(7,{type:'sizeAck',fileId:update.id,reason:'테스트: 사용하지 않는 이미지 정리, 이전 수정 내용 유지 확인'},'편집팀','이수진',1);
act(6,{type:'review',results:{ebook:{result:'fix',note:'1단원 실습 영상 링크가 열리지 않음'},digital:{result:'fix',note:'2단원 확인 문제 정답 수정이 반영되지 않음'},connecting:{result:'fix',note:'교과서 페이지와 연결 위치가 다름'}}});
act(4,{type:'comment',text:'테스트: 검수 수정 요청 3건을 전달했습니다. 이북부터 다시 올리고 전체 파일을 같은 수정본 기준으로 맞춰 주세요.'});
act(3,{type:'comment',text:'테스트: 이북 수정 후 전자저작물·커넥팅북을 차례로 확인하겠습니다.'},'블루가 이북','오세린');
act(2,{type:'setDue',due:E.kstDate(at(1))});
// 기존 브라우저에 저장된 테스트와 충돌하지 않도록 새 파일·이력 ID에 전용 접두어 사용.
const renames=new Map();
for(const f of db.files.filter(f=>f.jobId===jobId))renames.set(f.id,'full_H0INF_'+f.id);
for(const f of db.files.filter(f=>f.jobId===jobId)){f.id=renames.get(f.id);if(f.prevId)f.prevId=renames.get(f.prevId)||f.prevId;if(f.supersededBy)f.supersededBy=renames.get(f.supersededBy)||f.supersededBy;}
const renameFp=fp=>fp?.split(',').map(id=>renames.get(id)||id).sort().join(',');
for(const s of [...job.staging,...job.reviews])s.fp=renameFp(s.fp);
for(const c of [...job.cumulChecks,...job.sizeAcks])c.fileId=renames.get(c.fileId)||c.fileId;
for(const e of db.events.filter(e=>e.jobId===jobId))e.id='full_H0INF_'+e.id;
for(const c of job.comments||[])c.id='full_H0INF_'+c.id;
const revision='H0INF-full-20261123-v2';db.__fullTestBookVersion=revision;
db.events.sort((a,b)=>a.at.localeCompare(b.at));
const nextSnapshot='window.__DB0__ = '+JSON.stringify(db).replace(/</g,'\\u003c')+';';
html=html.replace(snapshot[0],()=>nextSnapshot);
const marker='  const save = () =>';
const migration=`  // H0INF_FULL_TEST_START
  // 이 교과서만 새 종합 테스트로 교체. 다른 교과서의 브라우저 처리 결과는 유지.
  if (db.__fullTestBookVersion !== window.__DB0__.__fullTestBookVersion) {
    const src = window.__DB0__, tbId = ${JSON.stringify(tb.id)};
    const oldIds = new Set(db.jobs.filter(j => j.textbookId === tbId).map(j => j.id));
    const newIds = new Set(src.jobs.filter(j => j.textbookId === tbId).map(j => j.id));
    const clone = value => JSON.parse(JSON.stringify(value));
    db.textbooks = db.textbooks.filter(t => t.id !== tbId).concat(clone(src.textbooks.filter(t => t.id === tbId)));
    db.jobs = db.jobs.filter(j => !oldIds.has(j.id)).concat(clone(src.jobs.filter(j => newIds.has(j.id))));
    for (const key of ['files', 'events']) db[key] = db[key].filter(x => !oldIds.has(x.jobId)).concat(clone(src[key].filter(x => newIds.has(x.jobId))));
    db.seq = Math.max(db.seq, src.seq);
    db.__fullTestBookVersion = src.__fullTestBookVersion;
    try { localStorage.setItem(DBK, JSON.stringify(db)); } catch {}
  }
  // H0INF_REQUEST_WORDING_START
  // 저장된 진행 상태는 유지하고 수정 요청의 문구만 갱신.
  {
    const notes = ["1단원 실습 영상 링크가 열리지 않음","2단원 확인 문제 정답 수정이 반영되지 않음","교과서 페이지와 연결 위치가 다름"];
    const jobs = db.jobs.filter(j => j.textbookId === 'tb1');
    const ids = new Set(jobs.map(j => j.id));
    let changed = false;
    const clean = value => {
      if (!value || typeof value !== 'object') return;
      for (const key of Object.keys(value)) {
        if (typeof value[key] === 'string') {
          for (const note of notes) {
            const old = '테스트: ' + note;
            if (value[key].includes(old)) { value[key] = value[key].replaceAll(old, note); changed = true; }
          }
        } else clean(value[key]);
      }
    };
    for (const item of [...jobs, ...db.events.filter(e => ids.has(e.jobId))]) clean(item);
    if (changed) { try { localStorage.setItem(DBK, JSON.stringify(db)); } catch {} }
  }
  // H0INF_REQUEST_WORDING_END
  // H0INF_FULL_TEST_END
`;
html=html.replace(/  \/\/ H0INF_FULL_TEST_START[\s\S]*?  \/\/ H0INF_FULL_TEST_END\r?\n/,'');
if(!html.includes(marker))throw new Error('브라우저 테스트 저장 위치를 찾을 수 없습니다');
html=html.replace(marker,()=>migration+marker);
const view=E.derive(db,job,new Date().toISOString());
if(!view.tasks.some(t=>t.kind==='ebook_upload')||!job.targets.ebook||!job.targets.digital||!job.targets.connecting)throw new Error('전체 작업 시작 상태 확인 실패');
fs.writeFileSync(output,html);
console.log(JSON.stringify({textbook:tb.title,jobId,targets:job.targets,version:job.version,currentTasks:view.tasks.map(t=>t.kind),history:db.events.filter(e=>e.jobId===jobId).length,previousVersions:tb.versions.length,files:db.files.filter(f=>f.jobId===jobId).length}));