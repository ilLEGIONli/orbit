/** Orbit background search. Paste into a Google Apps Script project. */
const CFG = {
  sheetName: 'Orbit Jobs',
  adzunaQueries: [[1,'graphic designer'],[1,'marketing designer'],[1,'visual designer'],[2,'motion designer'],[2,'2D animator'],[3,'HR assistant'],[3,'recruitment coordinator'],[3,'staffing coordinator'],[3,'office assistant'],[3,'operations coordinator']],
  joobleQueries: [[1,'graphic designer','Poland'],[1,'grafik','Poland'],[1,'marketing designer','Poland'],[2,'motion designer','Poland'],[2,'animator 2D','Poland'],[3,'HR assistant','Szczecin'],[3,'koordynator rekrutacji','Szczecin'],[3,'asystent biura','Szczecin']],
};

function doGet(e) {
  const p = (e && e.parameter) || {};
  let result;
  try {
    if (p.refresh === '1') refreshIfDue_(false);
    result = readResult_();
    result.ready = true;
    result.needsAdzunaKey = !getSecret_('ADZUNA_APP_ID') || !getSecret_('ADZUNA_APP_KEY');
    result.needsJoobleKey = !getSecret_('JOOBLE_API_KEY');
  } catch (err) {
    result = {ready:false, jobs:[], total:0, sources:[], errors:[String(err.message || err)], needsAdzunaKey:true, needsJoobleKey:true};
  }
  const body = JSON.stringify(result).replace(/</g, '\\u003c');
  const callback = String(p.callback || '');
  if (callback && /^[A-Za-z_$][A-Za-z0-9_$]{0,80}$/.test(callback)) {
    return ContentService.createTextOutput(callback + '(' + body + ');').setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(body).setMimeType(ContentService.MimeType.JSON);
}

function installOrbit() {
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty('ORBIT_SHEET_ID');
  if (!id) {
    const ss = SpreadsheetApp.create('Orbit — вакансии');
    const sh = ss.getSheets()[0]; sh.setName(CFG.sheetName);
    sh.getRange(1,1,1,2).setValues([['updatedAt','payload']]);
    id = ss.getId(); props.setProperty('ORBIT_SHEET_ID', id);
  }
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'scheduledSearch').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('scheduledSearch').timeBased().everyDays(1).atHour(7).create();
  refreshIfDue_(true);
  Logger.log('Orbit installed. Open the spreadsheet: ' + SpreadsheetApp.openById(id).getUrl());
}

function scheduledSearch() { runSearch_(); }
function refreshIfDue_(manual) {
  const last = Number(PropertiesService.getScriptProperties().getProperty('ORBIT_LAST_SEARCH') || 0);
  if (Date.now() - last < (manual ? 30 : 22*60) * 60 * 1000) return;
  runSearch_();
}

function runSearch_() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(1000)) return;
  try {
    const errors = [];
    const jobs = [];
    const tasks = [];
    // Himalayas refreshes its catalog daily; one query for each relevant role family.
    ['designer','motion','animation','creative'].forEach(q => tasks.push({source:'Himalayas', kind:'json', priority:0,
      url:'https://himalayas.app/jobs/api/search?' + qs_({q:q,country:'PL',sort:'recent',page:'1'})}));
    tasks.push({source:'Remote OK',kind:'json',priority:0,url:'https://remoteok.com/api'});
    tasks.push({source:'Remotive',kind:'json',priority:0,url:'https://remotive.com/api/remote-jobs?limit=100'});
    ['design','sales-and-marketing'].forEach(cat => tasks.push({source:'We Work Remotely',kind:'xml',priority:0,url:'https://weworkremotely.com/categories/remote-'+cat+'-jobs.rss'}));
    const joobleKey=getSecret_('JOOBLE_API_KEY');
    if (joobleKey) {
      CFG.joobleQueries.forEach(x => tasks.push({source:'Jooble',kind:'jooble',method:'post',priority:x[0],url:'https://pl.jooble.org/api/'+encodeURIComponent(joobleKey),payload:{keywords:x[1]+(x[0]===3?'':' remote'),location:x[2],radius:x[0]===3?'26':'0',page:'1',ResultOnPage:'50',companysearch:false}}));
    } else {
      errors.push('Jooble: добавь JOOBLE_API_KEY в свойства Apps Script, чтобы искать польские сайты');
    }
    CFG.adzunaQueries.forEach(x => {
      const id=getSecret_('ADZUNA_APP_ID'), key=getSecret_('ADZUNA_APP_KEY');
      if (!id || !key || getSecret_('ADZUNA_ENABLED') !== 'true') return;
      tasks.push({source:'Adzuna',kind:'json',priority:x[0],url:'https://api.adzuna.com/v1/api/jobs/pl/search/1?'+qs_({app_id:id,app_key:key,what:x[1],where:'Szczecin',distance:'25',results_per_page:'50',max_days_old:'30',sort_by:'date','content-type':'application/json'})});
    });
    const reqs=tasks.map(t=>({url:t.url,method:t.method||'get',payload:t.payload?JSON.stringify(t.payload):undefined,contentType:t.payload?'application/json':undefined,muteHttpExceptions:true,followRedirects:true,headers:{'User-Agent':'OrbitPersonalJobSearch/1.0','Accept':t.kind==='xml'?'application/rss+xml, application/xml, text/xml':'application/json'}}));
    const responses=UrlFetchApp.fetchAll(reqs);
    responses.forEach((res,i)=>{
      const t=tasks[i];
      if(res.getResponseCode()<200||res.getResponseCode()>=300){errors.push(t.source+': HTTP '+res.getResponseCode());return;}
      try {
        if(t.kind==='xml') jobs.push.apply(jobs,parseWwr_(res.getContentText()));
        else {
          const data=JSON.parse(res.getContentText());
          if(t.source==='Himalayas') (data.jobs||[]).forEach(x=>jobs.push(mapHimalayas_(x)));
          if(t.source==='Remote OK') (Array.isArray(data)?data:[]).filter(x=>x.position).forEach(x=>jobs.push(mapRemoteOk_(x)));
          if(t.source==='Remotive') (data.jobs||[]).forEach(x=>jobs.push(mapRemotive_(x)));
          if(t.source==='Jooble') (data.jobs||[]).forEach(x=>jobs.push(mapJooble_(x,t.priority)));
          if(t.source==='Adzuna') (data.results||[]).forEach(x=>jobs.push(mapAdzuna_(x,t.priority)));
        }
      } catch(ex) { errors.push(t.source+': не удалось прочитать ответ'); }
    });
    const seen={};
    jobs.map(scoreJob_).filter(Boolean).forEach(j=>{
      const k=(j.company+' '+j.title).toLowerCase().replace(/[^a-z0-9]/g,'');
      if(!seen[k]||j.score>seen[k].score)seen[k]=j;
    });
    const list=Object.keys(seen).map(k=>seen[k]).sort((a,b)=>a.priority-b.priority||b.score-a.score).slice(0,120);
    const now=new Date().toISOString();
    const result={asOf:now,jobs:list,total:list.length,errors:Array.from(new Set(errors)),needsAdzunaKey:!getSecret_('ADZUNA_APP_ID')||!getSecret_('ADZUNA_APP_KEY'),needsJoobleKey:!getSecret_('JOOBLE_API_KEY'),sources:[
      {name:'Himalayas',active:true,credit:'Vacancies from Himalayas; availability filtered for Poland'},
      {name:'Remote OK',active:true,credit:'Public feed from Remote OK'},
      {name:'Remotive',active:true,credit:'Public feed; may be delayed by 24 hours'},
      {name:'We Work Remotely',active:true,credit:'Public RSS feeds'},
      {name:'Jooble',active:!!getSecret_('JOOBLE_API_KEY'),needsKey:!getSecret_('JOOBLE_API_KEY'),credit:'Jooble API aggregator for Polish job sites; original publisher shown when available'},
      {name:'Adzuna',active:!!(getSecret_('ADZUNA_ENABLED')==='true'&&getSecret_('ADZUNA_APP_ID')&&getSecret_('ADZUNA_APP_KEY')),needsKey:getSecret_('ADZUNA_ENABLED')!=='true',credit:'Adzuna personal-search API; disabled unless ADZUNA_ENABLED=true'}
    ]};
    saveResult_(result); PropertiesService.getScriptProperties().setProperty('ORBIT_LAST_SEARCH',String(Date.now()));
    return result;
  } finally { lock.releaseLock(); }
}

function saveResult_(result) {
  const id=PropertiesService.getScriptProperties().getProperty('ORBIT_SHEET_ID');
  if(!id) throw new Error('Сначала запусти installOrbit в Apps Script.');
  const sh=SpreadsheetApp.openById(id).getSheetByName(CFG.sheetName);
  sh.clearContents(); sh.getRange(1,1,1,2).setValues([['updatedAt','payload']]);
  const rows=result.jobs.map(j=>[result.asOf,JSON.stringify(j)]);
  if(rows.length)sh.getRange(2,1,rows.length,2).setValues(rows);
  PropertiesService.getScriptProperties().setProperty('ORBIT_META',JSON.stringify({asOf:result.asOf,total:result.total,errors:result.errors,sources:result.sources,needsAdzunaKey:result.needsAdzunaKey,needsJoobleKey:result.needsJoobleKey}));
}
function readResult_() {
  const props=PropertiesService.getScriptProperties(), id=props.getProperty('ORBIT_SHEET_ID');
  if(!id)return {ready:false,jobs:[],total:0,sources:[],errors:['Запусти installOrbit в Apps Script.']};
  const meta=JSON.parse(props.getProperty('ORBIT_META')||'{}');
  const sh=SpreadsheetApp.openById(id).getSheetByName(CFG.sheetName);
  const n=Math.max(0,sh.getLastRow()-1), jobs=n?sh.getRange(2,2,n,1).getValues().map(r=>JSON.parse(r[0])):[];
  return Object.assign({ready:true,jobs:jobs,total:jobs.length,errors:[],sources:[]},meta);
}

function mapHimalayas_(x){const slug=s=>String(s||'').toLowerCase().replace(/[^a-z0-9]+/g,'-').replace(/^-|-$/g,'');const url=x.url||'https://himalayas.app/companies/'+(x.companySlug||'')+'/jobs/'+slug(x.title);return {id:'himalayas:'+x.guid,title:x.title||'',company:x.companyName||'',location:(x.locationRestrictions||[]).length?'Remote · Poland':'Remote · Worldwide',workMode:'remote',description:clean_(x.description||x.excerpt),postedAt:x.pubDate||'',expiresAt:x.expiryDate||'',salary:salary_(x.minSalary,x.maxSalary,x.currency,x.salaryPeriod),employment:x.employmentType||'',seniority:x.seniority||[],source:'Himalayas',sourceUrl:url,applyUrl:x.applicationLink||url,sourceCredit:'Himalayas',geographyVerified:true};}
function mapRemoteOk_(x){const loc=x.location||'';return {id:'remoteok:'+x.id,title:x.position||'',company:x.company||'',location:loc||'Remote · детали не указаны',workMode:'remote',description:clean_(x.description),postedAt:x.date||'',salary:salary_(x.salary_min,x.salary_max,x.salary_currency,''),employment:'',seniority:[],source:'Remote OK',sourceUrl:x.url||'https://remoteok.com',applyUrl:x.url||'https://remoteok.com',sourceCredit:'Remote OK',geographyVerified:/poland|europe|emea|eu\b|worldwide|anywhere|global/i.test(loc+' '+x.description)};}
function mapRemotive_(x){const g=x.candidate_required_location||'';return {id:'remotive:'+x.id,title:x.title||'',company:x.company_name||'',location:'Remote · '+(g||'страна не указана'),workMode:'remote',description:clean_(x.description),postedAt:x.publication_date||'',salary:x.salary||'',employment:x.job_type||'',seniority:[],source:'Remotive',sourceUrl:x.url||'https://remotive.com',applyUrl:x.url||'https://remotive.com',sourceCredit:'Remotive',geographyVerified:/poland|europe|emea|worldwide|anywhere|global|all countries|european union|eu\b/i.test(g),geographyRestricted:!!g&&!/poland|europe|emea|worldwide|anywhere|global|all countries|european union|eu\b/i.test(g)};}
function mapAdzuna_(x,p){const loc=x.location&&x.location.display_name||'';return {id:'adzuna:'+x.id,title:x.title||'',company:x.company&&x.company.display_name||'',location:loc,workMode:'szczecin',description:clean_(x.description),postedAt:x.created||'',salary:salary_(x.salary_min,x.salary_max,'PLN','monthly'),employment:x.contract_type||'',seniority:[],source:'Adzuna',sourceUrl:x.redirect_url||'https://www.adzuna.pl',applyUrl:x.redirect_url||'https://www.adzuna.pl',sourceCredit:'Adzuna',geographyVerified:true,queryPriority:p};}
function mapJooble_(x,p){const loc=String(x.location||'Poland');const desc=clean_(x.snippet||x.description||'');const blob=(x.title||'')+' '+loc+' '+desc;const remote=/\bremote\b|zdaln|praca z domu/i.test(blob);const szczecin=/szczecin/i.test(loc);const url=x.link||'https://pl.jooble.org/';return {id:'jooble:'+url,title:x.title||'',company:x.company||'',location:remote?'Remote · '+loc:loc,workMode:remote?'remote':szczecin?'szczecin':'onsite',description:desc,postedAt:x.updated||'',salary:x.salary||'',employment:'',seniority:[],source:'Jooble',originalSource:x.source||'',sourceUrl:url,applyUrl:url,sourceCredit:'Jooble',geographyVerified:/poland|polska|remote|zdaln|szczecin/i.test(loc+' '+desc),queryPriority:p};}
function parseWwr_(xml){const doc=XmlService.parse(xml), items=doc.getRootElement().getChild('channel').getChildren('item');return items.map(it=>{const title=it.getChildText('title')||'',link=it.getChildText('link')||'',desc=clean_(it.getChildText('description')||''),parts=title.split(':');const blob=title+' '+desc,geo=/poland|europe|emea|european union|worldwide|anywhere|global|cest|cet\b/i.test(blob),restricted=/(us only|usa only|united states only|canada only|uk only|india only|australia only)/i.test(blob)&&!geo;return {id:'wwr:'+link,title:parts.length>1?parts.slice(1).join(':').trim():title,company:parts.length>1?parts[0].trim():'',location:'Remote · страну проверь',workMode:'remote',description:desc,postedAt:it.getChildText('pubDate')||'',salary:'',employment:'',seniority:[],source:'We Work Remotely',sourceUrl:link,applyUrl:link,sourceCredit:'We Work Remotely',geographyVerified:geo,geographyRestricted:restricted};});}
function scoreJob_(j) {
  const t = j.title || '';
  const d = j.description || '';
  const blob = t + ' ' + d;
  const graphic = /graphic|visual design|digital design|marketing design|creative designer|social media designer|brand designer|banner|ad creative|advertising creative|digital visual|content designer|artwork/i;
  const motion = /motion design|motion graphics|2d animation|2d animator|animator|animated video|video creative|video designer|after effects/i;
  const office = /staffing|workforce|recruitment coordinator|hr assistant|people operations|office assistant|operations coordinator|administrative coordinator|employee support|onboarding coordinator|koordynator prac|rekruta|kadry|asystent.*administracji|pracownik.*administracyjny|office coordinator/i;
  let p = j.queryPriority || 0;
  if ((p === 1 && !graphic.test(blob)) || (p === 2 && !motion.test(blob)) || (p === 3 && !office.test(blob))) return null;
  if (!p) p = motion.test(t) || (motion.test(blob) && !graphic.test(t)) ? (motion.test(blob) ? 2 : 0) : (graphic.test(blob) ? 1 : 0);
  if (!p && office.test(blob) && j.workMode === 'szczecin') p = 3;

  const level = Array.isArray(j.seniority) ? j.seniority.join(' ') : String(j.seniority || '');
  const senior = /\b(senior|sr\.?|lead|principal|head of|director|executive|manager)\b/i;
  const explicitYears = /(?:minimum|at least|required|requirement|must have|min\.?|wymagane|wymagany).{0,80}\b(?:[3-9]|[1-9]\d)\+?\s*(?:years?|yrs?|lata|lat)\b/i;
  const yearsOfExperience = /\b(?:[3-9]|[1-9]\d)\+?\s*(?:years?|yrs?|lata|lat)\s+(?:of\s+)?(?:relevant\s+)?(?:professional\s+)?experience\b/i;
  if (!p || senior.test(t) || senior.test(level) || explicitYears.test(d) || yearsOfExperience.test(d)) return null;

  // For motion roles, exclude jobs centered on 3D/VFX, Houdini/Unreal, rigging, or character animation.
  const advanced3d = /\b3d\b|\bvfx\b|houdini|unreal(?: engine)?|rigging|character animation/ig;
  const advanced3dMentions = (blob.match(advanced3d) || []).length;
  if (p === 2 && (/(\b3d\b|\bvfx\b|houdini|unreal(?: engine)?|rigging|character animation)/i.test(t) || advanced3dMentions >= 2)) return null;
  if ((p === 3 && j.workMode !== 'szczecin') || (p < 3 && !['remote','szczecin'].includes(j.workMode)) || j.geographyRestricted) return null;

  const skills = {'After Effects':/after effects|\bae\b/i,Figma:/figma/i,Photoshop:/photoshop/i,Illustrator:/illustrator/i,'Social ads':/social media|instagram|tiktok|facebook|paid social|ad creative|advertising creative/i,'2D animation':/2d animation|motion graphics|animated video|2d animator/i,'Excel / Sheets':/excel|google sheets|spreadsheet|reporting/i,'Onboarding / HR support':/onboarding|employee support|staffing|workforce|recruitment|people operations/i,Multilingual:/multilingual|ukrainian|polish|russian|english/i};
  const hits = Object.keys(skills).filter(k => skills[k].test(blob));
  const roleRegex = p === 1 ? graphic : p === 2 ? motion : office;
  const roleHits = (blob.match(new RegExp(roleRegex.source, 'gi')) || []).length;
  let score = Math.min(96, 42 + Math.min(26, roleHits * 7) + Math.min(24, hits.length * 4) + (/junior|entry[- ]level|mid[- ]level|junior\+|mid/i.test(t + ' ' + level) ? 8 : 0));
  if (p < 3 && !j.geographyVerified) score = Math.max(40, score - 18);
  const gaps = [];
  if (p === 1 && !/indesign|print|dtp/i.test(blob)) gaps.push('печатная подготовка / InDesign в объявлении неясны');
  if (p === 2 && !/after effects/i.test(blob)) gaps.push('After Effects не упомянут в объявлении');
  if (p < 3 && !j.geographyVerified) gaps.push('проверь, что работодатель нанимает из Польши');
  j.priority = p;
  j.score = score;
  j.matchedSkills = hits.slice(0, 5);
  j.gaps = gaps;
  j.tags = [level, j.employment, j.location].filter(Boolean);
  j.status = 'В активной ленте источника';
  j.fit = (p === 1 ? 'Графические и рекламные обязанности совпадают с опытом в digital-креативах и соцсетях' : p === 2 ? 'Motion/2D обязанности совпадают с опытом в After Effects и анимированных рекламных материалах' : 'Координационные обязанности могут совпасть с поддержкой сотрудников, онбордингом и отчётностью') + (hits.length ? '. В описании встречаются: ' + hits.slice(0, 4).join(', ') : '') + (gaps.length ? '. ' + gaps.join('; ') : '') + '. Оценка по тексту объявления — ориентир.';
  return j;
}
function getSecret_(key){return PropertiesService.getScriptProperties().getProperty(key)||'';}
function qs_(o){return Object.keys(o).map(k=>encodeURIComponent(k)+'='+encodeURIComponent(o[k])).join('&');}
function clean_(s){return String(s||'').replace(/<[^>]*>/g,' ').replace(/&nbsp;/gi,' ').replace(/&amp;/gi,'&').replace(/&#39;|&apos;/gi,"'").replace(/&quot;/gi,'"').replace(/&lt;/gi,'<').replace(/&gt;/gi,'>').replace(/\s+/g,' ').trim();}
function salary_(a,b,c,p){if(a==null&&b==null)return '';return (a||'—')+'–'+(b||'—')+' '+(c||'')+(p?' / '+p:'');}
