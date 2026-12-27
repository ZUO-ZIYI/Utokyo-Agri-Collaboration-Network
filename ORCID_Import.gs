/**
 * Standalone ORCID importer. Only orcid-* tabs are used.
 * Run initializeOrcid, then fill orcid-link and english-name in orcid-test.
 * Run updateOrcidData until remaining is zero. Review orcid-import_log.
 * The original publication-v1.4 analysis reads different sheet names.
 * Optional Script property ORCID_READ_PUBLIC_TOKEN: /read-public bearer token.
 */
var ORCID_BATCH_SIZE_ = 30;
var ORCID_PAPER_TYPES_ = ['journal-article','conference-paper','review','research-article'];
var ORCID_ROSTER_ = ['orcid-link','english-name'];
function orcidSheetName_(name) { return 'orcid-' + name; }
var ORCID_FIELDS_ = {
  profiles: ['public_name','given_names','family_name','profile_url','biography'],
  research_interests: ['keyword'],
  research_experience: ['organization','department','role','start_date','end_date','city','country'],
  education: ['organization','department','role','start_date','end_date','city','country'],
  awards: ['organization','department','role','start_date','end_date','city','country'],
  association_memberships: ['organization','department','role','start_date','end_date','city','country'],
  research_projects: ['project_title','funding_body','funding_type','start_date','end_date','external_ids'],
  published_papers: ['@id','paper_title.en','paper_title.ja','identifiers.doi','publication_date',
    'publication_name.en','publication_name.ja','published_paper_type','display','orcid_work_type','identifiers.pm_id'],
  misc: ['@id','title','work_type','publication_date','identifiers.doi','journal'],
  import_log: ['status','papers','other_works','message']
};

function orcidImportText_(v) {return v === null || v === undefined ? '' : String(v).trim();}

function orcidImportDoi_(value) {
  var doi=orcidImportText_(value).replace(/^doi\s*:\s*/i,'').replace(/^https?:\/\/(?:dx\.)?doi\.org\//i,'');
  return /^10\.\d{4,9}\/[^\s]+$/i.test(doi) ? doi.toLowerCase() : '';
}

function orcidImportColumns_(headers) {
  var columns=Object.create(null);
  headers.forEach(function(h,i){h=orcidImportText_(h).replace(/^\uFEFF/,'');if(h){
    if(columns[h]!==undefined)throw Error('Duplicate source header: '+h);columns[h]=i;
  }});
  return columns;
}

function orcidImportOrcid_(value) {
  var match=/^(?:https?:\/\/(?:www\.)?orcid\.org\/)?(\d{4}-\d{4}-\d{4}-\d{3}[\dX])$/i.exec(orcidImportText_(value));
  if(!match)return '';
  var id=match[1].toUpperCase(),digits=id.replace(/-/g,''),total=0;
  for(var i=0;i<15;i++)total=(total+Number(digits.charAt(i)))*2;
  var check=(12-total%11)%11;
  return digits.charAt(15)===(check===10?'X':String(check))?'https://orcid.org/'+id:'';
}

function orcidImportSafeCell_(value) {
  var text=orcidImportText_(value);
  if(text.length>44000) throw Error('ORCID cell exceeds the supported length.');
  return /^[=+@-]/.test(text) ? "'"+text : text;
}

function orcidImportValidate_(sheet,headers) {
  if(!sheet || !sheet.getLastRow()) return;
  var existing=sheet.getRange(1,1,1,sheet.getLastColumn()).getValues()[0];
  if(existing.length!==headers.length || headers.some(function(h,i){return h!==existing[i];}))
    throw Error('Unexpected headers in '+sheet.getName()+'. Check the output headers before retrying.');
}

function orcidBareId_(value) {
  var url=orcidImportOrcid_(orcidImportText_(value).replace(/\/$/,''));
  return url ? url.split('/').pop() : '';
}

function orcidRosterColumns_(headers) {
  var columns=orcidImportColumns_(headers);
  ORCID_ROSTER_.forEach(function(field){
    if(columns[field]===undefined) throw Error('orcid-test: missing header '+field+' in row 1.');
  });
  return columns;
}

function orcidMembers_(sheet) {
  var range=sheet.getDataRange(), rows=range.getValues(), columns=orcidRosterColumns_(rows[0]);
  var links=range.getRichTextValues(), idIndex=columns['orcid-link'];
  var members=[], seen=new Set();
  rows.slice(1).forEach(function(row,i){
    var line=i+2, name=orcidImportText_(row[columns['english-name']]);
    var raw=orcidImportText_(row[idIndex]), rich=links[i+1][idIndex];
    var url=orcidImportText_(rich && rich.getLinkUrl());
    if(!raw && !url && !name) return;
    var id=orcidBareId_(url || raw), visibleId=orcidBareId_(raw);
    var reason='';
    if(!raw && !url) reason='empty orcid-link';
    else if(!id) reason=url ? 'invalid hyperlink target' : 'invalid ORCID text or checksum';
    else if(visibleId && visibleId!==id) reason='displayed ORCID differs from hyperlink';
    else if(!name) reason='missing english-name';
    else if(seen.has(id)) reason='duplicate ORCID (first valid row retained)';
    if(reason){
      Logger.log('Skipped orcid-test row '+line+': '+reason+'.');
      return;
    }
    seen.add(id);
    members.push({id:id,name:name});
  });
  return members;
}

function orcidEnsureRoster_(ss) {
  var name=orcidSheetName_('test');
  var sheet=ss.getSheetByName(name) || ss.insertSheet(name);
  if(sheet.getLastRow()){
    orcidRosterColumns_(sheet.getRange(1,1,1,sheet.getLastColumn()).getValues()[0]);
  } else {
    sheet.getRange(1,1,1,2).setValues([ORCID_ROSTER_]).setFontWeight('bold').setBackground('#dcefe9');
    sheet.setFrozenRows(1);
    sheet.setColumnWidth(1,330);
    sheet.setColumnWidth(2,230);
  }
  return sheet;
}

function orcidHeaders_(name) {
  return ['researcher_id','researcher_name','record_key','orcid_put_code','last_sync','orcid'].concat(ORCID_FIELDS_[name]);
}

function orcidEnsureTables_(ss) {
  Object.keys(ORCID_FIELDS_).forEach(function(name){
    orcidImportValidate_(ss.getSheetByName(orcidSheetName_(name)),orcidHeaders_(name));
  });
  Object.keys(ORCID_FIELDS_).forEach(function(name){
    var sheet=ss.getSheetByName(orcidSheetName_(name)) || ss.insertSheet(orcidSheetName_(name));
    if(sheet.getLastRow()) return;
    var headers=orcidHeaders_(name);
    sheet.getRange(1,1,1,headers.length).setValues([headers]).setFontWeight('bold').setBackground('#dcefe9');
    sheet.setFrozenRows(1);
    sheet.setColumnWidths(1,headers.length,170);
    sheet.setColumnWidth(3,300);
    sheet.setColumnWidth(6,280);
  });
}

function initializeOrcid() {
  var lock=LockService.getScriptLock();
  lock.waitLock(1000);
  try {
    var ss=SpreadsheetApp.getActiveSpreadsheet();
    orcidEnsureTables_(ss);
    orcidEnsureRoster_(ss);
    ss.toast('Fill orcid-link and english-name in orcid-test, then run updateOrcidData.');
  } finally { lock.releaseLock(); }
}

function orcidValue_(field) {
  return orcidImportText_(field && typeof field==='object' ? field.value : field);
}

function orcidDate_(date) {
  if(!date || !orcidValue_(date.year)) return '';
  var parts=[orcidValue_(date.year)];
  if(orcidValue_(date.month)){
    parts.push(orcidValue_(date.month).padStart(2,'0'));
    if(orcidValue_(date.day)) parts.push(orcidValue_(date.day).padStart(2,'0'));
  }
  return parts.join('-');
}

function orcidExternalIds_(item) {
  return ((item['external-ids'] || {})['external-id'] || []).filter(function(entry){
    return !entry['external-id-relationship'] || entry['external-id-relationship']==='self';
  });
}

function orcidPreferred_(list) {
  if(!Array.isArray(list) || !list.length) throw Error('Missing group summaries.');
  return list.reduce(function(best,item){
    return Number(item['display-index'] || 0)>Number(best['display-index'] || 0) ? item : best;
  });
}

function orcidPublicRecord_(member,token) {
  var headers={Accept:'application/vnd.orcid+json'};
  if(token) headers.Authorization='Bearer '+token;
  var response=UrlFetchApp.fetch('https://pub.orcid.org/v3.0/'+member.id+'/record',
    {method:'get',headers:headers,muteHttpExceptions:true,followRedirects:false});
  var status=response.getResponseCode();
  if(status!==200){
    var error=Error('ORCID HTTP '+status);
    error.stopBatch=[401,403,429,503].indexOf(status)>=0;
    throw error;
  }
  var record=JSON.parse(response.getContentText());
  if(!record || (record['orcid-identifier'] || {}).path!==member.id ||
      !record.person || !record['activities-summary'] || !record['activities-summary'].works ||
      !Array.isArray(record['activities-summary'].works.group))
    throw Error('Invalid, incomplete or mismatched ORCID record.');
  return record;
}

function orcidRows_(member,record,stamp) {
  var rows={}, person=record.person, activity=record['activities-summary'];
  var profile='https://orcid.org/'+member.id;
  Object.keys(ORCID_FIELDS_).forEach(function(name){rows[name]=[];});
  function add(name,item,fields) {
    var code=orcidImportText_(item['put-code']);
    var key=[member.id,name,code || String(rows[name].length+1)].join('|');
    rows[name].push([member.id,member.name,key,code,stamp,member.id].concat(fields));
  }
  var name=person.name || {}, given=orcidValue_(name['given-names']), family=orcidValue_(name['family-name']);
  add('profiles',{},[orcidValue_(name['credit-name']) || (given+' '+family).trim(),
    given,family,profile,orcidImportText_((person.biography || {}).content)]);
  ((person.keywords || {}).keyword || []).forEach(function(keyword){
    add('research_interests',keyword,[orcidValue_(keyword.content)]);
  });
  var sections=[
    ['employments','employment-summary','research_experience'],
    ['educations','education-summary','education'],
    ['distinctions','distinction-summary','awards'],
    ['memberships','membership-summary','association_memberships']
  ];
  sections.forEach(function(section){
    var data=activity[section[0]] || {};
    (data['affiliation-group'] || []).forEach(function(group){
      var items=(group.summaries || []).map(function(summary){return summary[section[1]];}).filter(Boolean);
      var item=orcidPreferred_(items), org=item.organization || {}, address=org.address || {};
      add(section[2],item,[org.name,item['department-name'],item['role-title'],
        orcidDate_(item['start-date']),orcidDate_(item['end-date']),address.city,address.country]);
    });
  });
  ((activity.fundings || {}).group || []).forEach(function(group){
    var item=orcidPreferred_(group['funding-summary']);
    add('research_projects',item,[orcidValue_((item.title || {}).title),(item.organization || {}).name,
      item.type,orcidDate_(item['start-date']),orcidDate_(item['end-date']),JSON.stringify(orcidExternalIds_(item))]);
  });
  activity.works.group.forEach(function(group){
    var items=group['work-summary'], work=orcidPreferred_(items);
    if(!work['put-code'] || !work.type) throw Error('Incomplete ORCID work summary.');
    var url=profile+'/work/'+work['put-code'], title=orcidValue_((work.title || {}).title);
    var journal=orcidValue_(work['journal-title']), date=orcidDate_(work['publication-date']);
    var dois=new Set(),pmids=new Set();
    [group].concat(items).forEach(function(item){
      orcidExternalIds_(item).forEach(function(entry){
        var type=orcidImportText_(entry['external-id-type']).toLowerCase();
        var value=orcidImportText_(entry['external-id-value']);
        var doi=type==='doi' && orcidImportDoi_(value);
        if(doi) dois.add(doi);
        if(type==='pmid' && /^\d+$/.test(value)) pmids.add(value);
      });
    });
    var doiJson=JSON.stringify(Array.from(dois));
    if(ORCID_PAPER_TYPES_.indexOf(work.type)<0){
      add('misc',work,[url,title,work.type,date,doiJson,journal]);
      return;
    }
    var japanese=/[\u3040-\u30ff]/.test(title) || work['language-code']==='ja';
    var type=work.type==='journal-article' ? 'scientific_journal' : work.type;
    add('published_papers',work,[url,japanese?'':title,japanese?title:'',doiJson,date,
      journal,'',type,'disclosed',work.type,JSON.stringify(Array.from(pmids))]);
  });
  return rows;
}

function orcidStateKey_(ss) {
  return 'ORCID_NAMESPACED_IMPORT_'+ss.getId();
}

// Refresh only successful members. A failed lookup keeps that member's last good rows.
function orcidWriteBatch_(ss,results) {
  var updates=[];
  Object.keys(ORCID_FIELDS_).forEach(function(name){
    var sheet=ss.getSheetByName(orcidSheetName_(name)), headers=orcidHeaders_(name);
    orcidImportValidate_(sheet,headers);
    var oldSize=sheet.getLastRow()-1;
    var old=oldSize ? sheet.getRange(2,1,oldSize,headers.length).getValues() : [];
    var rows=old.filter(function(row){
      var item=results.get(row[5]);
      return !item || (!item.rows && name!=='import_log');
    });
    results.forEach(function(item){
      if(name==='import_log') rows.push(item.log);
      else if(item.rows) item.rows[name].forEach(function(row){rows.push(row);});
    });
    var values=rows.map(function(row){
      if(row.length!==headers.length) throw Error('Column mismatch in '+name);
      return row.map(orcidImportSafeCell_);
    });
    // Write trailing blanks in the same request when a public record shrinks.
    while(values.length<oldSize) values.push(Array(headers.length).fill(''));
    if(values.length) updates.push({sheet:sheet,values:values,width:headers.length});
  });
  updates.forEach(function(update){
    var sheet=update.sheet, count=update.values.length;
    if(sheet.getMaxRows()<count+1) sheet.insertRowsAfter(sheet.getMaxRows(),count+1-sheet.getMaxRows());
    sheet.getRange(2,1,count,update.width).setNumberFormat('@').setValues(update.values);
  });
  SpreadsheetApp.flush();
}

function updateOrcidData() {
  var lock=LockService.getScriptLock();
  lock.waitLock(1000);
  try {
    var ss=SpreadsheetApp.getActiveSpreadsheet(), props=PropertiesService.getScriptProperties();
    orcidEnsureTables_(ss);
    var members=orcidMembers_(orcidEnsureRoster_(ss));
    if(!members.length){
      ss.toast('No valid entries in orcid-test. Check the execution log.','ORCID',8);
      return {processed:0,failed:0,remaining:0,stopped:false};
    }
    var key=orcidStateKey_(ss), state=JSON.parse(props.getProperty(key) || '{}');
    var signature=Utilities.base64EncodeWebSafe(Utilities.computeDigest(
      Utilities.DigestAlgorithm.SHA_256,JSON.stringify(members),Utilities.Charset.UTF_8));
    var start=state.signature===signature ? state.next : 0;
    var token=orcidImportText_(props.getProperty('ORCID_READ_PUBLIC_TOKEN'));
    var began=Date.now(), results=new Map(), next=start, errors=0, stopped=false;
    for(;next<members.length && results.size<ORCID_BATCH_SIZE_ && Date.now()-began<160000;next++){
      var member=members[next], stamp=new Date().toISOString(), rows=null, message='';
      try {
        if(results.size) Utilities.sleep(200);
        var record=orcidPublicRecord_(member,token);
        rows=orcidRows_(member,record,stamp);
      } catch(error) {
        errors++;
        message=String(error.message || error).slice(0,240);
        stopped=!!error.stopBatch;
      }
      var log=[member.id,member.name,member.id+'|log','',stamp,member.id,rows?'OK':'ERROR',
        rows ? rows.published_papers.length : '',rows ? rows.misc.length : '',message];
      results.set(member.id,{rows:rows,log:log});
      if(stopped) break;
    }
    // Persist the starting position before any write. An interrupted batch can be replayed.
    props.setProperty(key,JSON.stringify({signature:signature,next:start}));
    orcidWriteBatch_(ss,results);
    if(next<members.length) props.setProperty(key,JSON.stringify({signature:signature,next:next}));
    else props.deleteProperty(key);
    var report={processed:results.size,failed:errors,remaining:members.length-next,stopped:stopped};
    var action=stopped ? 'Service paused. Check orcid-import_log and retry later.' :
      report.remaining ? 'Run updateOrcidData again.' : 'Cycle complete. Review orcid-import_log before analysis.';
    ss.toast('Batch errors: '+errors+'. Remaining: '+report.remaining+'. '+action,'ORCID',12);
    Logger.log(JSON.stringify(report));
    return report;
  } finally { lock.releaseLock(); }
}
