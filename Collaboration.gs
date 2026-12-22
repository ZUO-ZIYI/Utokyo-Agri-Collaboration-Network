/**
 * publication-v1.4 | UTokyo Agricultural Collaboration Network
 * Add this file beside Code.gs in the SAME spreadsheet-bound Apps Script project.
 * Run updateOverseasCollaborations manually after importing researchmap papers.
 * JIRCAS and JICA reports count author affiliations, funder records and their DOI union.
 *
 * Scope: the current calendar year through the run date and four preceding years by default. Affiliations are REPORTED
 * FOR THAT PAPER. Japanese affiliations are excluded from the overseas coauthor metrics only.
 * Missing/unresolved affiliations go to Collaboration_Checks, not the results.
 * OVERSEAS_REPORTED describes available metadata, not proof of all appointments
 * or physical residence. No affiliation inference by name, nationality or Gemini.
 * APIs: Crossref and OpenAlex (authors and funders), PubMed (paper metadata), ROR v2 (institutions).
 * Optional: set OPENALEX_API_KEY in Apps Script Project Settings > Script properties.
 */
var ARC_COLLAB_CONFIG = {
  memberSheet: 'test',
  paperSheet: 'published_papers',
  resultSheet: 'Collaboration',
  checkSheet: 'Collaboration_Checks',
  summarySheet: 'Collaboration_Summary',
  collaboratorSheet: 'Collaboration_By_Collaborator',
  countrySheet: 'Collaboration_By_Country',
  institutionSheet: 'Collaboration_By_Institution',
  sharedCollaboratorSheet: 'Collaboration_Shared_Collaborators',
  targetInstitutionSheet: 'Collaboration_Target_Institutions',
  targetEvidenceSheet: 'Collaboration_Target_Evidence',
  cacheSheet: '_Collaboration_Cache',
  years: 5,
  memberIds: [], // Empty = all members. Optional researchmap IDs, preserving case.
  memberNameAliases: {}, // Optional {researchmap_id: ['Full English Name']}.
  contactEmail: '', // Optional real contact address for Crossref's polite pool.
  maxCrossrefRequests: 20,
  maxRorRequests: 22,
  enablePubMed: true,
  maxPubMedRequests: 40, // ESearch and EFetch share this per-run budget.
  enableOpenAlex: true,
  maxOpenAlexRequests: 20,
  openAlexIntervalMilliseconds: 350,
  maxRunMilliseconds: 210000,
  crossrefIntervalMilliseconds: 1100,
  rorIntervalMilliseconds: 6500,
  pubmedIntervalMilliseconds: 1100,
  successfulCacheDays: 90,
  failedCacheHours: 24
};

var ARC_COLLAB_RESULT_HEADERS_ = [
  'Researcher','researchmap ID','Overseas Coauthor','ORCID','Institution / University',
  'Country / Region','Country Code','Original Affiliation','ROR','Publication Date',
  'Paper Title','Journal','DOI','Paper URL','Assessment Basis','Review Status',
  'Metadata Retrieved At','Author Position'
];
// H-N move to C-I; the original C-G move to J-N. Internal paper logic is unchanged.
var ARC_COLLAB_RESULT_COLUMN_ORDER_ = [0,1,7,8,9,10,11,12,13,2,3,4,5,6,14,15,16,17];
var ARC_COLLAB_CHECK_HEADERS_ = [
  'Researcher','researchmap ID','Publication Date','Paper Title','DOI','Author','ORCID',
  'Status','Notes','Original Affiliations','Source URL','Metadata Retrieved At'
];
var ARC_COLLAB_LEGACY_RESULT_HEADERS_ = [
  '名单内研究者','researchmap ID','发表日期','论文标题','期刊','DOI','论文链接',
  '海外合作者','ORCID','机构／大学','国家／地区','国家代码','机构原文','ROR',
  '判定依据','核验状态','资料查询时间','论文作者序号'
];
var ARC_COLLAB_LEGACY_CHECK_HEADERS_ = [
  '名单内研究者','researchmap ID','发表日期','论文标题','DOI','作者','ORCID',
  '状态','说明','作者机构原文','查询来源','资料查询时间'
];
var ARC_COLLAB_CACHE_HEADERS_ = [
  'kind','key','status','fetched_at','next_retry_at','data_json','last_error','last_attempt_at'
];
var ARC_COLLAB_PENDING_INSTITUTION_ = 'Institution pending verification';

/** Entry point. Main results are incremental: retain existing rows, insert missing keys only. */
function updateOverseasCollaborations() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(1000)) throw Error('Another script is running. Please try again after it finishes.');
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!ss) throw Error('Open this script from its Google Sheet: Extensions > Apps Script.');
    var cfg = ARC_COLLAB_CONFIG, input = arcCollabInput_(ss, cfg);
    arcCollabValidateOutput_(ss.getSheetByName(cfg.summarySheet),arcCollabSummaryHeaders_(input.years),
      arcCollabIsSummaryLayout_);
    arcCollabValidateOutput_(ss.getSheetByName(cfg.collaboratorSheet),ARC_COLLAB_COLLABORATOR_HEADERS_,
      ARC_COLLAB_PREVIOUS_COLLABORATOR_HEADERS_);
    arcCollabValidateOutput_(ss.getSheetByName(cfg.countrySheet),ARC_COLLAB_COUNTRY_HEADERS_);
    arcCollabValidateOutput_(ss.getSheetByName(cfg.institutionSheet),ARC_COLLAB_INSTITUTION_HEADERS_);
    arcCollabValidateOutput_(ss.getSheetByName(cfg.sharedCollaboratorSheet),ARC_COLLAB_SHARED_HEADERS_);
    arcCollabValidateOutput_(ss.getSheetByName(cfg.targetInstitutionSheet),arcCollabTargetHeaders_(input.years),
      arcCollabIsTargetLayout_);
    arcCollabValidateOutput_(ss.getSheetByName(cfg.targetEvidenceSheet),ARC_COLLAB_TARGET_EVIDENCE_HEADERS_,
      ARC_COLLAB_PREVIOUS_TARGET_EVIDENCE_HEADERS_);
    arcCollabPrepareLayouts_(ss,cfg);
    var ctx = arcCollabContext_(ss, cfg), results = [], checks = input.checks.slice();
    var correctionDois=new Set(input.correctionDois), targetPapers=[];
    input.jobs.forEach(function(job) {
      var metadata = arcCollabEnrichedPaper_(job,ctx);
      job.sourceUrls=metadata.sourceUrls||[];
      (metadata.notices||[]).forEach(function(notice){
        checks.push(arcCollabCheck_(job,null,notice.status,notice.reason,'',metadata.fetchedAt));
      });
      if(metadata.skipCorrection){
        correctionDois.add(job.doi);
        ctx.savedRows.forEach(function(row,i){
          if(row[1]===job.member.id&&arcCollabDoi_(row[12])===job.doi)ctx.savedReviewRows[i+2]=true;
        });
        return;
      }
      targetPapers.push({job:job,metadata:metadata});
      if (!metadata.data) {
        checks.push(arcCollabCheck_(job,null,metadata.status,metadata.error || 'Run again to continue pending queries.','',metadata.fetchedAt));
        return;
      }
      var paper = metadata.data;
      if (!paper.authors.length) {
        checks.push(arcCollabCheck_(job,null,'NO_AUTHORS','No author list is available from the queried metadata sources.','',metadata.fetchedAt));
        return;
      }
      paper.authors.forEach(function(author, index) {
        var rosterMatch = input.memberNames[arcCollabPersonKey_(author.name)];
        if (rosterMatch) {
          checks.push(arcCollabCheck_(job,author,'ROSTER_NAME_MATCH',
            'Name matches a listed member; excluded pending identity verification.',arcCollabRawAffiliations_(author),metadata.fetchedAt));
          return;
        }
        var assessed = arcCollabAuthor_(author,ctx);
        if(cfg.enableOpenAlex&&!assessed.countryConflict&&/^(?:MISSING_AFFILIATIONS|AFFILIATION_REVIEW)$/.test(assessed.status)){
          var supplemental=arcCollabOpenAlexFallback_(job,paper,author,ctx);
          if(assessed.status==='MISSING_AFFILIATIONS'||/^(?:OVERSEAS_REPORTED|EXCLUDED_JAPAN)$/.test(supplemental.status))
            assessed=supplemental;
        }
        var evidenceAuthor=assessed.sourceUrl?Object.assign({},author,{
          sourceUrls:arcCollabUnique_((author.sourceUrls||job.sourceUrls).concat(assessed.sourceUrl))
        }):author;
        var evidenceDate=assessed.fetchedAt||metadata.fetchedAt;
        if (assessed.status !== 'OVERSEAS_REPORTED') {
          checks.push(arcCollabCheck_(job,evidenceAuthor,assessed.status,assessed.reason,
            assessed.raw||arcCollabRawAffiliations_(author),evidenceDate));
          var historicalIssue=assessed.status==='EXCLUDED_JAPAN'||
            /PUBMED_(?:AUTHOR_MATCH|AUTHOR_LIST|CORRECTION|AUTHOR|COLLECTIVE_AUTHOR)_REVIEW/.test(author.reviewStatus||'');
          var savedMatch=false;
          if(historicalIssue)ctx.savedRows.forEach(function(row,i){
            if(arcCollabSavedAuthor_(row,job,author)){
               savedMatch=true;
               ctx.savedReviewRows[i+2]=assessed.sourceUrl?'REVIEW_REQUIRED_OPENALEX':true;
             }
          });
          if(savedMatch)
            checks.push(arcCollabCheck_(job,evidenceAuthor,'SAVED_RESULT_REVIEW',
              'A saved result has new exclusion/review evidence. Its historical cells were retained; verify it before reuse.',
              assessed.raw||arcCollabRawAffiliations_(author),evidenceDate));
          return;
        }
        var pendingInstitutions=assessed.affiliations.filter(function(affiliation){
          return affiliation.name===ARC_COLLAB_PENDING_INSTITUTION_;
        });
        if(pendingInstitutions.length){
          checks.push(arcCollabCheck_(job,evidenceAuthor,'INSTITUTION_NAME_REVIEW',
            'Overseas affiliation counted. The country is known; the institution name requires verification.',
            arcCollabUnique_(pendingInstitutions.map(function(item){return item.raw;})).join('\n'),evidenceDate));
        }
        assessed.affiliations.forEach(function(affiliation) {
          var basis=affiliation.method.indexOf('OPENALEX')===0?'OpenAlex authorship affiliation; '+assessed.sourceUrl:
            'Paper-reported affiliations; '+(assessed.metadataSources||author.metadataSources||['Crossref']).join(' + ')+' + '+
              (affiliation.method.indexOf('PAPER_ADDRESS_COUNTRY')===0?'Country explicitly stated in paper address':'ROR');
          if(affiliation.name===ARC_COLLAB_PENDING_INSTITUTION_)basis+='; institution name pending verification';
          else if(/COUNTRY_ONLY$/.test(affiliation.method))basis+='; institution text as reported';
          results.push({memberOrder:job.memberOrder, date:job.dateSort, doi:job.doi, author:index,
            values:[job.member.name,job.member.id,job.date,job.title || paper.title,job.journal || paper.journal,
              job.doi,'https://doi.org/'+job.doi,author.name,author.orcid,affiliation.name,
              affiliation.country,affiliation.code,affiliation.raw,affiliation.ror,
              basis,
              metadata.stale || assessed.stale ? 'OVERSEAS_REPORTED_STALE' : 'OVERSEAS_REPORTED',
              evidenceDate,index+1]});
        });
      });
    });
    results.sort(function(a,b) {
      return a.memberOrder-b.memberOrder || b.date.localeCompare(a.date) || a.doi.localeCompare(b.doi) ||
        a.author-b.author || String(a.values[9]).localeCompare(String(b.values[9]));
    });
    var memberOrder = {};
    input.members.forEach(function(m,i){memberOrder[m.id]=i;});
    var targets=arcCollabTargetAnalysis_(input,targetPapers,correctionDois,ctx,checks);
    arcCollabSaveCache_(ctx);
    var savedReviewCount=arcCollabMarkSavedReviews_(ss,cfg,ctx);
    var added=arcCollabAppendResults_(ss,cfg,results.map(function(r){
      return ARC_COLLAB_RESULT_COLUMN_ORDER_.map(function(index){return r.values[index];});
    }),memberOrder,
      'Current analysis period: '+input.cutoff+' through '+input.today+'. Existing records are retained; '+
      'Only missing records are inserted. When an address confirms the country but the institution name is unresolved, '+
      'a country-only row retains the original affiliation text. '+
      'OVERSEAS_REPORTED describes paper-reported affiliations, not unreported appointments or residence.');
    arcCollabWriteMetrics_(ss,cfg,input,added.rows,correctionDois,ctx.cache);
    arcCollabWrite_(ss,cfg.targetInstitutionSheet,arcCollabTargetHeaders_(input.years),targets.summary,
      'Each DOI counts once per researcher and institution in each category. Affiliation uses coauthor addresses. ' +
      'Funding uses Crossref and OpenAlex funder records. Combined counts the union of the two DOI sets. ' +
      'Unique Coauthors uses affiliation matches only, including provisional name matches. ' +
      'Coverage columns count paper DOIs across both targets and are repeated on their two rows. ' +
      'Zero means no match in the available evidence. See Collaboration_Target_Evidence for the matches.',
      arcCollabIsTargetLayout_);
    arcCollabWrite_(ss,cfg.targetEvidenceSheet,ARC_COLLAB_TARGET_EVIDENCE_HEADERS_,targets.evidence,
      'Affiliation rows identify individual coauthors. Funding rows combine sources for a paper and institution. ' +
      'Use the summary for distinct DOI counts.',ARC_COLLAB_PREVIOUS_TARGET_EVIDENCE_HEADERS_);
    checks=arcCollabUniqueChecks_(checks);
    var perMember=input.members.map(function(member){
      var records=checks.filter(function(row){return row[1]===member.id;}),counts={};
      records.forEach(function(row){counts[row[7]]=(counts[row[7]]||0)+1;});
      var summary={name:member.name,id:member.id,papers:input.jobs.filter(function(j){return j.member.id===member.id;}).length,
        addedRows:added.byMember[member.id]||0,totalRows:added.totals[member.id]||0,
        pending:records.filter(function(row){return /PENDING/.test(row[7]);}).length,
        excludedJapan:counts.EXCLUDED_JAPAN||0,missingAffiliations:counts.MISSING_AFFILIATIONS||0,
        affiliationReview:counts.AFFILIATION_REVIEW||0,institutionNameReview:counts.INSTITUTION_NAME_REVIEW||0};
      checks.push(arcCollabCheck_({member:member,date:'',title:'',doi:''},null,'RESEARCHER_SUMMARY',
        'Papers in scope: '+summary.papers+'; new result rows: '+summary.addedRows+
        '; saved result rows: '+summary.totalRows+'; pending: '+summary.pending+
        '; excluded Japanese-affiliated author records: '+summary.excludedJapan+
        '; missing affiliations: '+summary.missingAffiliations+'; affiliation review: '+summary.affiliationReview+
        '; counted with institution names pending: '+summary.institutionNameReview+
        '. Zero new rows can mean no confirmed overseas affiliations, not an execution failure.','',new Date().toISOString()));
      return summary;
    });
    checks.sort(function(a,b) {
      return (memberOrder[a[1]] || 0)-(memberOrder[b[1]] || 0) ||
        String(b[2]).localeCompare(String(a[2])) || String(a[4]).localeCompare(String(b[4])) || String(a[5]).localeCompare(String(b[5]));
    });
    arcCollabWrite_(ss,cfg.checkSheet,ARC_COLLAB_CHECK_HEADERS_,checks,
      'Current diagnostics (not an append-only history); one RESEARCHER_SUMMARY per member. '+
      'Japanese-affiliated exclusions, missing affiliations and pending requests are not overseas results. '+
      'If PENDING appears, rerun updateOverseasCollaborations; completed queries are cached. '+
      'INSTITUTION_NAME_REVIEW records already count because the reported countries are known.');
    var report = {members:input.members.length,papers:input.jobs.length,institutionRows:added.total,
      existingRows:added.existing,addedRows:added.added,savedRowsFlaggedForReview:savedReviewCount,perMember:perMember,
      targetEvidenceRows:targets.evidence.length,checkRows:checks.length,crossrefRequests:ctx.count.CROSSREF,rorRequests:ctx.count.ROR,pubmedRequests:ctx.count.PUBMED,openAlexRequests:ctx.count.OPENALEX,
      from:input.cutoff,to:input.today,
      pending:checks.filter(function(r){return /PENDING/.test(r[7]);}).length};
    Logger.log(JSON.stringify(report));
    ss.toast('New rows: '+report.addedRows+'; saved overseas rows: '+report.institutionRows+'; checks: '+report.checkRows+
      '; pending: '+report.pending+'. See Collaboration_Summary for metrics.','Coauthor analysis',10);
    return report;
  } finally {lock.releaseLock();}
}

/** Reads input only. Does not call external APIs or change existing sheets. */
function checkOverseasCollaborationInput() {
  var ss=SpreadsheetApp.getActiveSpreadsheet(),input=arcCollabInput_(ss,ARC_COLLAB_CONFIG);
  var report={members:input.members.map(function(m){return {name:m.name,id:m.id};}),
    eligiblePaperMemberPairs:input.jobs.length,inputChecks:input.checks.length,from:input.cutoff,to:input.today};
  Logger.log(JSON.stringify(report));
  return report;
}

function arcCollabText_(v) {return v === null || v === undefined ? '' : String(v).trim();}
function arcCollabUnique_(values) {
  var seen=Object.create(null);
  return values.filter(function(v){if(!v || seen[v])return false;seen[v]=true;return true;});
}
function arcCollabPersonKey_(name) {
  return arcCollabText_(name).normalize('NFKC').toLowerCase().replace(/[.,]/g,' ').replace(/\s+/g,' ').trim();
}
function arcCollabDoi_(value) {
  var doi=arcCollabText_(value).replace(/^doi\s*:\s*/i,'').replace(/^https?:\/\/(?:dx\.)?doi\.org\//i,'');
  return /^10\.\d{4,9}\/[^\s]+$/i.test(doi) ? doi.toLowerCase() : '';
}
function arcCollabDate_(value) {
  // Google Sheets may return a date-formatted cell as Date or as a serial day.
  if(typeof value==='number'&&Number.isFinite(value)&&value>=20000&&value<=100000)
    value=new Date(Date.UTC(1899,11,30)+Math.floor(value)*86400000).toISOString().slice(0,10);
  if (value instanceof Date && !isNaN(value.getTime())) {
    value=Utilities.formatDate(value,'Asia/Tokyo','yyyy-MM-dd');
  }
  var text=arcCollabText_(value),match=/^(\d{4})(?:[-/](\d{1,2})(?:[-/](\d{1,2}))?)?$/.exec(text);
  if(!match)return null;
  var y=Number(match[1]),m=match[2]?Number(match[2]):1,d=match[3]?Number(match[3]):1;
  var earliest=new Date(Date.UTC(y,m-1,d));
  if(earliest.getUTCFullYear()!==y || earliest.getUTCMonth()!==m-1 || earliest.getUTCDate()!==d)return null;
  var last=match[3]?earliest:match[2]?new Date(Date.UTC(y,m,0)):new Date(Date.UTC(y,11,31));
  return {text:match[1]+(match[2]?'-'+('0'+m).slice(-2):'')+(match[3]?'-'+('0'+d).slice(-2):''),
    first:earliest.toISOString().slice(0,10),last:last.toISOString().slice(0,10)};
}
function arcCollabColumns_(headers) {
  var columns=Object.create(null);
  headers.forEach(function(h,i){h=arcCollabText_(h).replace(/^\uFEFF/,'');if(h){
    if(columns[h]!==undefined)throw Error('Duplicate source header: '+h);columns[h]=i;
  }});
  return columns;
}
function arcCollabMemberId_(id,link,rowNumber) {
  id=arcCollabText_(id);link=arcCollabText_(link);
  if(link){
    var m=/^https?:\/\/(?:www\.)?researchmap\.jp\/([^/?#]+)\/?(?:[?#][^\s]*)?$/i.exec(link);
    if(!m)throw Error('test row '+rowNumber+': invalid researchmap profile URL.');
    var fromLink;try{fromLink=decodeURIComponent(m[1]);}catch(e){throw Error('Invalid researchmap URL encoding.');}
    if(id&&id!==fromLink)throw Error('test row '+rowNumber+': rm_id conflicts with rm_link.');
    id=id||fromLink;
  }
  if(id&&!/^[A-Za-z0-9][A-Za-z0-9_.-]*$/.test(id))throw Error('test row '+rowNumber+': invalid researchmap ID.');
  return id;
}
function arcCollabSourceProfile_(value) {
  var match=/^https:\/\/api\.researchmap\.jp\/([^/?#]+)\/published_papers\/[^/?#]+\/?(?:[?#].*)?$/.exec(arcCollabText_(value));
  if(!match)return '';
  var id;try{id=decodeURIComponent(match[1]);}catch(e){return '';}
  return /^[A-Za-z0-9][A-Za-z0-9_.-]*$/.test(id)?id:'';
}
function arcCollabMembers_(sheet,cfg) {
  if(!sheet||sheet.getLastRow()<2)throw Error('Fill the test member sheet before running this add-on.');
  var range=sheet.getDataRange(),values=range.getValues(),c=arcCollabColumns_(values[0]);
  var nameColumn=c['氏名']===undefined?c.researcher_name:c['氏名'];
  var idColumn=c.rm_id===undefined?c.researcher_id:c.rm_id;
  if(nameColumn===undefined||(idColumn===undefined&&c.rm_link===undefined))throw Error('test needs 氏名 and rm_id/rm_link (or researcher_name/researcher_id).');
  var rich=c.rm_link===undefined?null:range.getRichTextValues(),seen=Object.create(null),members=[];
  values.slice(1).forEach(function(row,index){
    var id=idColumn===undefined?'':arcCollabText_(row[idColumn]);
    var link=c.rm_link===undefined?'':arcCollabText_(row[c.rm_link]);
    if(link&&!/^https?:\/\//i.test(link)&&rich&&rich[index+1]&&rich[index+1][c.rm_link])link=rich[index+1][c.rm_link].getLinkUrl()||link;
    if(!id&&!link)return;
    id=arcCollabMemberId_(id,link,index+2);
    var name=arcCollabText_(row[nameColumn]);
    if(!name)throw Error('test row '+(index+2)+': member name is missing.');
    if(seen[id])throw Error('Duplicate member ID in test: '+id);
    seen[id]=true;
    members.push({id:id,name:name});
  });
  if(cfg.memberIds.length){
    cfg.memberIds.forEach(function(id){if(!seen[id])throw Error('Configured member ID is not in test: '+id);});
  }
  if(!members.length)throw Error('No valid members found in test.');
  return members;
}
function arcCollabInput_(ss,cfg) {
  if(!ss)throw Error('This add-on must run from its bound spreadsheet.');
  var allMembers=arcCollabMembers_(ss.getSheetByName(cfg.memberSheet),cfg);
  var members=allMembers.filter(function(m){return !cfg.memberIds.length||cfg.memberIds.indexOf(m.id)>=0;});
  var byId=Object.create(null),names=Object.create(null);
  allMembers.forEach(function(m){
    [m.name].concat(cfg.memberNameAliases[m.id]||[]).forEach(function(name){names[arcCollabPersonKey_(name)]=true;});
  });
  members.forEach(function(m,i){byId[m.id]={member:m,order:i};});
  var sheet=ss.getSheetByName(cfg.paperSheet);
  if(!sheet||sheet.getLastRow()<2)throw Error('No paper data. Run the original researchmap importer first.');
  var values=sheet.getDataRange().getValues(),c=arcCollabColumns_(values[0]);
  ['researcher_id','publication_date','identifiers.doi'].forEach(function(h){if(c[h]===undefined)throw Error('published_papers is missing '+h);});
  if(c['paper_title.en']===undefined&&c['paper_title.ja']===undefined)throw Error('published_papers is missing paper_title.en/ja.');
  var today=Utilities.formatDate(new Date(),ss.getSpreadsheetTimeZone()||'Asia/Tokyo','yyyy-MM-dd');
  var currentYear=Number(today.slice(0,4));
  var years=Array.from({length:cfg.years},function(_,index){return currentYear-cfg.years+1+index;});
  var cutoff=years[0]+'-01-01',jobs=Object.create(null),checks=[],papers=[],correctionDois=new Set(),matched=0;
  function cell(row,h){return c[h]===undefined?'':row[c[h]];}
  values.slice(1).forEach(function(row,index){
    var owner=byId[arcCollabText_(cell(row,'researcher_id'))];
    var canonicalOwner=byId[arcCollabSourceProfile_(cell(row,'@id'))];
    if(owner&&canonicalOwner&&owner.member.id!==canonicalOwner.member.id){
      matched++;
      checks.push(arcCollabCheck_({member:owner.member,date:arcCollabText_(cell(row,'publication_date')),
        title:arcCollabText_(cell(row,'paper_title.en'))||arcCollabText_(cell(row,'paper_title.ja')),doi:''},
        null,'SOURCE_MEMBER_CONFLICT','Source row '+(index+2)+': researcher_id and the official paper URL identify different listed members.','',''));
      return;
    }
    // Exact official URL identity is allowed; do not fold profile IDs to lowercase.
    owner=owner||canonicalOwner;
    if(!owner)return;
    matched++;
    var job={member:owner.member,memberOrder:owner.order,date:arcCollabText_(cell(row,'publication_date')),
      title:arcCollabText_(cell(row,'paper_title.en'))||arcCollabText_(cell(row,'paper_title.ja')),
      journal:arcCollabText_(cell(row,'publication_name.en'))||arcCollabText_(cell(row,'publication_name.ja')),doi:''};
    var date=arcCollabDate_(cell(row,'publication_date'));
    if(!date){checks.push(arcCollabCheck_(job,null,'INVALID_PUBLICATION_DATE','Source row '+(index+2)+': date missing or invalid.','',''));return;}
    job.date=date.text;job.dateSort=date.first;job.year=Number(date.first.slice(0,4));
    if(date.last<cutoff||date.first>today)return;
    if(date.first<cutoff || date.last>today){checks.push(arcCollabCheck_(job,null,'DATE_BOUNDARY_REVIEW','The reported date is too imprecise to establish that the paper was published within the analysis period.','',''));return;}
    var raw=cell(row,'identifiers.doi'),dois;
    try{dois=Array.isArray(raw)?raw:arcCollabText_(raw).charAt(0)==='['?JSON.parse(raw):raw?[raw]:[];}
    catch(e){dois=null;}
    var invalidDoi=!Array.isArray(dois)||dois.some(function(d){return !arcCollabDoi_(d);});
    dois=invalidDoi?[]:arcCollabUnique_(dois.map(arcCollabDoi_));
    var paperDoi=dois.length===1?dois[0]:'';
    var correction=[cell(row,'paper_title.en'),cell(row,'paper_title.ja')].some(arcCollabIsCorrectionTitle_);
    if(correction&&paperDoi)correctionDois.add(paperDoi);
    if(!correction){
      var recordId=arcCollabText_(cell(row,'rm:id'));
      var recordUrl=arcCollabText_(cell(row,'@id')).replace(/[?#].*$/,'').replace(/\/$/,'');
      var recordKey=arcCollabText_(cell(row,'record_key'));
      var fingerprint=job.title?JSON.stringify([job.date,arcCollabPersonKey_(job.title),arcCollabPersonKey_(job.journal)]):'row:'+(index+2);
      papers.push({memberId:owner.member.id,doi:paperDoi,year:job.year,fingerprint:fingerprint,recordKeys:arcCollabUnique_([
        recordId?'researchmap:'+recordId:'',recordUrl?'url:'+recordUrl:'',recordKey?'source:'+recordKey:''
      ])});
    }
    if(invalidDoi){checks.push(arcCollabCheck_(job,null,'INVALID_DOI','Invalid DOI in source row '+(index+2)+'.','',''));return;}
    if(dois.length!==1){checks.push(arcCollabCheck_(job,null,dois.length?'MULTIPLE_DOIS':'NO_DOI','One unambiguous DOI is needed for this paper.','',''));return;}
    var rawPmids=cell(row,'identifiers.pm_id'),pmids=[];
    try{pmids=Array.isArray(rawPmids)?rawPmids:arcCollabText_(rawPmids).charAt(0)==='['?JSON.parse(rawPmids):rawPmids?[rawPmids]:[];}catch(e){pmids=[];}
    job.pmids=arcCollabUnique_((Array.isArray(pmids)?pmids:[]).map(arcCollabText_).filter(function(id){return /^[1-9]\d*$/.test(id);}));
    job.doi=dois[0];var key=JSON.stringify([job.member.id,job.doi]);
    if(jobs[key]&&jobs[key].date!==job.date){jobs[key].conflict=true;return;}
    if(!jobs[key])jobs[key]=job;
    else jobs[key].pmids=arcCollabUnique_((jobs[key].pmids||[]).concat(job.pmids));
  });
  if(!matched)throw Error('No published_papers rows match the selected test member IDs. Run the original importer first.');
  var list=Object.keys(jobs).map(function(key){return jobs[key];}).filter(function(job){
    if(!job.conflict)return true;
    checks.push(arcCollabCheck_(job,null,'SOURCE_DATE_CONFLICT','Duplicate DOI has conflicting source publication dates.','',''));return false;
  });
  list.sort(function(a,b){return a.memberOrder-b.memberOrder||b.dateSort.localeCompare(a.dateSort)||a.doi.localeCompare(b.doi);});
  return {members:members,memberNames:names,jobs:list,checks:checks,papers:papers,
    correctionDois:correctionDois,today:today,cutoff:cutoff,years:years};
}

function arcCollabCheck_(job,author,status,reason,raw,checkedAt) {
  return [job.member.name,job.member.id,job.date,job.title,job.doi,author?author.name:'',author?author.orcid:'',
    status,reason,raw,(author&&author.sourceUrls||job.sourceUrls||[]).join('\n')||
      (job.doi?'https://api.crossref.org/works/'+encodeURIComponent(job.doi):''),checkedAt||''];
}
function arcCollabRawAffiliations_(author) {
  return author.affiliations.map(function(a){return a.name||a.rorIds.join(' ');}).join('\n');
}
function arcCollabContext_(ss,cfg) {
  var cache=Object.create(null),sheet=ss.getSheetByName(cfg.cacheSheet);
  if(sheet&&sheet.getLastRow()>1){
    sheet.getRange(2,1,sheet.getLastRow()-1,ARC_COLLAB_CACHE_HEADERS_.length).getValues().forEach(function(row){
      var kind=arcCollabText_(row[0]),key=arcCollabText_(row[1]);
      if(!kind||!key)return;
      var data=null;try{data=row[5]?JSON.parse(row[5]):null;}catch(e){return;}
      var record={kind:kind,key:key,status:arcCollabText_(row[2]),fetchedAt:arcCollabText_(row[3]),
        retryAt:arcCollabText_(row[4]),data:data,error:arcCollabText_(row[6]),attemptAt:arcCollabText_(row[7])};
      cache[JSON.stringify([kind,key])]=record;
    });
  }
  var saved=ss.getSheetByName(cfg.resultSheet),savedRows=saved&&saved.getLastRow()>1?
    saved.getRange(2,1,saved.getLastRow()-1,ARC_COLLAB_RESULT_HEADERS_.length).getValues():[];
  return {ss:ss,cfg:cfg,cache:cache,memo:Object.create(null),enriched:Object.create(null),savedRows:savedRows,savedReviewRows:Object.create(null),
    dirty:false,deadline:Date.now()+cfg.maxRunMilliseconds,
    count:{CROSSREF:0,ROR:0,PUBMED:0,OPENALEX:0},blocked:{},lastRequest:{CROSSREF:0,ROR:0,PUBMED:0,OPENALEX:0}};
}
function arcCollabFetch_(kind,key,url,transform,ctx,format) {
  var service=kind.indexOf('PUBMED')===0?'PUBMED':kind;
  var memoKey=JSON.stringify([kind,key]);
  if(ctx.memo[memoKey])return ctx.memo[memoKey];
  var previous=ctx.cache[memoKey],now=Date.now();
  // Refresh pre-funding cache entries within the normal batch budget. Keep old author evidence while waiting.
  var needsFunders=(kind==='CROSSREF'||kind==='OPENALEX')&&previous&&previous.data&&
    !Array.isArray(previous.data.funders);
  function previousResult(status,error){
    if(previous&&previous.status==='OK'&&previous.data)return {status:'OK',data:previous.data,
      fetchedAt:previous.fetchedAt,stale:true,refreshStatus:status,error:error||''};
    return {status:status,data:null,fetchedAt:previous?previous.fetchedAt:'',error:error||''};
  }
  if(previous){
    var days=kind==='PUBMED_SEARCH'&&previous.data&&previous.data.ids&&!previous.data.ids.length?7:ctx.cfg.successfulCacheDays;
    if(!needsFunders&&previous.status==='OK'&&now-Date.parse(previous.fetchedAt)<days*86400000)
      return ctx.memo[memoKey]={status:'OK',data:previous.data,fetchedAt:previous.fetchedAt,stale:false};
    if(Date.parse(previous.retryAt)>now)return ctx.memo[memoKey]=previousResult(previous.status,previous.error);
  }
  var limit=service==='CROSSREF'?ctx.cfg.maxCrossrefRequests:service==='ROR'?ctx.cfg.maxRorRequests:
    service==='OPENALEX'?ctx.cfg.maxOpenAlexRequests:ctx.cfg.maxPubMedRequests;
  var interval=service==='CROSSREF'?ctx.cfg.crossrefIntervalMilliseconds:service==='ROR'?ctx.cfg.rorIntervalMilliseconds:
    service==='OPENALEX'?ctx.cfg.openAlexIntervalMilliseconds:ctx.cfg.pubmedIntervalMilliseconds;
  var control=ctx.cache[JSON.stringify(['CONTROL',service])];
  if(control&&control.data&&Number(control.data.blockedUntil)>now)
    return ctx.memo[memoKey]=previousResult('PENDING_'+service,'Service backoff is active. Try again later.');
  var last=Math.max(ctx.lastRequest[service],control&&control.data?Number(control.data.last)||0:0);
  var wait=Math.max(0,last+interval-now);
  if(ctx.blocked[service]||ctx.count[service]>=limit||now+wait+12000>ctx.deadline)
    return ctx.memo[memoKey]=previousResult('PENDING_'+service,'Batch/time limit reached. Run again to continue.');
  if(wait)Utilities.sleep(wait);
  var stamp=new Date().toISOString(),attempt=Date.now();
  ctx.lastRequest[service]=attempt;ctx.count[service]++;
  ctx.cache[JSON.stringify(['CONTROL',service])]={kind:'CONTROL',key:service,status:'OK',fetchedAt:stamp,retryAt:'',
    data:{last:attempt},error:'',attemptAt:stamp};ctx.dirty=true;
  var data=null,error='',status='OK',retryAt='',retryDelay=0;
  try{
    var headers={Accept:format==='xml'?'application/xml':'application/json','User-Agent':'ARC-BRES-Coauthor-Analysis/2026-11-30'};
    if(service==='OPENALEX'){
      if(ctx.openAlexKey===undefined)ctx.openAlexKey=arcCollabText_(PropertiesService.getScriptProperties().getProperty('OPENALEX_API_KEY'));
      if(ctx.openAlexKey)headers.Authorization='Bearer '+ctx.openAlexKey;
    }
    var response=UrlFetchApp.fetch(url,{muteHttpExceptions:true,headers:headers});
    var code=response.getResponseCode();
    if(code!==200){
      status=code===404?'NOT_FOUND':code===429?'RATE_LIMITED':'HTTP_'+code;
      if(code===429||code===403||(service==='OPENALEX'&&code===401))ctx.blocked[service]=true;
      if(service==='OPENALEX'&&code===429)retryDelay=arcCollabOpenAlexRetryDelay_(response);
      throw Error(kind+' '+status);
    }
    data=transform(format==='xml'?response.getContentText():JSON.parse(response.getContentText()));
    if(JSON.stringify(data).length>44000){status='METADATA_TOO_LARGE';throw Error('Metadata exceeds one cache cell; no author list was truncated.');}
  }catch(e){
    if(status==='OK')status=/^ARC_COLLAB_[A-Z_]+$/.test(String(e.message))?String(e.message).replace(/^ARC_COLLAB_/,''):'INVALID_OR_UNAVAILABLE_METADATA';
    error=kind+' '+status;data=null;
    var delay=status==='NOT_FOUND'?7*86400000:status==='RATE_LIMITED'?15*60000:
      /^HTTP_5/.test(status)?5*60000:ctx.cfg.failedCacheHours*3600000;
    if(service==='OPENALEX'&&(status==='HTTP_401'||status==='HTTP_403'))delay=5*60000;
    retryAt=new Date(Date.now()+(retryDelay||delay)).toISOString();
    if(status==='RATE_LIMITED'||status==='HTTP_403')
      ctx.cache[JSON.stringify(['CONTROL',service])].data.blockedUntil=Date.parse(retryAt);
  }
  var openAlexRejected=service==='OPENALEX'&&/^OPENALEX_|^NOT_FOUND$/.test(status);
  if(status!=='OK'&&!openAlexRejected&&previous&&previous.status==='OK'&&previous.data){
    previous.retryAt=retryAt;previous.error=error;previous.attemptAt=stamp;
    return ctx.memo[memoKey]=previousResult(status,error);
  }
  ctx.cache[memoKey]={kind:kind,key:key,status:status,fetchedAt:stamp,retryAt:retryAt,data:data,error:error,attemptAt:stamp};
  return ctx.memo[memoKey]={status:status,data:data,fetchedAt:stamp,stale:false,error:error};
}
function arcCollabRorId_(value) {
  var match=/^(?:https?:\/\/ror\.org\/)?(0[0-9a-hj-km-np-z]{6}[0-9]{2})\/?$/i.exec(arcCollabText_(value));
  return match?'https://ror.org/'+match[1].toLowerCase():'';
}
function arcCollabOrcid_(value) {
  var match=/^(?:https?:\/\/(?:www\.)?orcid\.org\/)?(\d{4}-\d{4}-\d{4}-\d{3}[\dX])$/i.exec(arcCollabText_(value));
  if(!match)return '';
  var id=match[1].toUpperCase(),digits=id.replace(/-/g,''),total=0;
  for(var i=0;i<15;i++)total=(total+Number(digits.charAt(i)))*2;
  var check=(12-total%11)%11;
  return digits.charAt(15)===(check===10?'X':String(check))?'https://orcid.org/'+id:'';
}
function arcCollabPaper_(doi,ctx) {
  var url='https://api.crossref.org/works/'+encodeURIComponent(doi);
  if(ctx.cfg.contactEmail)url+='?mailto='+encodeURIComponent(ctx.cfg.contactEmail);
  return arcCollabFetch_('CROSSREF',doi,url,function(json){
    var work=json.message;
    if(!work||arcCollabDoi_(work.DOI)!==doi)throw Error('DOI mismatch.');
    if(work.author!==undefined&&!Array.isArray(work.author))throw Error('Malformed author list.');
    return {doi:doi,title:Array.isArray(work.title)?work.title[0]||'':'',
      journal:Array.isArray(work['container-title'])?work['container-title'][0]||'':'',
      funders:arcCollabTargetFunders_(work.funder),
      authors:(work.author||[]).map(function(a){
        if(!a||typeof a!=='object')throw Error('Malformed author.');
        if(a.affiliation!==undefined&&!Array.isArray(a.affiliation))throw Error('Malformed affiliations.');
        var name=arcCollabText_([a.given,a.family].filter(Boolean).join(' '))||arcCollabText_(a.name);
        if(!name)throw Error('Missing author name.');
        return {name:name,orcid:arcCollabOrcid_(a.ORCID),affiliations:(a.affiliation||[]).map(function(aff){
          if(typeof aff==='string')return {name:aff,rorIds:[]};
          if(!aff||typeof aff!=='object')throw Error('Malformed affiliation.');
          var ids=Array.isArray(aff.id)?aff.id:aff.id?[aff.id]:[];
          ids=ids.map(function(v){return arcCollabRorId_(typeof v==='string'?v:v&&v.id);});
          if(aff.ROR)ids.push(arcCollabRorId_(aff.ROR));
          return {name:arcCollabText_(aff.name),rorIds:arcCollabUnique_(ids)};
        })};
      })};
  },ctx);
}
function arcCollabPubMed_(job,ctx) {
  var base='https://eutils.ncbi.nlm.nih.gov/entrez/eutils/',ids=(job.pmids||[]).slice();
  var extra='&tool=arc_bres_collaboration'+(ctx.cfg.contactEmail?'&email='+encodeURIComponent(ctx.cfg.contactEmail):'');
  if(!ids.length){
    var search=arcCollabFetch_('PUBMED_SEARCH',job.doi,
      base+'esearch.fcgi?db=pubmed&retmode=json&retmax=5&term='+encodeURIComponent(job.doi+'[AID]')+extra,
      function(json){
        var result=json.esearchresult;
        if(!result||!Array.isArray(result.idlist))throw Error('ARC_COLLAB_PUBMED_SEARCH_INVALID');
        if(Number(result.count)>5)throw Error('ARC_COLLAB_PUBMED_MULTIPLE_MATCHES');
        return {ids:arcCollabUnique_(result.idlist.map(arcCollabText_).filter(function(id){return /^[1-9]\d*$/.test(id);} ))};
      },ctx);
    if(!search.data)return search;
    ids=search.data.ids;
    if(!ids.length)return {status:'PUBMED_NOT_FOUND',data:null,fetchedAt:search.fetchedAt,error:'No PubMed record was found by exact DOI search.'};
  }
  if(ids.length>5)return {status:'PUBMED_MULTIPLE_MATCHES',data:null,error:'Too many source PMIDs; verify the paper identity.'};
  return arcCollabFetch_('PUBMED_RECORD',job.doi+'|'+ids.join(','),
    base+'efetch.fcgi?db=pubmed&retmode=xml&id='+encodeURIComponent(ids.join(','))+extra,
    function(xml){return arcCollabParsePubMed_(xml,job.doi);},ctx,'xml');
}
function arcCollabParsePubMed_(xml,doi) {
  if(/<!ENTITY/i.test(xml))throw Error('ARC_COLLAB_PUBMED_XML_INVALID');
  xml=String(xml).replace(/<!DOCTYPE[^>]*>/gi,'');
  var root=XmlService.parse(xml).getRootElement();
  if(root.getName()!=='PubmedArticleSet')throw Error('ARC_COLLAB_PUBMED_XML_INVALID');
  function children(element,name){return element?element.getChildren(name):[];}
  function child(element,name){return element?element.getChild(name):null;}
  function text(element){return element?arcCollabText_(element.getValue()):'';}
  function attribute(element,name){var a=element.getAttribute(name);return a?a.getValue():'';}
  var matches=root.getChildren('PubmedArticle').filter(function(record){
    var citation=child(record,'MedlineCitation'),article=child(citation,'Article'),data=child(record,'PubmedData');
    return children(child(data,'ArticleIdList'),'ArticleId').some(function(id){return attribute(id,'IdType')==='doi'&&arcCollabDoi_(text(id))===doi;})||
      children(article,'ELocationID').some(function(id){return attribute(id,'EIdType')==='doi'&&arcCollabDoi_(text(id))===doi;});
  });
  if(matches.length!==1)throw Error(matches.length?'ARC_COLLAB_PUBMED_MULTIPLE_MATCHES':'ARC_COLLAB_PUBMED_DOI_MISMATCH');
  var record=matches[0],citation=child(record,'MedlineCitation'),article=child(citation,'Article');
  var pmid=text(child(citation,'PMID'));
  if(!/^[1-9]\d*$/.test(pmid))throw Error('ARC_COLLAB_PUBMED_XML_INVALID');
  var corrections=children(child(citation,'CommentsCorrectionsList'),'CommentsCorrections').filter(function(item){
    return /^(ErratumIn|ErratumFor|RetractionIn|RetractionOf|ExpressionOfConcernIn|ExpressionOfConcernFor|UpdateIn)$/.test(attribute(item,'RefType'));
  }).map(function(item){return {type:attribute(item,'RefType'),pmid:text(child(item,'PMID'))};});
  var types=children(child(article,'PublicationTypeList'),'PublicationType').map(text);
  return {doi:doi,pmid:pmid,title:text(child(article,'ArticleTitle')),
    journal:text(child(child(article,'Journal'),'Title')),corrections:corrections,
    publicationTypes:types,
    publicationNotice:types.some(function(t){return /Retracted Publication|Retraction of Publication|Published Erratum|Expression of Concern/i.test(t);}),
    authors:children(child(article,'AuthorList'),'Author').map(function(author){
      var given=text(child(author,'ForeName'))||text(child(author,'Initials')),family=text(child(author,'LastName'));
      var collective=text(child(author,'CollectiveName'));
      var orcids=children(author,'Identifier').filter(function(id){return /^ORCID$/i.test(attribute(id,'Source'));}).map(function(id){return arcCollabOrcid_(text(id));}).filter(Boolean);
      return {name:[given,family].filter(Boolean).join(' ')||collective,given:given,family:family,
        initialName:[text(child(author,'Initials')),family].filter(Boolean).join(' '),orcid:orcids[0]||'',
        reviewStatus:collective?'PUBMED_COLLECTIVE_AUTHOR_REVIEW':attribute(author,'ValidYN')==='N'?'PUBMED_AUTHOR_REVIEW':'',
        affiliations:children(author,'AffiliationInfo').map(function(info){
          return {name:text(child(info,'Affiliation')),rorIds:arcCollabUnique_(children(info,'Identifier').filter(function(id){
            return /^ROR$/i.test(attribute(id,'Source'));
          }).map(function(id){return arcCollabRorId_(text(id));}))};
        })};
    })};
}
function arcCollabCleanAffiliations_(affiliations) {
  var result=[],seen=Object.create(null);
  affiliations.forEach(function(aff){
    var parts=arcCollabText_(aff.name).split(/[;；\n]+/).map(arcCollabText_).filter(function(part){
      return part&&!/^(?:electronic\s+address|e-?mail|correspondence)\s*:/i.test(part)&&!/^\S+@\S+$/.test(part);
    });
    if(!parts.length&&aff.rorIds.length)parts=[''];
    parts.forEach(function(part){
      var item={name:part,rorIds:parts.length===1?aff.rorIds.slice():[]},key=JSON.stringify([part,item.rorIds]);
      if(!seen[key]){seen[key]=true;result.push(item);}
    });
  });
  return result;
}
/** Match within one DOI only; never copy the whole paper's affiliations to each author. */
function arcCollabPubMedNameKey_(name) {
  return arcCollabPersonKey_(name).replace(/[\s\p{Pd}\u00ad]+/gu,'');
}
function arcCollabMergePubMedAuthors_(crossrefAuthors,pubmed,requiresReview) {
  var source='https://pubmed.ncbi.nlm.nih.gov/'+pubmed.pmid+'/',hasBase=crossrefAuthors.length>0;
  var authors=hasBase?crossrefAuthors:pubmed.authors,counts=Object.create(null);
  authors.forEach(function(a){var k=arcCollabPubMedNameKey_(a.name);counts[k]=(counts[k]||0)+1;});
  return authors.map(function(original){
    var author=JSON.parse(JSON.stringify(original)),match=null,reason='',conflict=false;
    author.metadataSources=hasBase?['Crossref']:['PubMed'];author.sourceUrls=[source];
    author.affiliations=arcCollabCleanAffiliations_(author.affiliations||[]);
    if(!hasBase)match=original;
    else {
      var sameOrcid=author.orcid?pubmed.authors.filter(function(a){return a.orcid&&a.orcid===author.orcid;}):[];
      if(sameOrcid.length===1)match=sameOrcid[0];
      else if(sameOrcid.length>1)reason='A repeated ORCID makes the author mapping ambiguous.';
      if(!match&&!reason){
        var nameKey=arcCollabPubMedNameKey_(author.name),exact=pubmed.authors.filter(function(a){return nameKey&&arcCollabPubMedNameKey_(a.name)===nameKey;});
        if(exact.length===1&&counts[nameKey]===1)match=exact[0];
        else if(exact.length>1||counts[nameKey]>1)reason='Repeated author names cannot be matched safely.';
        else {
          var initials=pubmed.authors.filter(function(a){return nameKey&&a.initialName&&arcCollabPubMedNameKey_(a.initialName)===nameKey;});
          if(initials.length===1)match=initials[0];
          else reason='No unique author identity match between Crossref and PubMed.';
        }
      }
      if(match&&author.orcid&&match.orcid&&author.orcid!==match.orcid){
        match=null;conflict=true;reason='The author ORCIDs conflict across sources.';
      }
    }
    if(hasBase&&match&&match.reviewStatus)match=null;
    if(match){
      author.orcid=author.orcid||match.orcid;
      if(hasBase)author.affiliationSources=[
        {name:'Crossref',affiliations:author.affiliations},
        {name:'PubMed',affiliations:arcCollabCleanAffiliations_(match.affiliations||[])}
      ];
      author.affiliations=arcCollabCleanAffiliations_(author.affiliations.concat(match.affiliations||[]));
      if(hasBase)author.metadataSources.push('PubMed');
      if(match.reviewStatus){author.reviewStatus=match.reviewStatus;reason='PubMed marks this as a collective or invalid author record.';}
    }else if(conflict)author.reviewStatus='PUBMED_AUTHOR_MATCH_REVIEW';
    if(requiresReview){author.reviewStatus='PUBMED_CORRECTION_REVIEW';reason='PubMed reports a notice that requires verification before adding overseas results.';}
    if(reason)author.reviewReason=reason;
    return author;
  });
}
function arcCollabIsCorrectionTitle_(title) {
  return /^(?:(?:author|publisher)\s+)?(?:correction|erratum|corrigendum)(?:\s+to)?\s*[:：]/i.test(arcCollabText_(title));
}
function arcCollabPubMedNotice_(pub,ctx) {
  var types=pub.publicationTypes||[], links=pub.corrections||[];
  if(types.some(function(type){return /retract|expression of concern/i.test(type);})||
      links.some(function(link){return /^(?:Retraction|ExpressionOfConcern)/.test(link.type);})||
      /^(?:retraction|expression of concern)\b/i.test(pub.title||''))return 'REVIEW';
  if(types.indexOf('Published Erratum')>=0||links.some(function(link){return link.type==='ErratumFor';})||
      arcCollabIsCorrectionTitle_(pub.title))return 'SKIP';
  if(pub.publicationNotice||links.some(function(link){return link.type==='UpdateIn';}))return 'REVIEW';
  var errata=links.filter(function(link){return link.type==='ErratumIn';});
  if(!errata.length)return '';
  if(!ctx.pubmedNoticeByPmid){
    ctx.pubmedNoticeByPmid=Object.create(null);
    Object.keys(ctx.cache||{}).forEach(function(key){
      var entry=ctx.cache[key];
      if(entry.kind==='PUBMED_RECORD'&&entry.status==='OK'&&entry.data&&entry.data.pmid)
        ctx.pubmedNoticeByPmid[entry.data.pmid]=entry.data.title||'';
    });
  }
  return errata.some(function(link){
    var title=ctx.pubmedNoticeByPmid[link.pmid]||'';
    return /(?:correction|erratum|corrigendum)\s+(?:of|to|in)\s+(?:the\s+)?(?:author(?:s|ship| affiliations?| names?| list)?|affiliations?)\b/i.test(title);
  })?'REVIEW':'LINKED_ERRATUM';
}

function arcCollabCachedPubMed_(doi,ctx) {
  if(!ctx.pubMedByDoi){
    ctx.pubMedByDoi=new Map();
    Object.values(ctx.cache||{}).forEach(function(entry){
      if(entry.kind!=='PUBMED_RECORD'||entry.status!=='OK'||!entry.data)return;
      var key=arcCollabDoi_(entry.data.doi),older=ctx.pubMedByDoi.get(key);
      if(key&&(!older||entry.fetchedAt>older.fetchedAt))ctx.pubMedByDoi.set(key,entry);
    });
  }
  return ctx.pubMedByDoi.get(doi)||null;
}

function arcCollabEnrichedPaper_(job,ctx) {
  var memoKey=JSON.stringify([job.doi,job.pmids||[]]);
  if(ctx.enriched[memoKey])return ctx.enriched[memoKey];
  var base=arcCollabPaper_(job.doi,ctx),urls=['https://api.crossref.org/works/'+encodeURIComponent(job.doi)];
  var result={status:base.status,data:base.data?JSON.parse(JSON.stringify(base.data)):null,error:base.error,
    fetchedAt:base.fetchedAt,stale:base.stale,sourceUrls:urls,notices:[]};
  var baseAuthors=result.data?result.data.authors:[];
  baseAuthors.forEach(function(author){
    author.metadataSources=['Crossref'];author.sourceUrls=urls.slice();
    author.affiliations=arcCollabCleanAffiliations_(author.affiliations||[]);
  });
  if(arcCollabIsCorrectionTitle_(job.title)||arcCollabIsCorrectionTitle_(result.data&&result.data.title)){
    result.skipCorrection=true;
    result.notices.push({status:'CORRECTION_SKIPPED',reason:'This DOI is a correction notice. Count collaboration under the original paper DOI.'});
    return ctx.enriched[memoKey]=result;
  }
  if(!ctx.cfg.enablePubMed)return ctx.enriched[memoKey]=result;
  var baseSufficient=baseAuthors.length>0&&baseAuthors.every(function(author){
    return author.affiliations.some(function(aff){return arcCollabJapanHint_(aff.name);})||
      author.affiliations.length>0&&author.affiliations.every(function(aff){
        return !aff.rorIds.length&&(arcCollabCountryOnlyAffiliations_(aff.name,'PAPER_ADDRESS_COUNTRY_ONLY').length>0||
          arcCollabPreviouslyVerifiedInstitution_(aff.name,ctx));
      });
  });
  // Reuse already validated PubMed evidence, including notices or Japan affiliations.
  // A new PubMed request is needed only if Crossref did not supply sufficient country evidence.
  var extra=baseSufficient?arcCollabCachedPubMed_(job.doi,ctx):arcCollabPubMed_(job,ctx);
  if(!extra)return ctx.enriched[memoKey]=result;
  if(extra.data){
    var pub=extra.data;urls.push('https://pubmed.ncbi.nlm.nih.gov/'+pub.pmid+'/');
    var notice=arcCollabPubMedNotice_(pub,ctx);
    if(notice==='SKIP'){
      result.skipCorrection=true;
      result.notices.push({status:'PUBMED_ERRATUM_SKIPPED',reason:'This DOI is a correction notice. Count collaboration under the original paper DOI.'});
      result.fetchedAt=extra.fetchedAt;
      return ctx.enriched[memoKey]=result;
    }
    if(!result.data)result.data={doi:job.doi,title:pub.title,journal:pub.journal,authors:[]};
    if(baseAuthors.length&&baseAuthors.length!==pub.authors.length)
      result.notices.push({status:'PUBMED_AUTHOR_LIST_DIFFERENCE',
        reason:'The DOI matches, but author counts differ. Available author-level evidence is evaluated individually.'});
    result.data.authors=arcCollabMergePubMedAuthors_(result.data.authors,pub,notice==='REVIEW');
    result.data.authors.forEach(function(author){author.sourceUrls=author.metadataSources.indexOf('Crossref')>=0?urls.slice():[urls[1]];});
    result.status='OK';result.stale=!!(base.stale||extra.stale);result.fetchedAt=extra.fetchedAt;
    if(notice==='REVIEW')result.notices.push({status:'PUBMED_CORRECTION_NOTICE',
      reason:'PubMed reports a notice that requires verification before adding overseas results.'});
  }else {
    var notIndexed=extra.status==='PUBMED_NOT_FOUND';
    result.notices.push({status:notIndexed?'PUBMED_NOT_INDEXED':/PENDING/.test(extra.status)?'PENDING_PUBMED':'PUBMED_LOOKUP_REVIEW',
      reason:extra.error||extra.status});
    if(!baseAuthors.length){result.status=/PENDING/.test(extra.status)?'PENDING_PUBMED':extra.status;result.error=extra.error||extra.status;}
  }
  return ctx.enriched[memoKey]=result;
}
function arcCollabSavedAuthor_(row,job,author) {
  if(row[1]!==job.member.id||arcCollabDoi_(row[12])!==job.doi)return false;
  var savedOrcid=arcCollabOrcid_(row[3]);
  return savedOrcid&&author.orcid?savedOrcid===author.orcid:arcCollabPersonKey_(row[2])===arcCollabPersonKey_(author.name);
}
function arcCollabMarkSavedReviews_(ss,cfg,ctx) {
  var sheet=ss.getSheetByName(cfg.resultSheet),count=0;
  if(!sheet)return 0;
  Object.keys(ctx.savedReviewRows).forEach(function(rowNumber){
    var row=ctx.savedRows[Number(rowNumber)-2];
    var status=ctx.savedReviewRows[rowNumber]===true?'REVIEW_REQUIRED_PUBMED':ctx.savedReviewRows[rowNumber];
    if(row[15]===status)return;
    sheet.getRange(Number(rowNumber),16,1,1).setValues([[status]]);count++;
  });
  return count;
}
function arcCollabOrganization_(record) {
  if(!record||!arcCollabRorId_(record.id)||!Array.isArray(record.locations)||!Array.isArray(record.names))throw Error('Malformed ROR record.');
  var names=record.names,display=names.filter(function(n){return (n.types||[]).indexOf('ror_display')>=0;})[0]||
    names.filter(function(n){return n.lang==='en';})[0]||names[0];
  var countries=[],seen=Object.create(null);
  record.locations.forEach(function(location){
    var g=location.geonames_details||{},code=arcCollabText_(g.country_code).toUpperCase();
    if(!/^[A-Z]{2}$/.test(code))return;
    if(!seen[code]){seen[code]=true;countries.push({code:code,name:arcCollabText_(g.country_name)||code});}
  });
  return {id:arcCollabRorId_(record.id),name:display?arcCollabText_(display.value):'',countries:countries,
    names:names.map(function(n){return arcCollabText_(n.value);}).filter(Boolean),status:record.status||''};
}
function arcCollabJapanHint_(text) {
  return /\bJapan\b|日本|\b(?:University of Tokyo|Kyoto University|Osaka University|Hokkaido University|Nagoya University|Tohoku University)\b/i.test(text);
}
function arcCollabMultiInstitution_(text) {
  // Conservative: a single ROR match must never silently discard another institution.
  text=arcCollabText_(text).replace(/[;；\s]+$/g,'');
  if(/[;；\n]/.test(text))return true;
  // A named college/school/faculty OF a university is a subunit, not necessarily a second institution.
  text=text.replace(/\b(?:college|school|faculty|department)\s+of\s+[^,;]+(?=,)/gi,'');
  var tokens=text.match(/\b(?:universit(?:y|ies)|universit[aä]t|universit[eé]|institute|institution|college|hospital|academy)\b|大学|研究所|学院|病院/gi)||[];
  return tokens.length>1;
}
function arcCollabRegionName_(code) {
  return typeof Intl!=='undefined'&&typeof Intl.DisplayNames==='function'?
    new Intl.DisplayNames(['en'],{type:'region'}).of(code):code;
}
var ARC_COLLAB_REGION_NAMES_;
function arcCollabCountryCodeFromName_(name) {
  if(!ARC_COLLAB_REGION_NAMES_){
    ARC_COLLAB_REGION_NAMES_=Object.assign(Object.create(null),{
      china:'CN','pr china':'CN','p r china':'CN','people\'s republic of china':'CN',
      india:'IN',japan:'JP',philippines:'PH',usa:'US','u s a':'US',uk:'GB','u k':'GB'
    });
    if(typeof Intl!=='undefined'&&typeof Intl.DisplayNames==='function'){
      var names=new Intl.DisplayNames(['en'],{type:'region',fallback:'none'});
      for(var a=65;a<=90;a++)for(var b=65;b<=90;b++){
        var label=names.of(String.fromCharCode(a,b));
        if(label)ARC_COLLAB_REGION_NAMES_[arcCollabPersonKey_(label)]=String.fromCharCode(a,b);
      }
    }
  }
  return ARC_COLLAB_REGION_NAMES_[arcCollabPersonKey_(name)]||'';
}
function arcCollabParsePaperAddress_(aff) {
  if(aff.rorIds.length)return null;
  var cleaned=aff.name.replace(/\s*\.?\s*Electronic address:\s*[^\s,;]+\.?\s*$/i,'');
  if(/[;；\n]/.test(cleaned))return null;
  var parts=cleaned.split(',').map(arcCollabText_).filter(Boolean);
  var tail=parts[parts.length-1]||'';
  var postalPrefix=tail.match(/^\d{4,8}\s+/);
  var countryPart=tail.replace(/^\d{4,8}\s+/,'').replace(/\.$/,'');
  var code=parts.length>1?arcCollabCountryCodeFromName_(countryPart):'';
  if(code){
    parts.pop();
    if(postalPrefix)parts.push(postalPrefix[0].trim());
  }
  var unit=/^(?:college|school|faculty|department|(?:[\w-]+\s+)*laboratory)\s+(?:of|for)\s+/i;
  var first=0;
  while(first<parts.length&&unit.test(parts[first])&&
        !/\b(?:university|institute|hospital|academy)\b/i.test(parts[first])){
    var lab=/\blaboratory\b/i.test(parts[first]);
    first++;
    if(lab&&/^Fujian Province University$/i.test(parts[first]||''))first++;
  }
  // A department name can contain a comma before its final "and ..." component.
  if(first===1&&/^department\s+of\s+/i.test(parts[0])&&
      /^[\p{L} -]+\s+and\s+[\p{L} -]+$/iu.test(parts[first]||'')&&
      !/\b(?:university|institute|hospital|academy|college|center|centre|laboratory)\b/i.test(parts[first])&&
      /\buniversity\b/i.test(parts[first+1]||''))first++;
  var name=parts[first]||'';
  var org=/\b(?:university|institute|institution|centre|center|college|hospital|academy|laboratory|bureau|company|park|reserve|garden)\b/i;
  if(!org.test(name)||arcCollabMultiInstitution_(name)||
      /\b(?:university|institute|institution|hospital|academy|laboratory|ministry)\b/i.test(parts.slice(first+1).join(' ')))return null;
  if(first>0&&!/\buniversity\b/i.test(name))return null;
  var addressKey=arcCollabPersonKey_(parts.slice(first+1).join(' '));
  if(code&&!addressKey)return null;
  return {name:name,orgKey:arcCollabPersonKey_(name),addressKey:addressKey,code:code,
    raw:aff.originalName||aff.name};
}

function arcCollabExplicitCountry_(address) {
  var text=arcCollabText_(address).replace(/\s*\.?\s*Electronic address:\s*[^\s,;]+\.?\s*$/i,'');
  var fields=text.split(/[,，]/).map(arcCollabText_).filter(Boolean);
  var tail=(fields[fields.length-1]||'').replace(/^\d{4,8}\s+/,'').replace(/\.$/,'');
  var code=fields.length>1?arcCollabCountryCodeFromName_(tail):'';
  if(code){
    // A second explicit country before the end makes the address scope uncertain.
    var conflicting=fields.slice(1,-1).some(function(part){
      var other=arcCollabCountryCodeFromName_(part.replace(/\.$/,''));
      return other&&other!==code;
    });
    return conflicting?'':code;
  }
  // Some sources omit the commas between the institution, city and country.
  var match=/^.*\b(?:university|college|institution|institute|academy|hospital|laboratory|center|centre)\b[,\s]+([^,，]+)$/i.exec(text);
  if(!match)return '';
  var words=match[1].trim().replace(/\.$/,'').split(/\s+/);
  for(var length=Math.min(6,words.length-1);length>0;length--){
    code=arcCollabCountryCodeFromName_(words.slice(-length).join(' '));
    if(code&&arcCollabHasAddressLocality_(words.slice(0,-length),code))return code;
  }
  return '';
}

function arcCollabHasAddressLocality_(words,countryCode) {
  var locality=words.join(' ');
  if(!/^[\p{L}\d .’'-]+$/u.test(locality))return false;
  if(!/^(?:of|for|and|at|in|press|system|network)\b/i.test(locality))return true;
  if(!/^of$/i.test(words[0]))return false;
  // In "... University of the Philippines Diliman Quezon City Philippines",
  // the first Philippines belongs to the name; Diliman Quezon City separates it from the address country.
  var nameStart=/^the$/i.test(words[1]||'')?2:1;
  for(var end=nameStart+1;end<words.length&&end<=nameStart+6;end++){
    if(arcCollabCountryCodeFromName_(words.slice(nameStart,end).join(' '))!==countryCode)continue;
    var place=words.slice(end).join(' ');
    if(!/^(?:of|for|and|at|in|press|system|network)\b/i.test(place)&&
       !/^(?:city|district|campus|branch|region|state|province)$/i.test(place))return true;
  }
  return false;
}

function arcCollabCountryOnlyAffiliations_(raw,method) {
  var parts=arcCollabText_(raw).split(/[;；\r\n|]|\s+\/\s+/).map(arcCollabText_).filter(Boolean);
  var evidence=parts.map(function(part){return {code:arcCollabExplicitCountry_(part),raw:part};});
  if(evidence.some(function(item){return !item.code;}))return [];
  return evidence.map(function(item){
    return {name:arcCollabReportedInstitution_(item.raw),country:arcCollabRegionName_(item.code),
      code:item.code,raw:item.raw,ror:'',method:method};
  });
}

function arcCollabReportedInstitution_(raw) {
  var source=arcCollabText_(raw).replace(/^\d{1,2}\s+/,'')
    .replace(/\s*\.?\s*Electronic address:\s*[^\s,;]+\.?\s*$/i,'');
  var fields=source.split(/[,，]/).map(arcCollabText_).filter(Boolean);
  var organization=/\b(?:university|college|institution|institute|academy|hospital|laboratory|center|centre|company|corporation|ministry|research station|survey|co|ltd|inc|corp)\b/i;
  if(fields.length>1){
    for(var i=fields.length-1;i>=0;i--){
      var part=fields[i];
      if(organization.test(part)&&!/\b(?:street|road|district|avenue|building|zip|postcode)\b/i.test(part))
        return fields.slice(0,i+1).join(', ').replace(/\.$/,'');
    }
  }
  var flat=/^(.+\b(?:university|college|institution|institute|academy|hospital|laboratory|center|centre))\s+[^,，]+$/i.exec(source);
  return flat?flat[1]:source;
}

function arcCollabCountryAddressFallback_(aff,result) {
  if(aff.rorIds.length||result.status==='OVERSEAS'||result.status==='JAPAN')return result;
  var countries=arcCollabCountryOnlyAffiliations_(aff.originalName||aff.name,'PAPER_ADDRESS_COUNTRY_ONLY');
  if(countries.some(function(item){return item.code==='JP';}))return {status:'JAPAN'};
  return countries.length?{status:'OVERSEAS',affiliations:countries}:result;
}

function arcCollabConsolidateAffiliations_(affiliations) {
  var seen=new Map();
  affiliations.forEach(function(item){
    var key=JSON.stringify([item.ror||arcCollabPersonKey_(item.name),item.code]);
    var previous=seen.get(key);
    if(!previous)seen.set(key,Object.assign({},item));
    else if(item.name===ARC_COLLAB_PENDING_INSTITUTION_){
      previous.raw=arcCollabUnique_(previous.raw.split('\n').concat(item.raw.split('\n'))).join('\n');
    }
  });
  return Array.from(seen.values());
}

function arcCollabAssessPaperAddresses_(affiliations,ctx) {
  var expanded=[];
  affiliations.forEach(function(aff){
    var parts=aff.name.split(/[;；\n]/).map(arcCollabText_).filter(Boolean);
    var separate=parts.map(function(name){return {name:name,rorIds:[]};});
    if(!aff.rorIds.length&&parts.length>1&&separate.every(function(item){
      var parsed=arcCollabParsePaperAddress_(item);
      return parsed&&parsed.code;
    }))expanded=expanded.concat(separate);
    else expanded.push(aff);
  });
  var addresses=expanded.map(arcCollabParsePaperAddress_);
  return expanded.map(function(aff,index){
    var address=addresses[index];
    if((!address||!address.code)&&!aff.rorIds.length){
      // Crossref may omit the commas that PubMed retains in the same address.
      var rawKey=arcCollabPersonKey_(aff.name);
      var formatted=addresses.filter(function(other,j){
        return other&&other.code&&arcCollabPersonKey_(expanded[j].name)===rawKey;
      })[0];
      if(formatted)address=Object.assign({},formatted,{raw:aff.originalName||aff.name});
    }
    if(!address)return arcCollabCountryAddressFallback_(aff,arcCollabAffiliation_(aff,ctx));
    var matching=addresses.filter(function(other){
      return other&&other.code&&other.orgKey===address.orgKey&&
        (!address.addressKey||address.addressKey===other.addressKey);
    });
    var codes=arcCollabUnique_(matching.map(function(other){return other.code;}));
    if(codes.length>1)return {status:'REVIEW',countryConflict:true,reason:'The same institution address lists conflicting countries.'};
    if(!codes.length)return arcCollabCountryAddressFallback_(aff,arcCollabAffiliation_(aff,ctx));
    var code=codes[0];
    if(code==='JP')return {status:'JAPAN'};
    return {status:'OVERSEAS',affiliation:{name:address.name,country:arcCollabRegionName_(code),
      code:code,ror:'',raw:arcCollabUnique_([address.raw].concat(matching.map(function(other){return other.raw;}))).join('\n'),
      method:'PAPER_ADDRESS_COUNTRY'}};
  });
}
function arcCollabMergeUniversitySubunits_(affiliations) {
  var groups=Object.create(null);
  var candidates=affiliations.map(function(aff){
    if(aff.rorIds.length)return null;
    var address=aff.name.replace(/\s*\.?\s*Electronic address:\s*[^\s,;]+\.?\s*$/i,'').trim();
    if(/[;；\n]/.test(address))return null;
    var parts=address.split(',').map(arcCollabText_).filter(Boolean);
    var unit=parts[0]||'';
    var lab=/^(?:[\w-]+\s+)*laboratory\s+(?:of|for)\s+/i.test(unit);
    if(!lab&&!/^(?:college|school|faculty|department)\s+of\s+/i.test(unit))return null;
    if(arcCollabMultiInstitution_(unit)||/\b(?:university|institute|institution|hospital|academy)\b/i.test(unit))return null;
    var index=1;
    // This phrase in the published lab name describes its provincial programme.
    if(lab&&/^Fujian Province University$/i.test(parts[index]||''))index++;
    var university=parts[index]||'';
    if(parts.length!==index+3||!/\bUniversity\s*$/i.test(university)||
        arcCollabMultiInstitution_(university))return null;
    var city=parts[index+1],country=parts[index+2].replace(/\.$/,'');
    if(!/^[\p{L} .'-]+\s+\d{4,8}$/u.test(city)||!arcCollabCountryCodeFromName_(country))return null;
    var name=[university,city,country].join(', '),key=arcCollabPersonKey_(name);
    var group=groups[key]||(groups[key]={name:name,units:[],originals:[],emitted:false});
    group.units.push(arcCollabPersonKey_(unit));
    group.originals.push(aff.name);
    return group;
  });
  var merged=[];
  affiliations.forEach(function(aff,index){
    var group=candidates[index];
    if(!group||arcCollabUnique_(group.units).length<2){merged.push(aff);return;}
    if(group.emitted)return;
    group.emitted=true;
    merged.push({name:group.name,originalName:arcCollabUnique_(group.originals).join('\n'),rorIds:[]});
  });
  return merged;
}
function arcCollabAffiliation_(aff,ctx) {
  if(arcCollabJapanHint_(aff.name))return {status:'JAPAN',reason:'Japanese affiliation found in paper metadata.'};
  if(aff.rorIds.length>1)return {status:'REVIEW',reason:'Multiple ROR organizations in one affiliation require separation.'};
  if(!aff.name&&!aff.rorIds.length)return {status:'REVIEW',reason:'Empty affiliation record.'};
  var known=aff.rorIds.length?null:arcCollabPreviouslyVerifiedInstitution_(aff.name,ctx);
  if(known){
    var explicit=arcCollabExplicitCountry_(aff.name);
    if(!explicit||explicit===known.code){
      if(known.code==='JP')return {status:'JAPAN',reason:'A previously verified institution is in Japan.'};
      return {status:'OVERSEAS',affiliation:Object.assign({},known,{raw:aff.originalName||aff.name,method:'ROR_REUSED'})};
    }
  }
  // The chosen match for a compound string may identify only one of its institutions.
  if(arcCollabMultiInstitution_(aff.name))return {status:'REVIEW',reason:'Affiliation text may contain multiple institutions; manual separation is needed.'};
  var id=aff.rorIds[0]||'',key=id?'id:'+id:'aff:'+aff.name;
  var url=id?'https://api.ror.org/v2/organizations/'+id.split('/').pop():
    'https://api.ror.org/v2/organizations?affiliation='+encodeURIComponent(aff.name);
  var response=arcCollabFetch_('ROR',key,url,function(json){
    if(id){if(arcCollabRorId_(json.id)!==id)throw Error('ROR ID mismatch.');return {organization:arcCollabOrganization_(json),method:'ROR_ID'};}
    if(!Array.isArray(json.items))throw Error('Malformed ROR search.');
    var chosen=json.items.filter(function(item){return item.chosen===true;});
    return chosen.length===1?{organization:arcCollabOrganization_(chosen[0].organization),method:'ROR_CHOSEN'}:
      {organization:null,method:'NO_CHOSEN_MATCH'};
  },ctx);
  if(!response.data)return {status:/PENDING/.test(response.status)?'PENDING':'REVIEW',reason:response.status};
  var org=response.data.organization;
  if(!org)return {status:'REVIEW',method:response.data.method,reason:'ROR did not return one chosen organization match.'};
  if(org.countries.some(function(c){return c.code==='JP';}))return {status:'JAPAN',reason:'ROR identifies an affiliation in Japan.'};
  if(org.countries.length!==1)return {status:'REVIEW',reason:'Organization location is missing or spans multiple countries.'};
  if(!org.name)return {status:'REVIEW',reason:'Organization has no usable name.'};
  return {status:'OVERSEAS',stale:response.stale,affiliation:{name:org.name,country:org.countries[0].name,
    code:org.countries[0].code,ror:org.id,raw:aff.originalName||aff.name||org.name,method:response.data.method}};
}

function arcCollabPreviouslyVerifiedInstitution_(name,ctx) {
  function key(text){
    var normalized=arcCollabPersonKey_(arcCollabText_(text).replace(/\s*\([A-Z][A-Z0-9-]{1,14}\)\s*\.?$/,''))
      .replace(/\bthe\b/g,' ').replace(/\s+/g,' ').trim();
    return normalized.length>=16&&normalized.split(' ').length>=3?normalized:'';
  }
  var lookup=key(name);
  if(!lookup)return null;
  if(!ctx.verifiedInstitutions){
    var aliases=new Map();
    function add(label,item){
      var alias=key(label);
      if(!alias||!item.ror||!item.name||!/^[A-Z]{2}$/.test(item.code))return;
      if(!aliases.has(alias))aliases.set(alias,new Map());
      aliases.get(alias).set(item.ror+'|'+item.code,item);
    }
    (ctx.savedRows||[]).forEach(function(row){
      if(!/^OVERSEAS_REPORTED(?:_STALE)?$/.test(arcCollabText_(row[15])))return;
      var countryCode=arcCollabText_(row[6]).toUpperCase();
      add(row[4],{name:arcCollabText_(row[4]),country:arcCollabText_(row[5]),code:countryCode,ror:arcCollabRorId_(row[8])});
    });
    Object.values(ctx.cache||{}).forEach(function(entry){
      var org=entry.kind==='ROR'&&entry.status==='OK'&&entry.data&&entry.data.organization;
      if(!org||org.countries.length!==1||(org.status&&org.status!=='active'))return;
      var country=org.countries[0];
      [org.name].concat(org.names||[]).forEach(function(label){
        add(label,{name:org.name,country:country.name,code:country.code,ror:arcCollabRorId_(org.id)});
      });
    });
    ctx.verifiedInstitutions=aliases;
  }
  var matches=ctx.verifiedInstitutions.get(lookup);
  return matches&&matches.size===1?matches.values().next().value:null;
}
function arcCollabAuthor_(author,ctx) {
  var assessed=arcCollabAssessAuthorAffiliations_(author,ctx);
  if(assessed.countryConflict||!author.affiliationSources||!/^(?:AFFILIATION_REVIEW|PENDING_ROR)$/.test(assessed.status))
    return assessed;
  // The combined record may include incomplete extra text. Accept a complete source for the
  // matched author after checking all combined evidence for a Japanese country or a conflict.
  for(var i=0;i<author.affiliationSources.length;i++){
    var source=author.affiliationSources[i];
    var single=arcCollabAssessAuthorAffiliations_(Object.assign({},author,{affiliations:source.affiliations}),ctx);
    if(single.status==='EXCLUDED_JAPAN')return single;
    if(single.status==='OVERSEAS_REPORTED'){
      single.metadataSources=[source.name];
      return single;
    }
  }
  return assessed;
}

function arcCollabAssessAuthorAffiliations_(author,ctx) {
  if(author.affiliations.some(function(a){return arcCollabJapanHint_(a.name);}))
    return {status:'EXCLUDED_JAPAN',reason:'At least one Japanese affiliation is reported; the whole author is excluded on this paper.'};
  if(author.reviewStatus)return {status:author.reviewStatus,reason:author.reviewReason||'Author metadata needs review.'};
  if(!author.affiliations.length)return {status:'MISSING_AFFILIATIONS',reason:'No usable author affiliation is provided by the available metadata sources.'};
  var affiliationsToAssess=arcCollabMergeUniversitySubunits_(author.affiliations);
  var results=arcCollabAssessPaperAddresses_(affiliationsToAssess,ctx);
  if(results.some(function(r){return r.status==='JAPAN';}))return {status:'EXCLUDED_JAPAN',reason:'At least one Japanese affiliation is reported; all this author\'s institutions are excluded on this paper.'};
  if(results.some(function(r){return r.countryConflict;}))
    return {status:'AFFILIATION_REVIEW',countryConflict:true,reason:'The same institution address lists conflicting countries.'};
  if(results.some(function(r){return r.status==='PENDING';}))return {status:'PENDING_ROR',reason:'Institution queries remain pending. Rerun to continue.'};
  var unresolved=results.filter(function(r){return r.status!=='OVERSEAS';});
  if(unresolved.length)return {status:'AFFILIATION_REVIEW',reason:arcCollabUnique_(unresolved.map(function(r){return r.reason;})).join(' ')};
  var affiliations=arcCollabConsolidateAffiliations_(results.flatMap(function(r){return r.affiliations||[r.affiliation];}));
  return {status:'OVERSEAS_REPORTED',affiliations:affiliations,stale:results.some(function(r){return r.stale;})};
}

/** Upgrade only the exact prior layouts. Moving columns preserves cells and formatting. */
function arcCollabPrepareLayouts_(ss,cfg) {
  var movedLegacy=ARC_COLLAB_RESULT_COLUMN_ORDER_.map(function(i){return ARC_COLLAB_LEGACY_RESULT_HEADERS_[i];});
  var specs=[{name:cfg.resultSheet,headers:ARC_COLLAB_RESULT_HEADERS_,legacy:ARC_COLLAB_LEGACY_RESULT_HEADERS_,moved:movedLegacy},
    {name:cfg.checkSheet,headers:ARC_COLLAB_CHECK_HEADERS_,legacy:ARC_COLLAB_LEGACY_CHECK_HEADERS_},
    {name:cfg.cacheSheet,headers:ARC_COLLAB_CACHE_HEADERS_}];
  function same(a,b){return b&&a.length===b.length&&a.every(function(v,i){return arcCollabText_(v)===b[i];});}
  // Validate every destination before changing any of them.
  specs.forEach(function(spec){
    spec.sheet=ss.getSheetByName(spec.name);
    if(!spec.sheet||!spec.sheet.getLastRow())return;
    var current=spec.sheet.getRange(1,1,1,Math.max(spec.headers.length,spec.sheet.getLastColumn())).getValues()[0];
    if(same(current,spec.headers))return;
    if(same(current,spec.legacy))spec.upgrade='legacy';
    else if(same(current,spec.moved))spec.upgrade='moved';
    else arcCollabValidateOutput_(spec.sheet,spec.headers);
  });
  specs.forEach(function(spec){
    if(!spec.upgrade)return;
    if(spec.name===cfg.resultSheet&&spec.upgrade==='legacy')
      spec.sheet.moveColumns(spec.sheet.getRange(1,8,1,7),3);
    spec.sheet.getRange(1,1,1,spec.headers.length).setValues([spec.headers]);
  });
}
function arcCollabValidateOutput_(sheet,headers,previousHeaders) {
  if(!sheet||!sheet.getLastRow())return;
  var existing=sheet.getRange(1,1,1,sheet.getLastColumn()).getValues()[0].map(arcCollabText_);
  function matches(expected){
    return expected&&expected.length===existing.length&&expected.every(function(h,i){return h===existing[i];});
  }
  if(!matches(headers)&&!(typeof previousHeaders==='function'?previousHeaders(existing):matches(previousHeaders)))
    throw Error('Existing '+sheet.getName()+' has a different layout. Rename that tab or use another configured output name.');
}
function arcCollabSafeCell_(value) {
  // Treat external strings as literal text, never as spreadsheet formulas.
  var text=arcCollabText_(value);
  if(text.length>44000)throw Error('A result cell is too long; existing output was not cleared.');
  return /^[=+@-]/.test(text)?"'"+text:text;
}
function arcCollabUniqueChecks_(rows) {
  var seen=Object.create(null);
  return rows.filter(function(row){
    var key=JSON.stringify([row[1],row[4]||[row[2],row[3]],row[6]||row[5],row[7],row[9]]);
    if(seen[key])return false;seen[key]=true;return true;
  });
}
function arcCollabResultKeys_(row,useInstitutionName) {
  var member=arcCollabText_(row[1]),doi=arcCollabDoi_(row[12]);
  var name=arcCollabPersonKey_(row[2]),position=arcCollabText_(row[17]);
  var institution=(!useInstitutionName&&arcCollabRorId_(row[8]))||arcCollabPersonKey_(row[4]);
  if(!member||!doi||!name||!institution)throw Error('A Collaboration row is missing its member, DOI, author or institution key.');
  var base=[member,doi,institution,arcCollabText_(row[6]).toUpperCase()];
  var keys=[JSON.stringify(base.concat(['name',name,position]))],orcid=arcCollabOrcid_(row[3]);
  if(orcid)keys.push(JSON.stringify(base.concat(['orcid',orcid])));
  return keys;
}
/** Write only genuinely new rows. Native row insertion preserves existing cells/notes. */
function arcCollabAppendResults_(ss,cfg,candidates,memberOrder,note) {
  var headers=ARC_COLLAB_RESULT_HEADERS_,sheet=ss.getSheetByName(cfg.resultSheet)||ss.insertSheet(cfg.resultSheet);
  arcCollabValidateOutput_(sheet,headers);
  if(!sheet.getLastRow())sheet.getRange(1,1,1,headers.length).setValues([headers]);
  var last=sheet.getLastRow(),stored=last>1?sheet.getRange(2,1,last-1,headers.length).getValues():[];
  var old=[],seen=Object.create(null),fresh=[],rawFresh=[],totals=Object.create(null),byMember=Object.create(null);
  var namesWithRor=Object.create(null),namesWithoutRor=Object.create(null);
  function remember(row,keys){
    keys.forEach(function(key){seen[key]=true;});
    var names=arcCollabRorId_(row[8])?namesWithRor:namesWithoutRor;
    arcCollabResultKeys_(row,true).forEach(function(key){names[key]=true;});
  }
  stored.forEach(function(row,index){
    if(row.every(function(v){return v===''||v===null;}))return;
    remember(row,arcCollabResultKeys_(row));
    old.push({row:row,offset:index});totals[row[1]]=(totals[row[1]]||0)+1;
  });
  candidates.forEach(function(row){
    var keys=arcCollabResultKeys_(row);
    if(keys.some(function(key){return seen[key];}))return;
    // Match the same institution name across sources when one version lacks a ROR ID.
    var alternate=arcCollabRorId_(row[8])?namesWithoutRor:namesWithRor;
    if(arcCollabResultKeys_(row,true).some(function(key){return alternate[key];}))return;
    remember(row,keys);
    // Validate all external values before inserting anything into the result body.
    var values=row.map(function(v){return typeof v==='number'?v:arcCollabSafeCell_(v);});
    fresh.push(values);rawFresh.push(row);
    byMember[row[1]]=(byMember[row[1]]||0)+1;totals[row[1]]=(totals[row[1]]||0)+1;
  });
  function compare(a,b){
    var ar=memberOrder[a[1]],br=memberOrder[b[1]];
    ar=ar===undefined?100000:ar;br=br===undefined?100000:br;
    var ad=arcCollabDate_(a[9]),bd=arcCollabDate_(b[9]);
    return ar-br||(ar===100000?String(a[1]).localeCompare(String(b[1])):0)||
      String(bd?bd.first:'').localeCompare(String(ad?ad.first:''))||String(a[12]).localeCompare(String(b[12]))||
      Number(a[17])-Number(b[17])||String(a[4]).localeCompare(String(b[4]));
  }
  fresh.sort(compare);
  var slots=Object.create(null);
  fresh.forEach(function(row){
    var at=old.length;
    for(var i=0;i<old.length;i++)if(compare(row,old[i].row)<0){at=i;break;}
    (slots[at]||(slots[at]=[])).push(row);
  });
  Object.keys(slots).map(Number).sort(function(a,b){return b-a;}).forEach(function(index){
    var group=slots[index],at=index===old.length?last+1:old[index].offset+2;
    if(index<old.length)sheet.insertRowsBefore(at,group.length);
    else if(sheet.getMaxRows()<at+group.length-1)sheet.insertRowsAfter(sheet.getMaxRows(),at+group.length-1-sheet.getMaxRows());
    sheet.getRange(at,1,group.length,headers.length).setValues(group);
  });
  var total=old.length+fresh.length;
  if(fresh.length||!old.length)arcCollabFormat_(sheet,cfg.resultSheet,headers,total,note);
  else sheet.getRange(1,1).setNote(note);
  var resultRows=old.map(function(item){return item.row;}).concat(rawFresh);
  arcCollabSupersedeInstitutionPlaceholders_(sheet,resultRows);
  return {existing:old.length,added:fresh.length,total:total,byMember:byMember,totals:totals,
    rows:resultRows};
}

function arcCollabSupersedeInstitutionPlaceholders_(sheet,rows) {
  function confirmed(row){return /^OVERSEAS_REPORTED(?:_STALE)?$/.test(arcCollabText_(row[15]));}
  function placeholderKey(row){
    var copy=row.slice();copy[4]=ARC_COLLAB_PENDING_INSTITUTION_;copy[8]='';
    return arcCollabResultKeys_(copy);
  }
  function addressKeys(row){return arcCollabUnique_(arcCollabText_(row[7]).split('\n').map(arcCollabPersonKey_));}
  var pending=rows.filter(function(row){return row[4]===ARC_COLLAB_PENDING_INSTITUTION_&&confirmed(row);});
  if(!pending.length)return;
  var namedAddresses=new Map();
  rows.forEach(function(row){
    if(row[4]===ARC_COLLAB_PENDING_INSTITUTION_||!confirmed(row))return;
    var addresses=addressKeys(row);
    if(!addresses.length)return;
    placeholderKey(row).forEach(function(key){
      if(!namedAddresses.has(key))namedAddresses.set(key,new Set());
      addresses.forEach(function(address){namedAddresses.get(key).add(address);});
    });
  });
  function superseded(row){
    if(row[4]!==ARC_COLLAB_PENDING_INSTITUTION_||!confirmed(row))return false;
    var addresses=addressKeys(row);
    return addresses.length>0&&placeholderKey(row).some(function(key){
      var named=namedAddresses.get(key);
      return named&&addresses.every(function(address){return named.has(address);});
    });
  }
  if(!pending.some(superseded))return;
  sheet.getRange(2,1,sheet.getLastRow()-1,ARC_COLLAB_RESULT_HEADERS_.length).getValues().forEach(function(row,index){
    if(superseded(row))sheet.getRange(index+2,16).setValue('SUPERSEDED_INSTITUTION_LABEL');
  });
  pending.forEach(function(row){if(superseded(row))row[15]='SUPERSEDED_INSTITUTION_LABEL';});
}
function arcCollabWrite_(ss,name,headers,rows,note,previousHeaders) {
  var values=[headers].concat(rows).map(function(row){return row.map(function(v){return typeof v==='number'?v:arcCollabSafeCell_(v);});});
  var sheet=ss.getSheetByName(name)||ss.insertSheet(name),oldRows=sheet.getLastRow(),oldColumns=sheet.getLastColumn();
  arcCollabValidateOutput_(sheet,headers,previousHeaders);
  if(sheet.getMaxRows()<values.length)sheet.insertRowsAfter(sheet.getMaxRows(),values.length-sheet.getMaxRows());
  if(sheet.getMaxColumns()<headers.length)sheet.insertColumnsAfter(sheet.getMaxColumns(),headers.length-sheet.getMaxColumns());
  // One batch replaces the table; trailing old data is removed only after success.
  sheet.getRange(1,1,values.length,headers.length).setValues(values);
  if(oldRows>values.length)sheet.getRange(values.length+1,1,oldRows-values.length,headers.length).clearContent();
  if(oldRows&&oldColumns>headers.length)sheet.getRange(1,headers.length+1,oldRows,oldColumns-headers.length).clearContent();
  arcCollabFormat_(sheet,name,headers,rows.length,note);
  return sheet;
}
function arcCollabFormat_(sheet,name,headers,rowCount,note) {
  sheet.setFrozenRows(1);
  sheet.getRange(1,1,1,headers.length).setFontWeight('bold').setBackground('#174b46').setFontColor('#ffffff').setWrap(true);
  sheet.setRowHeight(1,42);
  if(name!==ARC_COLLAB_CONFIG.cacheSheet){
    sheet.setColumnWidths(1,headers.length,150);
    sheet.getRange(1,1).setNote(note);
    var filter=sheet.getFilter();if(filter)filter.remove();
    sheet.getRange(1,1,rowCount+1,headers.length).createFilter();
    if(rowCount)sheet.getRange(2,1,rowCount,headers.length).setVerticalAlignment('top').setWrap(true);
    if(name===ARC_COLLAB_CONFIG.resultSheet){
      sheet.setColumnWidth(3,190);sheet.setColumnWidth(4,180);sheet.setColumnWidth(5,280);
      sheet.setColumnWidth(8,360);sheet.setColumnWidth(11,330);sheet.setColumnWidth(15,280);
    }else if(name===ARC_COLLAB_CONFIG.checkSheet){
      sheet.setColumnWidth(4,330);sheet.setColumnWidth(9,380);sheet.setColumnWidth(10,380);
    }else if(name===ARC_COLLAB_CONFIG.collaboratorSheet){
      sheet.setColumnWidth(5,220);sheet.setColumnWidth(6,270);sheet.setColumnWidth(7,90);
      sheet.setColumnWidth(8,200);sheet.setColumnWidth(9,380);sheet.setColumnWidth(10,250);
    }else if(name===ARC_COLLAB_CONFIG.institutionSheet){
      sheet.setColumnWidth(5,300);sheet.setColumnWidth(7,210);sheet.setColumnWidth(9,220);
    }else if(name===ARC_COLLAB_CONFIG.targetInstitutionSheet){
      sheet.setColumnWidth(6,320);sheet.setColumnWidth(7,210);
    }else if(name===ARC_COLLAB_CONFIG.targetEvidenceSheet){
      sheet.setColumnWidth(5,320);sheet.setColumnWidth(10,370);sheet.setColumnWidth(12,330);
      sheet.setColumnWidth(14,350);
    }else if(name===ARC_COLLAB_CONFIG.sharedCollaboratorSheet){
      sheet.setColumnWidth(1,220);sheet.setColumnWidth(2,265);sheet.setColumnWidth(3,340);
      sheet.setColumnWidth(6,310);sheet.setColumnWidth(8,220);
    }
  }
  return sheet;
}
function arcCollabSaveCache_(ctx) {
  if(!ctx.dirty)return;
  var rows=Object.keys(ctx.cache).sort().map(function(key){
    var r=ctx.cache[key];return [r.kind,r.key,r.status,r.fetchedAt,r.retryAt,r.data===null?'':JSON.stringify(r.data),r.error,r.attemptAt];
  });
  var sheet=arcCollabWrite_(ctx.ss,ctx.cfg.cacheSheet,ARC_COLLAB_CACHE_HEADERS_,rows,'Internal public-metadata cache. No credentials.');
  if(!sheet.isSheetHidden())sheet.hideSheet();
}

function arcCollabOpenAlexUrl_(job) {
  var doiPath=job.doi.split('/').map(encodeURIComponent).join('/');
  return 'https://api.openalex.org/works/https://doi.org/'+doiPath;
}

function arcCollabOpenAlexWork_(job,ctx) {
  return arcCollabFetch_('OPENALEX',job.doi,arcCollabOpenAlexUrl_(job),function(work){
    if(!work||arcCollabDoi_(work.doi)!==job.doi)throw Error('ARC_COLLAB_OPENALEX_DOI_MISMATCH');
    if(!/^https:\/\/openalex\.org\/W\d+$/.test(work.id))
      throw Error('ARC_COLLAB_OPENALEX_INVALID_WORK');
    if(work.is_retracted)throw Error('ARC_COLLAB_OPENALEX_RETRACTED');
    var incomplete=!Array.isArray(work.authorships)||work.is_authors_truncated||
      work.authors_count>work.authorships.length;
    return {id:work.id,funders:arcCollabTargetFunders_(work.funders),authorsIncomplete:!!incomplete,
      authors:incomplete?[]:work.authorships.map(arcCollabOpenAlexAuthorship_)};
  },ctx);
}

/** Fill an identified author's missing affiliations using the exact paper DOI. */
function arcCollabOpenAlexFallback_(job,paper,author,ctx) {
  var response=arcCollabOpenAlexWork_(job,ctx);
  var result={sourceUrl:response.data?response.data.id:arcCollabOpenAlexUrl_(job),
    fetchedAt:response.fetchedAt,stale:!!response.stale};
  if(!response.data){
    var pending=/^PENDING_|^RATE_LIMITED$/.test(response.status);
    result.status=pending?'PENDING_OPENALEX':response.status==='NOT_FOUND'?'MISSING_AFFILIATIONS':'OPENALEX_LOOKUP_REVIEW';
    result.reason=response.error||response.status;
    return result;
  }
  if(response.data.authorsIncomplete){
    result.status='OPENALEX_LOOKUP_REVIEW';
    result.reason='OpenAlex author list is incomplete.';
    return result;
  }
  var matched=arcCollabOpenAlexMatch_(paper.authors,author,response.data.authors);
  if(!matched){
    result.status='OPENALEX_AUTHOR_MATCH_REVIEW';
    result.reason='OpenAlex did not return a unique author identity with consistent ORCIDs.';
    return result;
  }
  result.raw=matched.raw.join('\n');
  if(matched.institutions.some(function(item){return item.code==='JP'||arcCollabJapanHint_(item.name);})||
     matched.raw.some(arcCollabJapanHint_)){
    result.status='EXCLUDED_JAPAN';
    result.reason='OpenAlex reports a Japanese affiliation for this author on this paper.';
    return result;
  }
  if(!matched.institutions.length&&!matched.raw.length){
    result.status='MISSING_AFFILIATIONS';
    result.reason='OpenAlex has no institution or affiliation text for this author.';
    return result;
  }
  var affiliations=[],unresolved=false;
  matched.institutions.forEach(function(item){
    if(item.code){
      affiliations.push({name:item.name||ARC_COLLAB_PENDING_INSTITUTION_,
        country:arcCollabRegionName_(item.code),code:item.code,ror:item.ror,raw:item.raw,method:'OPENALEX'});
      return;
    }
    var countries=arcCollabCountryOnlyAffiliations_(item.raw,'OPENALEX_ADDRESS_COUNTRY_ONLY');
    if(!countries.length)unresolved=true;
    affiliations=affiliations.concat(countries);
  });
  // Older cache entries keep the raw addresses for each mapped institution in a newline-separated field.
  var unmapped=matched.unmappedRaw;
  if(!unmapped){
    var mapped=new Set(matched.institutions.flatMap(function(item){return item.raw.split('\n');}));
    unmapped=matched.raw.filter(function(raw){return !mapped.has(raw);});
  }
  unmapped.forEach(function(raw){
    var countries=arcCollabCountryOnlyAffiliations_(raw,'OPENALEX_ADDRESS_COUNTRY_ONLY');
    if(!countries.length)unresolved=true;
    affiliations=affiliations.concat(countries);
  });
  if(affiliations.some(function(item){return item.code==='JP';})){
    result.status='EXCLUDED_JAPAN';
    result.reason='OpenAlex reports a Japanese affiliation for this author on this paper.';
    return result;
  }
  if(unresolved||!affiliations.length){
    result.status='AFFILIATION_REVIEW';
    result.reason='At least one OpenAlex affiliation has an unconfirmed country.';
    return result;
  }
  result.affiliations=arcCollabConsolidateAffiliations_(affiliations);
  result.status='OVERSEAS_REPORTED';
  return result;
}

function arcCollabOpenAlexAuthorship_(authorship) {
  var author=authorship.author||{};
  var orcids=arcCollabUnique_([authorship.raw_orcid,author.orcid].map(arcCollabOrcid_));
  var mappings=authorship.affiliations||[];
  var raw=arcCollabUnique_((authorship.raw_affiliation_strings||[]).concat(
    mappings.map(function(entry){return entry.raw_affiliation_string;})
  ).map(arcCollabText_));
  var mappedRaw=Object.create(null);
  var institutions=(authorship.institutions||[]).map(function(item){
    var code=arcCollabText_(item.country_code).toUpperCase();
    var strings=arcCollabUnique_(mappings.filter(function(entry){
      return item.id&&(entry.institution_ids||[]).indexOf(item.id)>=0;
    }).map(function(entry){return arcCollabText_(entry.raw_affiliation_string);}));
    strings.forEach(function(value){mappedRaw[value]=true;});
    return {name:arcCollabText_(item.display_name),code:/^[A-Z]{2}$/.test(code)?code:'',
      ror:arcCollabRorId_(item.ror),raw:strings.join('\n')};
  });
  return {names:arcCollabUnique_([authorship.raw_author_name,author.display_name].map(arcCollabPubMedNameKey_)),
    orcids:orcids,raw:raw,institutions:institutions,unmappedRaw:raw.filter(function(value){return !mappedRaw[value];})};
}

function arcCollabOpenAlexMatch_(authors,author,openAlexAuthors) {
  if(author.orcid){
    var sameOrcid=openAlexAuthors.filter(function(item){return item.orcids.indexOf(author.orcid)>=0;});
    if(sameOrcid.length){
      return sameOrcid.length===1&&sameOrcid[0].orcids.length===1&&
        authors.filter(function(item){return item.orcid===author.orcid;}).length===1?sameOrcid[0]:null;
    }
  }
  var name=arcCollabPubMedNameKey_(author.name);
  if(!name||authors.filter(function(item){return arcCollabPubMedNameKey_(item.name)===name;}).length!==1)return null;
  var matches=openAlexAuthors.filter(function(item){return item.names.indexOf(name)>=0;});
  if(matches.length!==1||matches[0].orcids.length>1||
    (author.orcid&&matches[0].orcids.length&&matches[0].orcids[0]!==author.orcid))return null;
  var matched=matches[0];
  if(authors.some(function(item){return item!==author&&(
    matched.names.indexOf(arcCollabPubMedNameKey_(item.name))>=0||
    (item.orcid&&matched.orcids.indexOf(item.orcid)>=0));
  }))return null;
  return matched;
}

function arcCollabOpenAlexRetryDelay_(response) {
  var reason='';
  try{reason=JSON.parse(response.getContentText()).reason;}catch(e){}
  if(reason==='daily_budget'){
    var nextDay=new Date();
    nextDay.setUTCHours(24,1,0,0);
    return nextDay.getTime()-Date.now();
  }
  var headers=response.getAllHeaders();
  var name=Object.keys(headers).find(function(key){return key.toLowerCase()==='retry-after';});
  if(!name)return 15*60000;
  var value=String(headers[name]).trim();
  var milliseconds=/^\d+$/.test(value)?Number(value)*1000:Date.parse(value)-Date.now();
  return Number.isFinite(milliseconds)?Math.max(1000,milliseconds):15*60000;
}

var ARC_COLLAB_SUMMARY_HEADERS_ = [
  'Researcher','researchmap ID','Period Start','Period End','Total Papers',
  'Internationally Coauthored Papers','International Coauthorship Rate',
  'Unique International Collaborators','Provisional Collaborator Identities'
];
var ARC_COLLAB_ANNUAL_HEADERS_ = [
  'Total Papers','Internationally Coauthored Papers','International Coauthorship Rate','Unique International Collaborators'
];
var ARC_COLLAB_PREVIOUS_COLLABORATOR_HEADERS_ = [
  'Researcher','researchmap ID','Period Start','Period End','International Collaborator','ORCID',
  'Papers with This Collaborator','Identity Basis'
];
var ARC_COLLAB_COLLABORATOR_HEADERS_ = [
  'Researcher','researchmap ID','Period Start','Period End','International Collaborator','ORCID',
  'Count','Affiliation Country / Region','Institutions Reported in Papers','Identity Basis'
];
var ARC_COLLAB_COUNTRY_HEADERS_ = [
  'Researcher','researchmap ID','Period Start','Period End','Affiliation Country / Region','Country Code',
  'Internationally Coauthored Papers','Unique International Collaborators'
];
var ARC_COLLAB_INSTITUTION_HEADERS_ = [
  'Researcher','researchmap ID','Period Start','Period End','Institution / University','Institution Type',
  'Affiliation Country / Region','Country Code','ROR','Internationally Coauthored Papers','Unique International Collaborators'
];
var ARC_COLLAB_SHARED_HEADERS_ = [
  'International Collaborator','ORCID','Institutions Reported in Papers','Affiliation Country / Region',
  'Connected Researcher Count','Connected Researchers (Joint Papers)','Distinct Joint Papers','Identity Basis'
];

var ARC_COLLAB_TARGET_INSTITUTIONS_ = [
  {
    label:'JIRCAS', name:'Japan International Research Center for Agricultural Sciences',
    ror:'https://ror.org/005pdtr14',
    funderDoi:'10.13039/501100009472',openAlexFunder:'F4320335393',
    namePattern:/\bjapan international research cent(?:er|re) for agricultural sciences?\b|国際農林水産業研究センター|国際農研/i,
    shortPattern:/^jircas(?: (?:tropical agriculture research front|southeast asia (?:liaison )?(?:office|hub)))?$/i
  },
  {
    label:'JICA', name:'Japan International Cooperation Agency',
    ror:'https://ror.org/022es3t03',
    funderDoi:'10.13039/501100004532',openAlexFunder:'F4320322716',
    namePattern:/\bjapan international co-?operation agency\b|国際協力機構|緒方貞子平和開発研究所|\bogata sadako research institute for peace and development\b/i,
    shortPattern:/^jica(?: research institute|[- ]ri| ogata(?: sadako research institute(?: for peace and development)?)?| [a-z][a-z -]* office)?$/i
  }
];
var ARC_COLLAB_TARGET_PREFIX_ = [
  'Researcher','researchmap ID','Period Start','Period End','Institution','Institution Name','ROR'
];
var ARC_COLLAB_TARGET_METRICS_ = ['Affiliation Papers','Funding Papers','Combined Papers'];
var ARC_COLLAB_TARGET_COVERAGE_ = ['Unique Coauthors','Pending DOIs','DOIs With Incomplete Evidence'];
var ARC_COLLAB_PREVIOUS_TARGET_EVIDENCE_HEADERS_ = [
  'Researcher','researchmap ID','Institution','Publication Date','Paper Title','DOI','Coauthor',
  'ORCID','Author Position','Affiliation Evidence','Evidence Sources','Source URLs'
];
var ARC_COLLAB_TARGET_EVIDENCE_HEADERS_ = ARC_COLLAB_PREVIOUS_TARGET_EVIDENCE_HEADERS_.concat(
  ['Evidence Type','Funding Evidence']);

function arcCollabTargetHeaders_(years,legacy) {
  var metrics=legacy?['Joint Papers']:ARC_COLLAB_TARGET_METRICS_;
  var headers=ARC_COLLAB_TARGET_PREFIX_.concat(metrics,ARC_COLLAB_TARGET_COVERAGE_);
  years.forEach(function(year){
    metrics.forEach(function(metric){headers.push(year+' '+metric);});
  });
  return headers;
}

function arcCollabIsTargetLayout_(headers) {
  var legacy=headers[ARC_COLLAB_TARGET_PREFIX_.length]==='Joint Papers';
  var start=arcCollabTargetHeaders_([],legacy).length;
  var width=legacy?1:ARC_COLLAB_TARGET_METRICS_.length;
  var first=/^(\d{4}) /.exec(headers[start]||'');
  if(!first||(headers.length-start)%width!==0)return false;
  var years=[];
  for(var i=0;i<(headers.length-start)/width;i++)years.push(Number(first[1])+i);
  return arcCollabTargetHeaders_(years,legacy).every(function(label,index){return label===headers[index];});
}

/** Normalize only structured funder records. A project name alone does not identify its funders. */
function arcCollabTargetFunders_(records) {
  var matches=[];
  if(!Array.isArray(records))return matches;
  records.forEach(function(record){
    if(!record||typeof record!=='object')return;
    var name=arcCollabText_(record.display_name||record.name).normalize('NFKC').replace(/\s+/g,' ');
    var ids=[record.ror,record.DOI].concat(Array.isArray(record.id)?record.id:[record.id]);
    var identifiers=arcCollabUnique_(ids.map(function(value){
      return arcCollabText_(value&&typeof value==='object'?value.id:value);
    }));
    ARC_COLLAB_TARGET_INSTITUTIONS_.forEach(function(target){
      var identified=identifiers.some(function(id){
        return arcCollabRorId_(id)===target.ror||arcCollabDoi_(id)===target.funderDoi||
          id.replace(/^https?:\/\/openalex\.org\//i,'').toUpperCase()===target.openAlexFunder;
      });
      if(!identified&&!target.namePattern.test(name)&&!target.shortPattern.test(name))return;
      matches.push({label:target.label,evidence:[name].concat(identifiers).filter(Boolean).join(' | ')});
    });
  });
  return matches;
}

function arcCollabFundingByTarget_(crossref,openAlex,doi) {
  var matches=new Map();
  function collect(response,source,url){
    if(!response||!response.data)return;
    (response.data.funders||[]).forEach(function(funder){
      if(!matches.has(funder.label))matches.set(funder.label,{sources:[],urls:[],details:[]});
      var match=matches.get(funder.label);
      match.sources.push(source);
      match.urls.push(url);
      match.details.push(source+' — '+funder.evidence);
    });
  }
  collect(crossref,'Crossref','https://api.crossref.org/works/'+encodeURIComponent(doi));
  if(openAlex&&openAlex.data)collect(openAlex,'OpenAlex',openAlex.data.id);
  return matches;
}

function arcCollabTargetPaperCounts_(affiliations,funding) {
  var authorshipDois=new Set(affiliations.map(function(hit){return hit.doi;}));
  var fundingDois=new Set(funding.map(function(hit){return hit.doi;}));
  var combined=new Set(authorshipDois);
  fundingDois.forEach(function(doi){combined.add(doi);});
  return [authorshipDois.size,fundingDois.size,combined.size];
}

function arcCollabTargetMatches_(label,ids) {
  var text=arcCollabText_(label).normalize('NFKC');
  var parts=text.split(/[,、;；\n]+/).map(function(part){return part.replace(/\s+/g,' ').trim().replace(/[.。]$/,'');});
  return ARC_COLLAB_TARGET_INSTITUTIONS_.filter(function(target){
    if(ids.indexOf(target.ror)>=0)return true;
    return parts.some(function(part){
      // Authors can report a country-office affiliation. Project or support language is not evidence of affiliation.
      if(/\b(?:fund(?:ed|ing)|support(?:ed)?|sponsor(?:ed|ship)?|acknowledg\w*|scholarship|project|program(?:me)?|grant)\b/i.test(part))return false;
      return target.namePattern.test(part)||target.shortPattern.test(part);
    });
  });
}

/** Use the same per-paper scope and author verification as the main report. */
function arcCollabTargetAnalysis_(input,papers,correctionDois,ctx,checks) {
  var byMember=new Map(input.members.map(function(member){
    return [member.id,{pending:0,incomplete:0,hits:new Map(),funding:new Map()}];
  }));
  var evidence=[];
  papers.forEach(function(item){
    var job=item.job,metadata=item.metadata;
    if(correctionDois.has(job.doi))return;
    var group=byMember.get(job.member.id);
    var authors=metadata.data?metadata.data.authors:[];
    var eligible=authors.map(function(author,index){return {author:author,position:String(index+1)};})
      .filter(function(entry){return !input.memberNames[arcCollabPersonKey_(entry.author.name)];});
    var incomplete=!authors.length||metadata.stale||metadata.notices.some(function(notice){
      return /AUTHOR_LIST_DIFFERENCE|CORRECTION_NOTICE/.test(notice.status);
    });
    var pending=/^PENDING_|^RATE_LIMITED$/.test(metadata.status)||metadata.notices.some(function(notice){
      return /^PENDING_/.test(notice.status);
    });
    var reasons=[];
    // The per-run fetch memo reuses the Crossref response even when PubMed supplied the authors.
    var crossref=arcCollabPaper_(job.doi,ctx);
    var supplemental=ctx.cfg.enableOpenAlex?arcCollabOpenAlexWork_(job,ctx):null;
    function checkCoverage(source,response){
      var status=response.refreshStatus||response.status;
      if(/^PENDING_|^RATE_LIMITED$/.test(status))pending=true;
      if(!response.data||response.stale||!Array.isArray(response.data.funders)){
        incomplete=true;
        reasons.push(source+': '+(response.error||status));
      }
    }
    checkCoverage('Crossref',crossref);
    if(supplemental)checkCoverage('OpenAlex',supplemental);
    var candidates=new Map();
    if(supplemental&&supplemental.data){
      if(supplemental.data.authorsIncomplete||supplemental.data.authors.length!==authors.length)incomplete=true;
      supplemental.data.authors.forEach(function(author){
        var affiliations=author.raw.map(function(raw){return {label:raw,raw:raw,ids:[]};});
        author.institutions.forEach(function(institution){
          affiliations.push({label:institution.name,raw:institution.raw||institution.name,ids:[institution.ror]});
        });
        var targetEvidence=affiliations.flatMap(function(affiliation){
          return arcCollabTargetMatches_(affiliation.label,affiliation.ids).map(function(target){
            return {target:target,raw:affiliation.raw||target.ror};
          });
        });
        if(targetEvidence.length)candidates.set(author,targetEvidence);
      });
    }
    var correctionReview=metadata.notices.some(function(notice){return notice.status==='PUBMED_CORRECTION_NOTICE';});
    if(correctionReview||supplemental&&supplemental.status==='OPENALEX_RETRACTED'){
      incomplete=true;
      reasons.push('A correction or retraction notice requires review. Target matches were held for review.');
    }else{
      // Funding belongs to the DOI, including papers without a usable author list.
      var funding=arcCollabFundingByTarget_(crossref,supplemental,job.doi);
      funding.forEach(function(match,label){
        if(!group.funding.has(label))group.funding.set(label,[]);
        group.funding.get(label).push({doi:job.doi,year:job.year});
        evidence.push([job.member.name,job.member.id,label,job.date,job.title||(metadata.data&&metadata.data.title)||'',
          job.doi,'','','','',arcCollabUnique_(match.sources).join(' + '),arcCollabUnique_(match.urls).join('\n'),
          'Funding',arcCollabUnique_(match.details).join('\n')]);
      });
      var mappedCandidates=new Set();
      eligible.forEach(function(entry){
        var author=entry.author, aff=author.affiliations||[];
        if(author.reviewStatus){
          incomplete=true;
          return;
        }
        var matches=new Map();
        function record(target,raw,source,urls){
          if(!matches.has(target.label))matches.set(target.label,{target:target,raw:[],sources:[],urls:[]});
          var match=matches.get(target.label);
          match.raw.push(raw);
          match.sources.push(source);
          match.urls=match.urls.concat(urls);
        }
        var sources=author.affiliationSources||[
          {name:(author.metadataSources||['Crossref']).join(' + '),affiliations:aff}
        ];
        sources.forEach(function(source){
          var urls=(author.sourceUrls||job.sourceUrls||[]).filter(function(url){
            return source.name==='PubMed'?url.indexOf('pubmed.ncbi.nlm.nih.gov/')>=0:
              source.name==='Crossref'?url.indexOf('api.crossref.org/')>=0:true;
          });
          source.affiliations.forEach(function(affiliation){
            arcCollabTargetMatches_(affiliation.name,affiliation.rorIds).forEach(function(target){
              record(target,affiliation.name||target.ror,source.name,urls);
            });
          });
        });
        var matched=supplemental&&supplemental.data?
          arcCollabOpenAlexMatch_(authors,author,supplemental.data.authors):null;
        if(!aff.length&&(!matched||(!matched.raw.length&&!matched.institutions.length)))incomplete=true;
        if(matched&&candidates.has(matched)){
          mappedCandidates.add(matched);
          candidates.get(matched).forEach(function(match){
            record(match.target,match.raw,'OpenAlex',[supplemental.data.id]);
          });
        }
        matches.forEach(function(match,label){
          if(!group.hits.has(label))group.hits.set(label,[]);
          group.hits.get(label).push({doi:job.doi,year:job.year,position:entry.position,
            name:author.name,nameKey:arcCollabPersonKey_(author.name),orcid:author.orcid||(matched&&matched.orcids[0])||'',
            institution:label});
          evidence.push([job.member.name,job.member.id,label,job.date,job.title||(metadata.data&&metadata.data.title)||'',
            job.doi,author.name,author.orcid||(matched&&matched.orcids[0])||'',Number(entry.position),
            arcCollabUnique_(match.raw).join('\n'),arcCollabUnique_(match.sources).join(' + '),
            arcCollabUnique_(match.urls).join('\n'),'Affiliation','']);
        });
      });
      if(Array.from(candidates.keys()).some(function(author){
        if(mappedCandidates.has(author))return false;
        return !authors.some(function(rosterAuthor){
          return input.memberNames[arcCollabPersonKey_(rosterAuthor.name)]&&
            arcCollabOpenAlexMatch_(authors,rosterAuthor,supplemental.data.authors)===author;
        });
      })){
        incomplete=true;
        reasons.push('A target affiliation in OpenAlex could not be tied to a verified coauthor.');
      }
    }
    if(pending)group.pending++;
    else if(incomplete)group.incomplete++;
    if(pending||incomplete){
      var sourceUrls=(job.sourceUrls||[]).slice();
      if(supplemental)sourceUrls.push(supplemental.data?supplemental.data.id:arcCollabOpenAlexUrl_(job));
      checks.push(arcCollabCheck_(Object.assign({},job,{sourceUrls:sourceUrls}),null,
        pending?'PENDING_TARGET_EVIDENCE':'TARGET_EVIDENCE_REVIEW',
        reasons.join(' ')||'Author, affiliation or funding metadata is incomplete or stale.','',
        supplemental&&supplemental.fetchedAt||metadata.fetchedAt));
    }
  });
  var summary=[];
  input.members.forEach(function(member){
    var group=byMember.get(member.id);
    ARC_COLLAB_TARGET_INSTITUTIONS_.forEach(function(target){
      var hits=group.hits.get(target.label)||[];
      var funded=group.funding.get(target.label)||[];
      var annual=input.years.flatMap(function(year){
        function inYear(hit){return hit.year===year;}
        return arcCollabTargetPaperCounts_(hits.filter(inYear),funded.filter(inYear));
      });
      var prefix=[member.name,member.id,input.cutoff,input.today,target.label,target.name,target.ror];
      var coverage=[arcCollabMetricCollaborators_(hits).length,group.pending,group.incomplete];
      summary.push(prefix.concat(arcCollabTargetPaperCounts_(hits,funded),coverage,annual));
    });
  });
  return {summary:summary,evidence:evidence};
}

function arcCollabSummaryHeaders_(years) {
  var annual=[];
  years.forEach(function(year){
    ARC_COLLAB_ANNUAL_HEADERS_.forEach(function(label){annual.push(year+' '+label);});
  });
  return ARC_COLLAB_SUMMARY_HEADERS_.concat(annual);
}

function arcCollabIsSummaryLayout_(headers) {
  var annualCount=headers.length-ARC_COLLAB_SUMMARY_HEADERS_.length;
  var width=ARC_COLLAB_ANNUAL_HEADERS_.length;
  if(annualCount<0||annualCount%width!==0)return false;
  var years=[];
  if(annualCount){
    var first=/^(\d{4}) Total Papers$/.exec(headers[ARC_COLLAB_SUMMARY_HEADERS_.length]);
    if(!first)return false;
    for(var i=0;i<annualCount/width;i++)years.push(Number(first[1])+i);
  }
  return arcCollabSummaryHeaders_(years).every(function(label,index){return label===headers[index];});
}

function arcCollabWriteMetrics_(ss,cfg,input,rows,correctionDois,cache) {
  var tables=arcCollabMetrics_(input,rows,correctionDois,cache);
  var summary=arcCollabWrite_(ss,cfg.summarySheet,arcCollabSummaryHeaders_(input.years),tables.summary,
    'Coverage: papers with dates fully inside this period in published_papers. Total papers include records without a usable DOI. '+
    'DOIs and researchmap record IDs are used to deduplicate papers. Known correction notices are excluded. '+
    'International papers require at least one eligible result, including previously confirmed cached results. '+
    'A confirmed overseas country is sufficient when the institution name is pending. '+
    'The rate may be understated while metadata is incomplete. A blank rate means no papers in the denominator. '+
    'Annual columns use calendar years. The most recent year ends at Period End. '+
    'Deduplicated papers with conflicting publication years count in the period total and have no annual assignment.',
    arcCollabIsSummaryLayout_);
  summary.setFrozenColumns(2);
  summary.setRowHeight(1,58);
  if(tables.summary.length){
    summary.getRange(2,7,tables.summary.length,1).setNumberFormat('0.0%');
    input.years.forEach(function(year,index){
      var rateColumn=ARC_COLLAB_SUMMARY_HEADERS_.length+index*ARC_COLLAB_ANNUAL_HEADERS_.length+3;
      summary.getRange(2,rateColumn,tables.summary.length,1).setNumberFormat('0.0%');
    });
  }
  arcCollabWrite_(ss,cfg.collaboratorSheet,ARC_COLLAB_COLLABORATOR_HEADERS_,tables.collaborators,
    'Count is the number of distinct papers shared with the researcher in this period. '+
    'Countries and institutions are deduplicated from the affiliations in those papers. Each institution is listed under its country. '+
    'Institution labels may quote the paper when a standardized organization match is unavailable. '+
    'Matching uses ORCID where available. A normalized name alone is provisional. '+
    'If a name is ambiguous, unresolved appearances are kept separate by paper or author position.',
    ARC_COLLAB_PREVIOUS_COLLABORATOR_HEADERS_);
  var groupNote='For each researcher, each DOI and each collaborator identity count once per group in the stated period. '+
    'A paper or person can appear in multiple groups. Affiliation countries come from the papers. '+
    'Unique collaborator counts include provisional identity matches, as in Collaboration_By_Collaborator. ';
  arcCollabWrite_(ss,cfg.countrySheet,ARC_COLLAB_COUNTRY_HEADERS_,tables.countries,groupNote+
    'A confirmed country counts even when the institution is unresolved.');
  arcCollabWrite_(ss,cfg.institutionSheet,ARC_COLLAB_INSTITUTION_HEADERS_,tables.institutions,groupNote+
    'Institution labels use ROR when available, recognized aliases, or the name reported in the paper. '+
    'Type is based on the institution name. Unresolved or ambiguous institution names are omitted.');
  arcCollabWrite_(ss,cfg.sharedCollaboratorSheet,ARC_COLLAB_SHARED_HEADERS_,tables.shared,
    'Period: '+input.cutoff+' through '+input.today+'. '+
    'Includes overseas collaborators with at least two distinct listed researchers. '+
    'Distinct Joint Papers counts a DOI once across all researchers. '+
    'The counts next to each researcher use distinct DOIs for that researcher. '+
    'Affiliations are those reported in the papers. Identity matching uses ORCID where available. '+
    'Normalized-name links are provisional; conflicting identities are kept separate.');
}

function arcCollabMetrics_(input,resultRows,correctionDois,cache) {
  var byMember=new Map(input.members.map(function(member){
    return [member.id,{papers:[],searchable:new Map(),appearances:[]}];
  }));
  var allAppearances=[];
  input.papers.forEach(function(paper){byMember.get(paper.memberId).papers.push(paper);});
  input.jobs.forEach(function(job){
    if(!correctionDois.has(job.doi))byMember.get(job.member.id).searchable.set(job.doi,job.year);
  });
  resultRows.forEach(function(row){
    if(!/^OVERSEAS_REPORTED(?:_STALE)?$/.test(arcCollabText_(row[15])))return;
    var memberId=arcCollabText_(row[1]),member=byMember.get(memberId),doi=arcCollabDoi_(row[12]);
    if(!member||!member.searchable.has(doi))return;
    var name=arcCollabText_(row[2]),nameKey=arcCollabPersonKey_(name);
    if(!nameKey)return;
    var countryCode=arcCollabText_(row[6]).toUpperCase();
    var country=arcCollabText_(row[5])||(/^[A-Z]{2}$/.test(countryCode)?arcCollabRegionName_(countryCode):'');
    var appearance={memberId:memberId,doi:doi,name:name,nameKey:nameKey,orcid:arcCollabOrcid_(row[3]),
      position:arcCollabText_(row[17]),country:country,countryCode:countryCode,
      institution:arcCollabText_(row[4]),ror:arcCollabRorId_(row[8])};
    member.appearances.push(appearance);
    allAppearances.push(appearance);
  });
  var summary=[],collaborators=[],byCountry=[],byInstitution=[];
  var institutionIndex=arcCollabMetricInstitutionIndex_(resultRows,cache);
  input.members.forEach(function(member){
    var data=byMember.get(member.id);
    var paperCounts=arcCollabMetricPaperCounts_(data.papers,correctionDois);
    var international=new Set(data.appearances.map(function(item){return item.doi;}));
    var people=arcCollabMetricCollaborators_(data.appearances);
    var provisional=people.filter(function(person){return person.basis!=='ORCID';}).length;
    var prefix=[member.name,member.id,input.cutoff,input.today];
    var total=paperCounts.total,joint=international.size;
    var annual=arcCollabAnnualMetrics_(input.years,data.searchable,paperCounts.byYear,international,people);
    summary.push(prefix.concat([total,joint,total?joint/total:'',people.length,provisional],annual));
    people.forEach(function(person){
      var affiliations=arcCollabMetricAffiliationText_(person);
      collaborators.push(prefix.concat([person.name,person.orcid,person.papers.size,
        affiliations.countries,affiliations.institutions,person.basis]));
    });
    var geography=arcCollabMetricGeography_(people,institutionIndex,prefix);
    geography.countries.forEach(function(row){byCountry.push(row);});
    geography.institutions.forEach(function(row){byInstitution.push(row);});
  });
  return {summary:summary,collaborators:collaborators,countries:byCountry,institutions:byInstitution,
    shared:arcCollabSharedMetrics_(allAppearances,input.members)};
}

function arcCollabAnnualMetrics_(years,yearByDoi,totalByYear,international,people) {
  var jointByYear=new Map(),peopleByYear=new Map();
  function increment(counts,year){counts.set(year,(counts.get(year)||0)+1);}
  international.forEach(function(doi){increment(jointByYear,yearByDoi.get(doi));});
  people.forEach(function(person){
    var yearsForPerson=new Set();
    person.papers.forEach(function(doi){yearsForPerson.add(yearByDoi.get(doi));});
    yearsForPerson.forEach(function(year){increment(peopleByYear,year);});
  });
  var columns=[];
  years.forEach(function(year){
    var total=totalByYear.get(year)||0,joint=jointByYear.get(year)||0;
    columns.push(total,joint,total?joint/total:'',peopleByYear.get(year)||0);
  });
  return columns;
}

function arcCollabMetricPaperCounts_(papers,correctionDois) {
  var aliases=new Map(), countedDois=new Map(),byYear=new Map(),total=0;
  function count(years){
    total++;
    if(years.size===1){
      var year=years.values().next().value;
      byYear.set(year,(byYear.get(year)||0)+1);
    }
  }
  papers.forEach(function(paper){
    if(!paper.doi)return;
    if(!correctionDois.has(paper.doi)){
      if(!countedDois.has(paper.doi))countedDois.set(paper.doi,new Set());
      countedDois.get(paper.doi).add(paper.year);
    }
    paper.recordKeys.concat('fingerprint:'+paper.fingerprint).forEach(function(key){
      if(!aliases.has(key))aliases.set(key,new Set());
      aliases.get(key).add(paper.doi);
    });
  });
  var groupsByAlias=new Map(),groups=new Set();
  papers.filter(function(paper){return !paper.doi;}).forEach(function(paper){
    var keys=paper.recordKeys.length?paper.recordKeys:['fingerprint:'+paper.fingerprint];
    // Bridge duplicate records that carry different subsets of the same researchmap identifiers.
    var existing=new Set(keys.map(function(key){return groupsByAlias.get(key);}).filter(Boolean));
    var group={keys:new Set(keys),years:new Set([paper.year])};
    existing.forEach(function(old){
      groups.delete(old);
      old.keys.forEach(function(key){group.keys.add(key);});
      old.years.forEach(function(year){group.years.add(year);});
    });
    group.keys.forEach(function(key){groupsByAlias.set(key,group);});
    groups.add(group);
  });
  countedDois.forEach(count);
  groups.forEach(function(group){
    var linked=new Set();
    group.keys.forEach(function(key){(aliases.get(key)||[]).forEach(function(doi){linked.add(doi);});});
    if(linked.size!==1)count(group.years);
  });
  return {total:total,byYear:byYear};
}

function arcCollabMetricAffiliationText_(person) {
  var groups=Array.from(person.affiliations.values()).sort(function(a,b){return a.name.localeCompare(b.name);});
  return {
    countries:groups.map(function(group){return group.name;}).join(', '),
    institutions:groups.filter(function(group){return group.institutions.size;}).map(function(group){
      var names=Array.from(group.institutions.values()).sort(function(a,b){return a.localeCompare(b);});
      return group.name+' — '+names.join(' | ');
    }).join('\n')
  };
}

function arcCollabSharedMetrics_(rows,members) {
  var nameCounts=new Map(),memberNames=new Map(),table=[];
  members.forEach(function(member){nameCounts.set(member.name,(nameCounts.get(member.name)||0)+1);});
  members.forEach(function(member){
    memberNames.set(member.id,nameCounts.get(member.name)>1?member.name+' ['+member.id+']':member.name);
  });
  arcCollabMetricCollaborators_(rows,true).forEach(function(person){
    var byMember=new Map();
    person.affiliationRows.forEach(function(row){
      if(!byMember.has(row.memberId))byMember.set(row.memberId,new Set());
      byMember.get(row.memberId).add(row.doi);
    });
    if(byMember.size<2)return;
    var connections=Array.from(byMember,function(entry){
      return {name:memberNames.get(entry[0]),count:entry[1].size};
    }).sort(function(a,b){return b.count-a.count||a.name.localeCompare(b.name);});
    var labels=connections.map(function(connection){return connection.name+' ('+connection.count+')';}).join('\n');
    var affiliations=arcCollabMetricAffiliationText_(person);
    table.push([person.name,person.orcid,affiliations.institutions,affiliations.countries,
      byMember.size,labels,person.papers.size,person.basis]);
  });
  return table.sort(function(a,b){
    return b[4]-a[4]||b[6]-a[6]||a[0].localeCompare(b[0])||a[1].localeCompare(b[1]);
  });
}

function arcCollabMetricCollaborators_(rows,acrossMembers) {
  var positionsByName=new Map();
  rows.forEach(function(row){
    if(!row.position)return;
    var key=JSON.stringify([row.doi,row.nameKey]);
    if(!positionsByName.has(key))positionsByName.set(key,new Set());
    positionsByName.get(key).add(row.position);
  });
  var appearances=new Map();
  rows.forEach(function(row){
    var positions=positionsByName.get(JSON.stringify([row.doi,row.nameKey]));
    if(acrossMembers&&!row.orcid&&!row.position&&positions&&positions.size>1)return;
    var position=row.position||(positions&&positions.size===1?Array.from(positions)[0]:'');
    // Position is the paper's author-list slot, shared across all institutions for that author.
    // Across roster members, source author lists can differ, so names also guard position matches.
    var key=JSON.stringify([row.doi,position,position&&!acrossMembers?'':row.nameKey]);
    if(!appearances.has(key))appearances.set(key,{
      doi:row.doi,name:row.name,names:new Set(),orcids:new Set(),affiliationRows:[]
    });
    var appearance=appearances.get(key);
    appearance.names.add(row.nameKey);
    if(row.orcid)appearance.orcids.add(row.orcid);
    if(row.country||row.institution)appearance.affiliationRows.push(row);
  });

  var orcidsByName=new Map(), appearancesByPaperName=new Map();
  appearances.forEach(function(appearance){
    appearance.names.forEach(function(name){
      if(!orcidsByName.has(name))orcidsByName.set(name,new Set());
      appearance.orcids.forEach(function(orcid){orcidsByName.get(name).add(orcid);});
      var key=JSON.stringify([appearance.doi,name]);
      appearancesByPaperName.set(key,(appearancesByPaperName.get(key)||0)+1);
    });
  });
  var ambiguousNames=new Set();
  appearances.forEach(function(appearance){
    appearance.names.forEach(function(name){
      if(orcidsByName.get(name).size>1||appearancesByPaperName.get(JSON.stringify([appearance.doi,name]))>1)
        ambiguousNames.add(name);
    });
  });

  var people=new Map();
  appearances.forEach(function(appearance,key){
    if(acrossMembers&&appearance.orcids.size>1)return;
    var names=Array.from(appearance.names),name=names[0];
    var ambiguous=names.length!==1||ambiguousNames.has(name)||appearance.orcids.size>1;
    var sameNameOrcids=orcidsByName.get(name),orcid='';
    if(appearance.orcids.size===1)orcid=Array.from(appearance.orcids)[0];
    var identity=orcid?'orcid:'+orcid:ambiguous?'appearance:'+key:'name:'+name;
    var basis=orcid?'ORCID':ambiguous?'Ambiguous identity — kept separate':'Normalized name — provisional';
    // An exact name can connect a record to a known ORCID only if there is no conflicting identity.
    if(!orcid&&!ambiguous&&sameNameOrcids.size===1){
      identity='orcid:'+Array.from(sameNameOrcids)[0];
      basis='ORCID plus normalized name — provisional links';
    }
    if(!people.has(identity))people.set(identity,{
      name:appearance.name,orcid:orcid,basis:basis,papers:new Set(),affiliations:new Map(),affiliationRows:[]
    });
    var person=people.get(identity);
    if(orcid&&!person.orcid){person.orcid=orcid;person.name=appearance.name;}
    if(!orcid&&identity.indexOf('orcid:')===0)person.basis=basis;
    person.papers.add(appearance.doi);
    appearance.affiliationRows.forEach(function(row){
      person.affiliationRows.push(row);
      var country=row.country||'Unknown';
      var countryKey=row.countryCode||arcCollabPersonKey_(country);
      if(!person.affiliations.has(countryKey))person.affiliations.set(countryKey,{name:country,institutions:new Map()});
      var group=person.affiliations.get(countryKey);
      if(group.name===row.countryCode&&country!==row.countryCode)group.name=country;
      var institutionKey=arcCollabPersonKey_(row.institution);
      if(institutionKey&&!group.institutions.has(institutionKey))group.institutions.set(institutionKey,row.institution);
    });
  });
  return Array.from(people.values()).sort(function(a,b){
    return b.papers.size-a.papers.size||a.name.localeCompare(b.name)||a.orcid.localeCompare(b.orcid);
  });
}

function arcCollabMetricCountry_(name,code) {
  code=arcCollabText_(code).toUpperCase()||arcCollabCountryCodeFromName_(name);
  if(code==='UK')code='GB';
  if(!/^[A-Z]{2}$/.test(code)||code==='JP')return null;
  var label=arcCollabRegionName_(code);
  return {key:code,code:code,name:label===code?(name||code):label};
}

function arcCollabMetricInstitutionKey_(name) {
  return arcCollabPersonKey_(arcCollabText_(name).normalize('NFKC').replace(/&amp;|&/gi,' and '));
}

function arcCollabMetricInstitutionLabel_(name,code) {
  var label=arcCollabText_(name).normalize('NFKC').replace(/\s+/g,' ').trim();
  if(code==='CN'&&/^(?:zhejiang a and f university|zhejiang agriculture and forestry university|浙江农林大学|浙江農林大學)$/
    .test(arcCollabMetricInstitutionKey_(label)))return 'Zhejiang A&F University';
  return label;
}

function arcCollabMetricInstitutionType_(name) {
  if(/\bhospitals?\b|医院|醫院|病院/i.test(name))return 'Hospital';
  if(/\b(?:company|corporation|ltd|inc|corp|llc|gmbh)\b|有限公司|株式会社/i.test(name))return 'Company';
  if(/\b(?:research\s+(?:institute|institution|cent(?:er|re))|institute\s+(?:of|for)|academy\s+of\s+sciences|national\s+laboratory)\b|研究所|研究院/i.test(name))
    return 'Research Institute';
  if(/\b(?:universit(?:y|é|à|ät|et|as)|universidad(?:e)?)\b|大学|大學|대학교/iu.test(name))return 'University';
  if(/\bcollege\b/i.test(name))return 'College';
  if(/\b(?:ministry|government)\b/i.test(name))return 'Government';
  return 'Unclassified';
}

function arcCollabMetricInstitutionIndex_(rows,cache) {
  var namesByRor=new Map(),rorsByName=new Map(),universities=new Map();
  function add(name,code,ror){
    var label=arcCollabMetricInstitutionLabel_(name,code),key=arcCollabMetricInstitutionKey_(label);
    if(!key||label===ARC_COLLAB_PENDING_INSTITUTION_)return;
    if(ror){
      var alias=code+'|'+key;
      if(!rorsByName.has(alias))rorsByName.set(alias,new Set());
      rorsByName.get(alias).add(ror);
    }
    if(arcCollabMetricInstitutionType_(label)==='University'&&
       !arcCollabMultiInstitution_(label)&&!arcCollabExplicitCountry_(label)){
      if(!universities.has(code))universities.set(code,new Map());
      if(!universities.get(code).has(key))universities.get(code).set(key,label);
    }
  }
  Object.values(cache||{}).forEach(function(entry){
    var org=entry.kind==='ROR'&&entry.status==='OK'&&entry.data&&entry.data.organization;
    if(!org||!org.name||(org.status&&org.status!=='active'))return;
    var ror=arcCollabRorId_(org.id);
    if(!ror)return;
    namesByRor.set(ror,org.name);
    (org.countries||[]).forEach(function(location){
      var country=arcCollabMetricCountry_(location.name,location.code);
      if(country)[org.name].concat(org.names||[]).forEach(function(name){add(name,country.code,ror);});
    });
  });
  rows.forEach(function(row){
    if(!/^OVERSEAS_REPORTED(?:_STALE)?$/.test(arcCollabText_(row[15])))return;
    var country=arcCollabMetricCountry_(row[5],row[6]);
    if(!country)return;
    var label=arcCollabText_(row[4]),ror=arcCollabRorId_(row[8]);
    if(ror&&label&&label!==ARC_COLLAB_PENDING_INSTITUTION_&&!namesByRor.has(ror))namesByRor.set(ror,label);
    add(label,country.code,ror);
  });
  return {namesByRor:namesByRor,rorsByName:rorsByName,universities:universities};
}

function arcCollabMetricInstitution_(affiliation,country,index) {
  var code=country.code,ror=affiliation.ror;
  var original=arcCollabText_(affiliation.institution);
  if(!original||original===ARC_COLLAB_PENDING_INSTITUTION_)return null;
  // A directly identified organization takes precedence over name-based rules.
  var label=arcCollabMetricInstitutionLabel_(original,code);
  var key=arcCollabMetricInstitutionKey_(label);
  if(!key)return null;
  if(!ror){
    var matches=index.rorsByName.get(code+'|'+key);
    if(!matches){
      label=arcCollabMetricParentUniversity_(label,code,index.universities)||label;
      key=arcCollabMetricInstitutionKey_(label);
      matches=index.rorsByName.get(code+'|'+key);
    }
    if(matches&&matches.size!==1)return null;
    if(matches)ror=matches.values().next().value;
    else if(/[;；|\r\n]|\s+\/\s+/.test(original)||
            arcCollabMultiInstitution_(label.replace(/\buniversity hospitals?\b/gi,'Hospital'))||
            arcCollabExplicitCountry_(label))return null;
  }
  if(ror)label=arcCollabMetricInstitutionLabel_(index.namesByRor.get(ror)||label,code);
  return {key:ror||code+'|'+key,name:label,type:arcCollabMetricInstitutionType_(label),ror:ror};
}

function arcCollabMetricParentUniversity_(label,code,universities) {
  // Collapse explicit academic subunits. A separate institute, hospital, or company
  // in the same address does not make the whole string a university alias.
  var subunit=/^(?:(?:college|school|faculty|department|division)\s+(?:of|for)\b|(?:[\p{L}-]+\s+)*laborator(?:y|ies)\s+(?:of|for)\b)/iu;
  var separate=/\b(?:universit(?:y|é|ät)|universidad|institute|academy|hospital|company|corporation|ltd|inc)\b|大学|大學|研究所/u;
  var parts=label.split(',').map(arcCollabText_).filter(Boolean),last=parts[parts.length-1];
  if(parts.length>1&&arcCollabMetricInstitutionType_(last)==='University'&&!arcCollabExplicitCountry_(last)&&
     parts.slice(0,-1).every(function(part){return subunit.test(part)&&!separate.test(part.toLowerCase());}))
    return arcCollabMetricInstitutionLabel_(last,code);

  var known=universities.get(code),key=arcCollabMetricInstitutionKey_(label),best='';
  if(!known||!subunit.test(key))return '';
  known.forEach(function(name,universityKey){
    if(!key.endsWith(' '+universityKey)||universityKey.length<=best.length)return;
    var prefix=key.slice(0,-universityKey.length).trim();
    if(!separate.test(prefix))best=universityKey;
  });
  return best?known.get(best):'';
}

function arcCollabMetricGeography_(people,index,prefix) {
  var countries=new Map(),institutions=new Map();
  function count(groups,item,doi,person){
    if(!groups.has(item.key))groups.set(item.key,{
      item:item,papers:new Set(),people:new Set(),countries:new Map()
    });
    var group=groups.get(item.key);
    group.papers.add(doi);
    group.people.add(person);
    return group;
  }
  people.forEach(function(person){
    person.affiliationRows.forEach(function(affiliation){
      var country=arcCollabMetricCountry_(affiliation.country,affiliation.countryCode);
      if(!country)return;
      count(countries,country,affiliation.doi,person);
      var institution=arcCollabMetricInstitution_(affiliation,country,index);
      if(institution)count(institutions,institution,affiliation.doi,person).countries.set(country.code,country);
    });
  });
  function sorted(groups){
    return Array.from(groups.values()).sort(function(a,b){
      return b.papers.size-a.papers.size||b.people.size-a.people.size||
        a.item.name.localeCompare(b.item.name)||a.item.key.localeCompare(b.item.key);
    });
  }
  return {
    countries:sorted(countries).map(function(group){
      return prefix.concat([group.item.name,group.item.code,group.papers.size,group.people.size]);
    }),
    institutions:sorted(institutions).map(function(group){
      var locations=Array.from(group.countries.values()).sort(function(a,b){return a.name.localeCompare(b.name);});
      return prefix.concat([group.item.name,group.item.type,
        locations.map(function(country){return country.name;}).join(' | '),
        locations.map(function(country){return country.code;}).join(' | '),
        group.item.ror,group.papers.size,group.people.size]);
    })
  };
}
