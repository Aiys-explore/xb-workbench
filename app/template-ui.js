"use strict";

const byId=id=>document.getElementById(id);
const pageSize=24;
const kinds={number:"Number",percentage:"Percentage",text:"Text",date:"Date"};
let token="", template=null, run=null, busy=false, page=0;
let previewMode="chapters", chapterPreparationFailed=false;
const reportPrefix=location.pathname.match(/^\/report\/[a-f0-9]{32}\/[A-Z0-9_-]+$/)?.[0]||"";
let eventReport=null;
let draft=null, sharedDrive={path:""}, draftPdf=null, previewChoice=0;

function node(tag,text){
  const elem=document.createElement(tag);
  if(text!==undefined)elem.textContent=text;
  return elem;
}
function notice(text,error=false){
  byId("notice").textContent=text;
  byId("notice").classList.toggle("error",error);
}
async function api(route,body,headers={},signal){
  const mutating=body!==undefined;
  const options=mutating?{method:"POST",headers:{"X-AFS-Token":token,...headers},body}:{};
  const response=await fetch(reportPrefix+route,{...options,signal});
  if(!response.ok){
    let detail="操作失败，请重试。";
    try{detail=(await response.json()).error||detail;}catch{}
    throw new Error(detail);
  }
  return response;
}
const json=value=>JSON.stringify(value);
async function task(action){
  if(busy||!token)return;
  busy=true;buttons();
  try{await action();}catch(error){notice(error.message,true);}
  finally{busy=false;buttons();}
}
function buttons(){
  const unsaved=typeof inlineDraftDirty==="function"&&inlineDraftDirty();
  const archived=!!eventReport?.archived;
  const pdfOpen=!byId("pdf-frame").hidden;
  const chapters=byId("show-docx");
  chapters.hidden=!run||!(pdfOpen||chapterPreparationFailed||reportPreviewFailed);
  chapters.disabled=busy||!!reportLoading;
  chapters.textContent=pdfOpen?"返回章节":"重试预览";
  chapters.classList.toggle("primary",!pdfOpen);
  const readyDraft=draft?.check&&!draft.check.blocking&&(!draft.check.unchecked.length||draft.check.acceptance);
  byId("show-layout").disabled=busy||unsaved||!(draft||run?.candidate);
  const exportDisabled=busy||unsaved||archived||!readyDraft;
  byId("download").disabled=exportDisabled;
  byId("download-pdf").disabled=exportDisabled;
  if(typeof draftButtons==="function")draftButtons();
}
function tab(name){
  for(const button of document.querySelectorAll("nav button[data-tab]")){
    byId(button.dataset.tab).hidden=button.dataset.tab!==name;
    if(button.dataset.tab===name)button.setAttribute("aria-current","page");
    else button.removeAttribute("aria-current");
  }
  markSummarySelection();
  if(name==="preview"){
    if(run&&!draft&&previewMode==="chapters")openChapterPreview();
    else previewPane();
  }
}
function hintRow(target,columns,message){
  const row=node("tr");
  const cell=node("td",message);
  cell.colSpan=columns;row.append(cell);target.append(row);
}
function displayStatus(cell,state,detail){
  const tag=node("span",state);
  tag.className="outcome "+state.toLowerCase();
  cell.append(tag);
  if(detail)cell.append(node("small",detail));
}
function workflow(){
  const product=template?.product_id;
  byId("template-current").textContent=template?
    (product?product+" · v"+template.product_revision+" · ":"")+template.name:
    "待导入";
  byId("template-current").title=template?"模板版本 "+template.id.slice(0,10):"";
  byId("scan-current").textContent=template?
    Object.keys(template.profile.fields).length+" 个字段":"待扫描";
  byId("excel-current").textContent=run?run.name:
    "待导入";
  byId("review-current").textContent=draft?
    draft.check?(draft.check.blocking?draft.check.blocking+" 项拦截":"Check 已运行"):"待重跑 Check":run?
    (run.blocking?run.blocking+" 项拦截":"Check 已运行"):"待运行 Check";
  byId("test-mark").hidden=!run?.test;
  const active=run?"flow-preview":template?"flow-excel":"flow-word";
  for(const step of document.querySelectorAll(".flow-list li")){
    if(step.id===active)step.setAttribute("aria-current","step");
    else step.removeAttribute("aria-current");
    step.classList.toggle("is-complete",step.id==="flow-excel"?!!run:
      (step.id==="flow-word"||step.id==="flow-fields")&&!!template);
  }

}

function fieldDetails(){
  const fields=template?.profile.fields||{};
  const issues=new Map();
  const unmatched=[];
  for(const finding of run?.integrity||[]){
    const missingId=finding.detail==="值缺少 Field ID。";
    if(finding.unmatched_row||missingId||!Object.hasOwn(fields,finding.field)){
      unmatched.push(missingId&&!finding.unmatched_row?{...finding,unmatched_row:Number(finding.field.slice(1))}:finding);
    }
    else{
      if(!issues.has(finding.field))issues.set(finding.field,[]);
      issues.get(finding.field).push(finding);
    }
  }
  const entries=Object.values(fields).map(field=>{
    const findings=issues.get(field.id)||[];
    const value=run?.values[field.id]??"";
    // Older saved imports contain findings and display values instead of structured field states.
    const state=run?.field_states?.[field.id]??(run?(
      findings.some(finding=>!finding.detail.startsWith("必填字段为空"))?"invalid":value!==""?"matched":"missing"
    ):null);
    return {field,findings,value,state};
  });
  return {entries,unmatched};
}

function summaryMetrics(){
  const {entries,unmatched}=fieldDetails();
  const fieldTotals={matched:0,missing:0,invalid:0};
  for(const entry of entries)if(entry.state)fieldTotals[entry.state]++;
  const results={PASS:0,BLOCK:0,WARN:0,SKIP:0};
  for(const outcome of (draft?draft.check?.results:run?.results)||[]){
    if(Object.hasOwn(results,outcome.state))results[outcome.state]++;
  }
  const checked=run&&(!draft||draft.check);
  const availability={
    "field-count":template?entries.length:null,
    "matched-count":run?fieldTotals.matched:null,
    "missing-count":run?fieldTotals.missing:null,
    "invalid-count":run?fieldTotals.invalid:null,
    "unmatched-count":run?unmatched.length:null,
    "rule-count":template?template.profile.rules.length:null,
    "pass-count":checked?results.PASS:null,
    "block-count":checked?results.BLOCK:null,
    "warn-count":checked?results.WARN:null,
    "skip-count":checked?results.SKIP:null
  };
  for(const [id,count] of Object.entries(availability)){
    const value=byId(id),button=value.parentElement;
    value.textContent=count??"–";
    button.disabled=count===null;
    button.toggleAttribute("data-active-issue",count>0&&["missing-count","invalid-count","unmatched-count","block-count","warn-count"].includes(id));
  }
  markSummarySelection();
}

function markSummarySelection(){
  for(const [section,type] of [["fields","field"],["rules","rule"]]){
    const filter=`data-${type}-filter`;
    for(const button of document.querySelectorAll(`.metric[${filter}]`)){
      button.setAttribute("aria-pressed",String(!byId(section).hidden&&button.getAttribute(filter)===byId(`${type}-status`).value));
    }
  }
}
function fieldTable(){
  const body=byId("fields-body");
  body.replaceChildren();
  const {entries,unmatched}=fieldDetails();
  const filter=byId("field-search").value.trim().toLowerCase();
  const category=byId("field-status").value;
  const rows=category==="unmatched"?unmatched.filter(issue=>
    !filter||[issue.field,issue.unmatched_row,issue.detail].join(" ").toLowerCase().includes(filter)
  ):entries.filter(({field,state})=>
    (!filter||[field.id,field.name,field.section,field.period].join(" ").toLowerCase().includes(filter)) &&
    (category==="all"||state===category)
  );
  byId("fields-help").textContent=category==="unmatched"?"这些 Excel 行缺少 Field ID，或未能对应 Word 模板。":
    "字段沿用事件锁定的模板。";
  page=Math.max(0,Math.min(page,Math.ceil(rows.length/pageSize)-1));
  if(!rows.length)hintRow(body,7,template?"当前筛选没有匹配记录。":"请先导入 Word 模板。");
  for(const entry of rows.slice(page*pageSize,(page+1)*pageSize)){
    if(category==="unmatched"){
      const row=node("tr"),first=node("td",entry.field),last=node("td");
      if(entry.unmatched_row)first.append(node("small","Excel 第 "+entry.unmatched_row+" 行"));
      first.colSpan=6;displayStatus(last,entry.state,entry.detail);row.append(first,last);body.append(row);
      continue;
    }
    const {field,findings,state,value}=entry;
    const row=node("tr");
    const title=node("td");
    title.append(node("small",field.id),node("span",field.name));
    const typeCell=node("td"),placesCell=node("td"),requiredCell=node("td"),result=node("td");
    typeCell.textContent=kinds[field.kind];
    placesCell.textContent=["number","percentage"].includes(field.kind)?field.places:"—";
    requiredCell.textContent=field.required?"Yes":"—";
    for(const issue of findings)displayStatus(result,issue.state,issue.detail);
    if(!findings.length&&run)displayStatus(result,state==="matched"?"Matched":"Optional",run.evidence[field.id]||"");
    row.append(title,node("td",field.period||"—"),typeCell,placesCell,requiredCell,
               node("td",value||"—"),result);
    body.append(row);
  }
  byId("field-position").textContent=rows.length?(page*pageSize+1)+"–"+Math.min((page+1)*pageSize,rows.length)+" / "+rows.length:"0";
  byId("previous-fields").disabled=page===0;
  byId("next-fields").disabled=(page+1)*pageSize>=rows.length;
  markSummarySelection();
}
function ruleTable(){
  const body=byId("rules-body");body.replaceChildren();
  const rules=template?.profile.rules||[];
  const outcomes=new Map(((draft?draft.check?.results:run?.results)||[]).map(x=>[x.rule,x]));
  const selected=byId("rule-status").value;
  let shown=0;
  rules.forEach(rule=>{
    const outcome=outcomes.get(rule.id);
    if(selected!=="all"&&outcome?.state!==selected)return;
    shown++;
    const row=node("tr");
    const description=rule.kind==="required"?"Required: "+rule.target:rule.left+" "+rule.operator+" "+rule.right;
    const result=node("td");
    if(outcome)displayStatus(result,outcome.state,outcome.detail);
    else result.textContent="—";
    row.append(node("td",rule.id),node("td",rule.when||"—"),node("td",description),
               node("td",rule.kind==="required"?"—":rule.tolerance??"0"),
               node("td",rule.severity==="block"?"Block":"Warning"),result);
    body.append(row);
  });
  if(!shown)hintRow(body,6,rules.length?"当前筛选没有匹配规则。":"当前模板还没有规则。");
  markSummarySelection();
}
function previewPane(retry=false){
  const candidate=draft?.id||run?.candidate;
  const inPdf=!!(candidate&&previewMode==="pdf"&&(draft?draftPdf===draft.id:run.pdf));
  const reader=byId("report-reader"),pdf=byId("pdf-frame");
  reader.parentElement.classList.toggle("chapter-mode",!inPdf&&!!candidate);
  reader.hidden=!candidate||inPdf;
  pdf.hidden=!inPdf;
  byId("preview-empty").hidden=!!candidate||chapterPreparationFailed;
  if(!candidate){
    resetReportPreview();
    pdf.removeAttribute("src");
  }else if(!byId("preview").hidden){
    if(inPdf){
      const route=reportPrefix+(draft?"/draft-file/"+run.id+"/"+draft.id+".pdf":"/candidate/"+run.id+".pdf?h="+run.pdf);
      if(pdf.getAttribute("src")!==route)pdf.src=route;
    }else{
      const route="/api/report-preview/"+run.id+(draft?"?draft="+draft.id:"");
      readReportPreview(run.id+":"+candidate,route,retry);
    }
  }
  const summary=draft?(run.test?"TEST · ":"")+"章节内容与导出使用同一草稿版本。":
    run?(run.test?"TEST · ":"")+run.blocking+" 项拦截，"+run.warnings+" 项提示。":"导入 Excel 后可以预览报告章节。";
  byId("preview-help").textContent=summary+(candidate&&!inPdf?" 分页和版式请查看精排 PDF。":"");
  buttons();
}

async function openChapterPreview(jump=false){
  if(!run||(!draft&&busy))return;
  previewChoice++;
  previewMode="chapters";
  chapterPreparationFailed=false;
  if(!draft){
    const feedback=byId("preview-feedback");
    feedback.classList.remove("error");
    feedback.textContent="正在准备报告章节。";
    await task(async()=>{
      try{
        if(eventReport?.archived){
          if(!run.candidate)run=await (await api("/api/preview",json({run:run.id}))).json();
        }else{
          updateDraft(await (await draftRequest("begin",{},AbortSignal.timeout(30000))).json());
        }
        feedback.textContent="";
      }catch(error){
        chapterPreparationFailed=true;
        feedback.classList.add("error");
        const detail=error.name==="TimeoutError"?"准备章节超时。":error.message;
        feedback.textContent=detail+" 请重试预览。";
        return;
      }
    });
  }
  previewPane(true);
  const reader=byId("report-reader");
  if(jump&&!reader.hidden)reader.scrollIntoView({block:"start"});
}
function refresh(){
  workflow();summaryMetrics();fieldTable();ruleTable();previewPane();buttons();
  if(typeof refreshDraft==="function")refreshDraft();
}
function resetFilters(){
  byId("field-search").value="";
  for(const id of ["field-status","rule-status"])byId(id).value="all";
  page=0;
}

function showDetails(section,category="all"){
  if(section==="fields"){
    byId("field-search").value="";
    byId("field-status").value=category;
    page=0;
    fieldTable();
  }else if(section==="rules"){
    byId("rule-status").value=category;
    ruleTable();
  }
  tab(section);
  const view=byId(section);
  view.scrollIntoView({block:"start"});
  view.querySelector("h2").focus({preventScroll:true});
}

for(const button of document.querySelectorAll("[data-field-filter]"))button.onclick=()=>showDetails("fields",button.dataset.fieldFilter);
for(const button of document.querySelectorAll("[data-rule-filter]"))button.onclick=()=>showDetails("rules",button.dataset.ruleFilter);
for(const button of document.querySelectorAll("nav button[data-tab]"))button.onclick=()=>tab(button.dataset.tab);
for(const id of ["field-status","field-search"])byId(id).addEventListener(id==="field-search"?"input":"change",()=>{page=0;fieldTable();});
byId("rule-status").onchange=ruleTable;
byId("previous-fields").onclick=()=>{page--;fieldTable();};
byId("next-fields").onclick=()=>{page++;fieldTable();};
byId("show-docx").onclick=()=>openChapterPreview(true);
byId("show-layout").onclick=()=>task(async()=>{
  const choice=++previewChoice;
  notice("正在准备本机 Word 精排 PDF。");
  if(draft){
    await draftRequest("layout");draftPdf=draft.id;
  }else{
    const response=await api("/api/layout",json({run:run.id}));
    run=await response.json();
  }
  if(choice===previewChoice){
    previewMode="pdf";
    previewPane();
  }
  notice("精排 PDF 已就绪。");
});
byId("download").onclick=()=>task(async()=>{
  await saveResponse(await draftRequest("export-word"));
});
async function saveResponse(response,fallback="AFS - Report.docx"){
  const name=(response.headers.get("Content-Disposition")||"").match(/filename="([^"]+)"/)?.[1]||fallback;
  const url=URL.createObjectURL(await response.blob());
  const link=node("a");link.href=url;link.download=name;document.body.append(link);link.click();link.remove();
  setTimeout(()=>URL.revokeObjectURL(url),1500);
}
byId("download-pdf").onclick=()=>task(async()=>{
  await saveResponse(await draftRequest("export-pdf"),"AFS - Report.pdf");
});
(async()=>{
  try{
    const data=await (await api("/api/state")).json();
    token=data.token;template=data.template;run=data.run;draft=data.draft;sharedDrive=data.shared_drive||{path:""};
    eventReport=data.event;
    byId("back-to-event").href="/events/"+eventReport.id;
    byId("event-report-context").textContent=[eventReport.name,eventReport.product_name,
      eventReport.period_start+" 至 "+eventReport.period_end,...(eventReport.archived?["已归档"]:[])].join(" · ");
    refresh();
    showDetails("preview");
  }catch(error){notice(error.message,true);}
})();
