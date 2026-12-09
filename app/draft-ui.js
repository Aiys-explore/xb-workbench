"use strict";

let inlineEdit=null, draftPositions=new Map();

function draftRequest(action, payload={}, signal){
  return api("/api/draft/"+action,json({run:run.id,version:draft?.id,...payload}),{},signal);
}
async function draftTask(action){
  if(inlineDraftDirty()){
    notice("请先在本章保存或取消这处修改。",true);
    inlineEdit.form.querySelector("#draft-value").focus();
    return;
  }
  await task(async()=>{
    byId("draft-error").textContent="";
    try{await action();}
    catch(error){
      byId("draft-error").textContent=error.message;
      throw error;
    }
  });
}
function refreshDraft(){
  byId("draft-banner").hidden=!draft;
  byId("draft-check").hidden=true;
  byId("draft-tools").hidden=!draft||!!eventReport?.archived;
  byId("draft-excel-panel").hidden=!draft?.pending;
  byId("report-edit-help").hidden=!draft||!!eventReport?.archived;
  if(!draft){
    if(inlineEdit)closeInlineDraft();
    refreshDraftChapterActions();
    return;
  }
  draftPositions=new Map();
  for(const [field,occurrences] of Object.entries(draft.fields)){
    for(const item of occurrences)draftPositions.set(item.tag,{...item,field,name:template.profile.fields[field].name});
  }
  for(const item of draft.paragraphs)draftPositions.set(item.tag,{...item,name:item.text||"空段落"});
  const latest=draft.history[0];
  const version=byId("draft-version");
  version.textContent="版本 "+draft.id.slice(0,8);
  if(latest){
    const saved=node("time",formatDraftTime(latest.time));
    saved.dateTime=latest.time;
    version.append(" · 保存于 ",saved);
  }
  renderDraftCheck();
  renderShared();
  renderDraftHistory();
  byId("draft-pending").textContent=draft.pending?
    draft.pending.name+" · "+draft.pending.provided+" / "+draft.pending.expected+" 个字段已读取"+
      (draft.pending.blocking?" · Excel 初检有 "+draft.pending.blocking+" 项拦截。":"")+
      (typeof draft.pending.test==="boolean"&&draft.pending.test!==run.test?" 两份报告模式不同，只可开始另一份报告。":""):
    "";
  refreshDraftChapterActions();
}
function refreshDraftChapterActions(){
  const sectionIds=new Set();
  const parents=new Map(draft?.sections.map(item=>[item.id,item.parent])||[]);
  const canApply=!!draft?.pending&&
    (typeof draft.pending.test!=="boolean"||draft.pending.test===run.test);
  if(canApply){
    for(const fields of Object.values(draft.fields)){
      for(const {section} of fields){
        for(let id=section;id&&!sectionIds.has(id);id=parents.get(id))sectionIds.add(id);
      }
    }
  }
  for(const button of document.querySelectorAll("[data-apply-chapter]")){
    button.hidden=!sectionIds.has(button.dataset.applyChapter);
  }
  byId("draft-apply-label").hidden=!canApply;
  draftButtons();
}
function draftButtons(){
  const disabled=busy||!draft||inlineDraftDirty()||!!eventReport?.archived;
  byId("rerun-draft").disabled=disabled;
  for(const button of document.querySelectorAll("[data-apply-chapter]"))button.disabled=disabled||!!reportLoading;
  byId("start-new-draft").disabled=disabled||!draft?.pending;
  byId("send-shared-draft").disabled=disabled||!sharedDrive.path;
  byId("edit-shared-drive").disabled=busy||!token;
  byId("show-saved-drafts").disabled=busy||!token||inlineDraftDirty()||!!eventReport?.archived;
  for(const id of ["draft-accept","read-shared-form","import-edited-form"]){
    byId(id).querySelector("button[type=submit]").disabled=disabled;
  }
  byId("shared-drive-form").querySelector("button[type=submit]").disabled=busy;
  if(inlineEdit)inlineEdit.form.querySelector("button[type=submit]").disabled=busy;
  byId("download-edit-copy").disabled=disabled;
}

function renderDraftCheck(){
  const check=draft.check;
  byId("draft-status").textContent=!check?"保存成功，待重跑 Check":
    check.blocking?check.blocking+" 项拦截":
    check.unchecked.length&&!check.acceptance?check.unchecked.length+" 个字段未校验，待人工确认":
    check.results.filter(item=>item.state==="PASS").length+" 条 Check 通过，可导出本版"+
      (check.acceptance?"，已确认未校验项":"");
  const issues=check?[...check.problems,...check.unchecked,...check.results.filter(item=>item.state==="BLOCK"||item.state==="WARN")]:[];
  byId("draft-check").hidden=!issues.length&&!check?.acceptance;
  byId("draft-check-list").replaceChildren(...issues.map(item=>node("li",(item.state||"UNCHECKED")+" · "+(item.field||item.rule)+" · "+item.detail)));
  byId("draft-accept").hidden=!(check?.unchecked.length&&!check.acceptance);
  if(check?.acceptance)byId("draft-check-list").append(node("li","人工确认 · "+check.acceptance.reason));
}

function inlineDraftDirty(){
  return !!inlineEdit&&(inlineEdit.value.value!==inlineEdit.initial||inlineEdit.reason.value.trim()!=="");
}

function closeInlineDraft({confirm=false, focus=false}={}){
  if(!inlineEdit)return true;
  if(confirm&&inlineDraftDirty()&&!window.confirm("这处修改尚未保存。放弃本次修改？"))return false;
  const {form,mark}=inlineEdit;
  inlineEdit=null;
  mark.removeAttribute("aria-expanded");
  form.remove();
  if(focus&&mark.isConnected)mark.focus();
  buttons();
  return true;
}

function locateDraftMark(mark){
  if(busy)return;
  const tag=mark.dataset.reportTag;
  const item=draftPositions.get(tag);
  if(!item)return;
  if(inlineEdit?.mark===mark){inlineEdit.value.focus();return;}
  if(!closeInlineDraft({confirm:true}))return;
  const form=byId("inline-edit-template").content.firstElementChild.cloneNode(true);
  const anchor=mark.closest(".report-paragraph,h3,h4");
  if(!anchor)return;
  anchor.after(form);
  mark.setAttribute("aria-expanded","true");
  const type=item.field?template.profile.fields[item.field].kind:"text";
  byId("draft-value-label").textContent={number:"数值",percentage:"百分比",date:"日期",text:"文字"}[type];
  const value=byId("draft-value"),reason=byId("draft-reason");
  value.value=item.field?(item.raw||item.display):item.text;
  value.rows=type==="text"?3:1;
  if(["number","percentage"].includes(type))value.inputMode="decimal";
  byId("draft-value-hint").textContent=item.field?
    (type==="percentage"?"百分比可输入 12.5% 或 0.125。":type==="date"?"日期格式为 YYYY-MM-DD。":"")+
    ((draft.fields[item.field]?.length||0)>1?" 同字段各处同步。":""):"";
  inlineEdit={form,mark,value,reason,initial:value.value};
  form.addEventListener("input",buttons);
  form.addEventListener("keydown",event=>{
    if(event.key==="Escape"){event.preventDefault();closeInlineDraft({confirm:true,focus:true});}
  });
  byId("cancel-inline-edit").onclick=()=>closeInlineDraft({focus:true});
  form.onsubmit=event=>{
    event.preventDefault();
    task(async()=>{
      const error=form.querySelector("#inline-edit-error");
      error.textContent="";
      try{
        const response=await draftRequest("save",{changes:{[tag]:value.value},reason:reason.value});
        updateDraft(await response.json());
        notice("草稿已保存。出稿前请重跑 Check。");
      }catch(problem){
        error.textContent=problem.message;
      }
    });
  };
  value.focus();
  value.select();
  buttons();
}

window.addEventListener("beforeunload",event=>{
  if(inlineDraftDirty()){event.preventDefault();event.returnValue="";}
});

function renderShared(){
  const info=draft.shared, samePath=info?.root===sharedDrive.path && !!info;
  const ready=samePath&&info.revision===draft.id;
  const row=byId("shared-draft-file");
  row.hidden=!samePath;
  row.textContent=samePath?info.path+(ready?"":" · 此文件对应上一版。发送本版前会保留该文件。"):"";
  byId("read-shared-form").hidden=!ready;
  byId("shared-drive-configured").textContent=sharedDrive.path||"尚未配置同步或共享目录。";
  const web=byId("shared-drive-web");
  web.hidden=!sharedDrive.web;
  if(sharedDrive.web)web.href=sharedDrive.web;
}

function formatDraftTime(value){
  return value.slice(0,19).replace("T"," ");
}

function renderDraftHistory(){
  const rows=draft.history.map(version=>{
    const entry=node("li",formatDraftTime(version.time)+" · "+version.id.slice(0,8)+" · "+version.action);
    if(version.note)entry.append(node("p",version.note));
    if(version.updated.length){
      const changes=node("details"), list=node("ul");
      changes.append(node("summary",version.updated.length+" 个 Word 位置"));
      for(const item of version.updated){
        const values=(item.raw_before??item.before??"（无）")+" → "+(item.raw_after??item.after??"（无）");
        list.append(node("li",(item.field||"文档文字")+" · "+values));
      }
      changes.append(list);entry.append(changes);
    }
    return entry;
  });
  byId("draft-history").replaceChildren(...rows);
}

function updateDraft(data){
  const versionChanged=data.id!==draft?.id;
  draft=data;
  if(versionChanged){
    closeInlineDraft();
    draftPdf=null;previewMode="chapters";
  }
  refresh();
}

byId("show-saved-drafts").onclick=()=>draftTask(async()=>{
  const files=await (await api("/api/drafts")).json();
  const buttons=files.map(item=>{
    const label=item.name+" · "+(item.test?"TEST":"正式")+" · "+formatDraftTime(item.time);
    const button=node("button",label);
    button.type="button";
    button.onclick=()=>draftTask(async()=>{
      const data=await (await api("/api/drafts/open",json({run:item.id}))).json();
      template=data.template;run=data.run;resetFilters();
      updateDraft(data.draft);
      byId("saved-drafts-dialog").close();
      tab("preview");
    });
    return button;
  });
  byId("saved-drafts-list").replaceChildren(...(buttons.length?buttons:[node("p","还没有已保存草稿。")]));
  byId("saved-drafts-dialog").showModal();
});
byId("close-saved-drafts").onclick=()=>byId("saved-drafts-dialog").close();
byId("rerun-draft").onclick=()=>draftTask(async()=>{
  updateDraft(await (await draftRequest("check")).json());
  byId("draft-check").open=true;
  notice("已重新运行当前草稿的 Check。");
});
byId("draft-accept").onsubmit=event=>{
  event.preventDefault();
  draftTask(async()=>{
    updateDraft(await (await draftRequest("acknowledge",{reason:byId("draft-accept-reason").value})).json());
    byId("draft-accept-reason").value="";
  });
};
function applyDraftChapter(section){
  return draftTask(async()=>{
    updateDraft(await (await draftRequest("apply-section",{section})).json());
    notice("该章节已从新 Excel 更新。本版待重跑 Check。");
  });
}
byId("start-new-draft").onclick=()=>draftTask(async()=>{
  const data=await (await draftRequest("start-new")).json();
  run=data.run;draft=null;draftPdf=null;previewMode="chapters";
  resetFilters();tab("fields");refresh();
  notice("已用新 Excel 开始另一份报告。");
});
function openSharedSettings(){
  byId("shared-drive-path").value=sharedDrive.path;
  byId("shared-drive-web-url").value=sharedDrive.web||"";
  byId("shared-drive-error").textContent="";
  byId("shared-drive-dialog").showModal();
}
byId("edit-shared-drive").onclick=openSharedSettings;
byId("cancel-shared-drive").onclick=()=>byId("shared-drive-dialog").close();
byId("shared-drive-form").onsubmit=event=>{
  event.preventDefault();
  task(async()=>{
    try{
      const values={path:byId("shared-drive-path").value.trim(),web:byId("shared-drive-web-url").value.trim()};
      sharedDrive=await (await api("/api/shared-drive",json(values))).json();
      if(draft)renderShared();
      byId("shared-drive-dialog").close();
      notice(sharedDrive.path?"Shared Drive 设置已保存。":"已清除 Shared Drive 设置。");
    }catch(error){
      byId("shared-drive-error").textContent=error.message;
    }
  });
};
byId("send-shared-draft").onclick=()=>draftTask(async()=>{
  updateDraft(await (await draftRequest("share")).json());
  notice("草稿副本已存放到 Shared Drive。");
});
byId("read-shared-form").onsubmit=event=>{
  event.preventDefault();
  draftTask(async()=>{
    const previous=draft.id;
    updateDraft(await (await draftRequest("read-share",{reason:byId("read-shared-reason").value})).json());
    byId("read-shared-reason").value="";
    notice(draft.id===previous?"共享盘文件与当前草稿相同。":"共享盘草稿已保存。本版待重跑 Check。");
  });
};
byId("download-edit-copy").onclick=()=>draftTask(async()=>{
  await saveResponse(await draftRequest("word-for-editing"));
});
byId("import-edited-form").onsubmit=event=>{
  event.preventDefault();
  draftTask(async()=>{
    const input=byId("import-edited-word");
    if(!input.files[0])return;
    const previous=draft.id;
    const response=await api("/api/draft/import-word",input.files[0],
      {"X-Draft-Run":run.id,"X-Draft-Version":draft.id,
       "X-Edit-Reason":encodeURIComponent(byId("import-edited-reason").value)});
    updateDraft(await response.json());
    input.value="";byId("import-edited-reason").value="";
    notice(draft.id===previous?"文件与当前草稿相同。":"已保存 Word 修改。本版待重跑 Check。");
  });
};
