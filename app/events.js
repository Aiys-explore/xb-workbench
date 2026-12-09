"use strict";

const byId=id=>document.getElementById(id);
const eventId=location.pathname.split("/")[2];
const eventUrl="/api/events"+(eventId?"/"+eventId:"");
let token="", overview=null, eventInfo=null, busy=false;
let chosen=new Set(), configuredSelection=false;

function node(tag,text,klass){
  const item=document.createElement(tag);
  if(text!==undefined)item.textContent=text;
  if(klass)item.className=klass;
  return item;
}

function anchor(label,href){
  const link=node("a",label,"event-action");
  link.href=href;
  return link;
}

function action(label,handler){
  const button=node("button",label);
  button.type="button";
  button.onclick=handler;
  return button;
}

async function api(path,data,file){
  const request=data===undefined?{}:{
    method:"POST",
    headers:{"X-AFS-Token":token,...(file?{"X-Filename":encodeURIComponent(file)}:{})},
    body:file?data:JSON.stringify(data)
  };
  const response=await fetch(path,request);
  if(!response.ok){
    const payload=await response.json();
    throw new Error(payload.error||"操作失败。");
  }
  return response;
}

async function load(path,data,file){return (await api(path,data,file)).json();}

function notice(text="",error=false){
  const line=byId("event-message");
  line.textContent=text;
  line.classList.toggle("error",error);
}

async function task(operation){
  if(busy)return;
  busy=true;
  controls();
  notice();
  try{await operation();}
  catch(error){notice(error.message,true);}
  finally{busy=false;controls();}
}

function period(item){return item.period_start+" 至 "+item.period_end;}

function blankRow(text,columns){
  const row=node("tr"),cell=node("td",text);
  cell.colSpan=columns;
  row.append(cell);
  return row;
}

function renderList(){
  byId("event-list").hidden=false;
  const value=byId("event-status").value;
  const query=byId("find-event").value.trim().toLowerCase();
  const items=overview.events.filter(item=>{
    const group=item.archived_at?"archived":"active";
    return (value==="all"||group===value)&&[item.name,item.type_name,period(item)].join(" ").toLowerCase().includes(query);
  });
  const body=byId("events-body");
  body.replaceChildren();
  if(!items.length)body.append(blankRow("没有符合条件的事件。",5));
  for(const item of items){
    const row=node("tr"),title=node("td");
    title.append(anchor(item.name,"/events/"+item.id));
    const status=node("td",item.archived_at?"已归档":"进行中");
    if(item.mode==="TEST")status.append(node("small","TEST 示例","demo-badge"));
    row.append(title,node("td",item.type_name),node("td",period(item)),node("td",item.product_count),status);
    body.append(row);
  }
}

function controls(){
  if(!eventInfo)return;
  const ready=eventInfo.members.filter(item=>item.ready);
  byId("select-ready").checked=ready.length>0&&chosen.size===ready.length;
  byId("select-ready").indeterminate=chosen.size>0&&chosen.size<ready.length;
  const readonly=busy||!!eventInfo.archived_at;
  byId("select-ready").disabled=readonly||!ready.length;
  byId("event-files").disabled=readonly;
  byId("import-event").disabled=readonly||!byId("event-files").files.length;
  byId("export-event").disabled=readonly||!chosen.size;
  byId("archive-event").disabled=busy;
  for(const button of byId("event-products").querySelectorAll("button,input"))button.disabled=readonly||button.dataset.unready==="true";
}

function renderEvent(){
  byId("event-detail").hidden=false;
  const event=eventInfo;
  const ready=event.members.filter(item=>item.ready);
  if(!configuredSelection){
    chosen=new Set(ready.map(item=>item.product_id));
    configuredSelection=ready.length>0;
  }else chosen=new Set(ready.filter(item=>chosen.has(item.product_id)).map(item=>item.product_id));
  byId("event-title").textContent=event.name;
  byId("event-period").textContent=event.type_name+" · "+period(event)+(event.archived_at?" · 已归档":"");
  if(event.mode==="TEST")byId("event-period").append(node("span","TEST 示例","demo-badge"));
  byId("archive-event").textContent=event.archived_at?"重新打开":"归档事件";
  byId("event-progress").textContent=event.members.length+" 只产品 · "+ready.length+" 只可导出 · "+
    (event.members.length-ready.length)+" 只待处理";
  byId("event-import").hidden=!!event.archived_at;
  byId("export-event").hidden=!!event.archived_at;
  const body=byId("event-products");
  body.replaceChildren();
  for(const item of event.members){
    const row=node("tr");
    const key=item.product_id;
    row.dataset.product=key;
    const selection=node("td"), input=node("input");
    input.type="checkbox";
    input.checked=chosen.has(key);
    input.dataset.unready=String(!item.ready);
    input.setAttribute("aria-label","选择 "+item.product_name+" 导出");
    input.onchange=()=>{
      if(input.checked)chosen.add(key);
      else chosen.delete(key);
      controls();
    };
    selection.append(input);
    const product=node("td",item.product_name);
    product.append(node("small",key));
    const template=node("td"), status=node("td"), download=node("td"), preview=node("td");
    if(item.template_id){
      template.append(node("strong","v"+item.revision),node("small",item.filename));
      download.append(anchor("下载空表",eventUrl+"/products/"+key+"/input"));
    }else if(item.available_template&&!event.archived_at){
      const candidate=item.available_template;
      template.append(action("锁定 v"+candidate.revision,()=>task(async()=>{
        eventInfo=await load(eventUrl+"/products/"+key+"/bind",{version:candidate.id});
        renderEvent();
      })),node("small",candidate.filename));
    }else if(!event.archived_at){
      template.append(anchor("配置模板","/?"+new URLSearchParams({product:key,type:event.report_type})));
    }else template.textContent="—";
    status.append(node("span",item.message,"event-status status-"+(item.ready?"ready":item.status==="BLOCK"?"block":"waiting")));
    if(item.pending)status.append(node("small","另有新 Excel 暂存"));
    if(item.filename){
      status.append(node("small",item.filename));
      preview.append(anchor(event.archived_at?"查看报告":"打开报告","/report/"+event.id+"/"+key));
    }else preview.textContent="—";
    row.append(selection,product,template,status,download,preview);
    body.append(row);
  }
  controls();
}

async function refreshEvent(){
  eventInfo=await load(eventUrl);
  renderEvent();
}

byId("event-status").onchange=renderList;
byId("find-event").oninput=renderList;
byId("new-event").onclick=()=>{
  const form=byId("event-form");
  form.reset();
  byId("event-form-error").textContent="";
  byId("event-type").replaceChildren(...overview.types.map(item=>new Option(item.name,item.id)));
  const year=new Date().getFullYear();
  byId("event-start").value=year+"-01-01";
  byId("event-end").value=year+"-12-31";
  const list=byId("event-pick-products");
  list.replaceChildren();
  for(const product of overview.products){
    const label=node("label"),pick=node("input");
    pick.type="checkbox";
    pick.name="product";
    pick.value=product.id;
    label.append(pick," "+product.name+" · "+product.id);
    list.append(label);
  }
  if(!overview.products.length)list.append(anchor("先新建产品","/"));
  byId("event-dialog").showModal();
};
byId("cancel-event").onclick=()=>byId("event-dialog").close();
byId("event-form").onsubmit=event=>{
  event.preventDefault();
  task(async()=>{
    const payload={
      name:byId("event-name").value,report_type:byId("event-type").value,
      period_start:byId("event-start").value,period_end:byId("event-end").value,
      products:new FormData(byId("event-form")).getAll("product"),
    };
    try{
      byId("event-form-error").textContent="";
      const saved=await load("/api/events",payload);
      location.assign("/events/"+saved.id);
    }catch(error){byId("event-form-error").textContent=error.message;}
  });
};

byId("select-ready").onchange=event=>{
  chosen=new Set(event.target.checked?eventInfo.members.filter(item=>item.ready).map(item=>item.product_id):[]);
  configuredSelection=true;
  renderEvent();
};
byId("archive-event").onclick=()=>task(async()=>{
  const state=eventInfo.archived_at?"reopen":"archive";
  eventInfo=await load(eventUrl+"/"+state,{});
  renderEvent();
  notice(state==="archive"?"事件已归档。":"事件已重新打开。");
});
byId("event-files").onchange=()=>{
  const files=[...byId("event-files").files];
  byId("selected-event-files").textContent=files.map(file=>file.name).join("、");
  controls();
};
byId("copy-input-prompt").onclick=()=>task(async()=>{
  const response=await api("/input-data-copilot.txt");
  await navigator.clipboard.writeText(await response.text());
  notice("已复制取数提示词。");
});
byId("import-event").onclick=()=>task(async()=>{
  const control=byId("event-files");
  const results=byId("event-import-results");
  const valid=[], counts=new Map();
  results.replaceChildren();
  for(const file of control.files){
    try{
      const {product}=await load(eventUrl+"/inspect",file,file.name);
      valid.push({file,product});
      counts.set(product,(counts.get(product)||0)+1);
    }catch(error){results.append(node("li",file.name+" · "+error.message));}
  }
  for(const {file,product} of valid){
    if(counts.get(product)>1){
      results.append(node("li",file.name+" · 同一产品有多份文件，请核对后单独重导。"));
      continue;
    }
    try{
      const result=await load(eventUrl+"/import",file,file.name);
      results.append(node("li",file.name+" · "+result.message));
    }catch(error){results.append(node("li",file.name+" · "+error.message));}
  }
  control.value="";
  byId("selected-event-files").textContent="";
  await refreshEvent();
});
byId("export-event").onclick=()=>task(async()=>{
  const response=await api(eventUrl+"/export-word",{products:[...chosen]});
  const url=URL.createObjectURL(await response.blob());
  const link=node("a");
  link.href=url;
  link.download=eventInfo.name+(eventInfo.mode==="TEST"?" - TEST":"")+" - Word.zip";
  document.body.append(link);
  link.click();
  link.remove();
  setTimeout(()=>URL.revokeObjectURL(url),1000);
  await refreshEvent();
  notice("Word 已打包。");
});

task(async()=>{
  overview=await load("/api/events");
  token=overview.token;
  if(eventId)await refreshEvent();
  else renderList();
});
