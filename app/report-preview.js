"use strict";

let reportModel=null, reportLoading=null, reportKey=null, reportChapter="", scrollUpdate=0;
const reportCards=new Map(), reportLinks=new Map();

function reportTextItem(item,text=item.text){
  const style=item.bold?"strong":item.script==="superscript"?"sup":item.script==="subscript"?"sub":null;
  if(!item.tag||eventReport?.archived)return style?node(style,text):document.createTextNode(text);
  const mark=node("span");
  mark.className="report-edit";
  mark.setAttribute("role","button");
  mark.tabIndex=0;
  mark.dataset.reportTag=item.tag;
  if(item.field)mark.title="编辑 "+item.field;
  if(!text.trim()&&item.field){
    text="—";
    mark.setAttribute("aria-label","编辑空值 "+item.field);
  }
  if(style)mark.append(node(style,text));
  else mark.textContent=text;
  return mark;
}

function renderReportText(container, items){
  for(let index=0;index<items.length;index++){
    const item=items[index], next=items[index+1];
    const currency=!item.field&&next?.field&&/^[-−(]?\d[\d,.]*%?\)?$/.test(next.text.trim())&&
      /(?:[A-Z]{1,3}\$|[$€£¥￥])[ \u00a0]*$/u.exec(item.text);
    if(!currency){container.append(reportTextItem(item));continue;}
    if(currency.index)container.append(reportTextItem(item,item.text.slice(0,currency.index)));
    const amount=node("span");
    amount.className="report-currency-amount";
    amount.append(reportTextItem(currency.index?{...item,tag:null}:item,currency[0]));
    // All styled runs of this value stay with the currency symbol.
    do{
      amount.append(reportTextItem(items[++index]));
    }while(items[index+1]?.tag===next.tag);
    container.append(amount);
  }
}

function reportBlock(block){
  if(block.type==="paragraph"){
    const paragraph=node("p");
    paragraph.className="report-paragraph"+(block.align?" "+block.align:"");
    renderReportText(paragraph,block.items);
    return paragraph;
  }
  const scroll=node("div");
  scroll.className="report-table-scroll";
  if(block.columns>=4)scroll.tabIndex=0;
  const table=node("table");
  table.className="report-table";
  table.dataset.columns=block.columns;
  if(block.columns>=4)table.style.minWidth=Math.min(1700,block.columns*93+92)+"px";
  const body=node("tbody");
  for(const row of block.rows){
    const rowNode=node("tr");
    for(const spec of row.cells){
      const cell=node(row.header?"th":"td");
      if(row.header)cell.scope=spec.cols>1?"colgroup":"col";
      if(spec.cols>1)cell.colSpan=spec.cols;
      if(spec.rows>1)cell.rowSpan=spec.rows;
      if(spec.numeric)cell.classList.add("report-number");
      cell.append(...spec.blocks.map(reportBlock));
      rowNode.append(cell);
    }
    body.append(rowNode);
  }
  table.append(body);
  scroll.append(table);
  return scroll;
}

function renderReportSections(){
  if(!reportModel)return;
  const blocks=byId("report-blocks");
  const directory=byId("report-directory");
  const cards=document.createDocumentFragment(), links=document.createDocumentFragment();
  const sublists=new Map();
  reportCards.clear();
  reportLinks.clear();
  for(const section of reportModel.sections){
    const card=node("section");
    card.className="report-section";
    card.id="report-chapter-"+section.id;
    card.dataset.chapter=section.id;
    card.tabIndex=-1;
    const heading=node(section.depth?"h4":"h3");
    heading.id="report-heading-"+section.id;
    if(section.heading?.items.some(item=>item.tag)){
      const items=section.heading.items;
      if(items.length===1&&items[0].tag&&!items[0].field){
        renderReportText(heading,[{...items[0],text:section.title}]);
      }else renderReportText(heading,items);
    }else heading.textContent=section.title;
    card.setAttribute("aria-labelledby",heading.id);
    const header=node("div"), update=node("button","更新本章与子章节");
    header.className="report-section-head";
    update.className="apply-report-chapter";
    update.type="button";
    update.dataset.applyChapter=section.id;
    update.hidden=true;
    header.append(heading,update);
    card.append(header,...section.blocks.map(reportBlock));
    cards.append(card);
    reportCards.set(section.id,card);

    const entry=node("li"), link=node("a",section.title), children=node("ol");
    link.href="#"+card.id;
    link.dataset.chapter=section.id;
    entry.append(link,children);
    (sublists.get(section.parent)||links).append(entry);
    sublists.set(section.id,children);
    reportLinks.set(section.id,link);
  }
  blocks.replaceChildren(cards);
  directory.replaceChildren(links);
  reportChapter="";
  if(typeof refreshDraftChapterActions==="function")refreshDraftChapterActions();
}

function highlightChapter(id){
  if(reportChapter===id||!reportLinks.has(id))return;
  reportLinks.get(reportChapter)?.removeAttribute("aria-current");
  reportChapter=id;
  const link=reportLinks.get(id);
  link.setAttribute("aria-current","location");
  const directory=byId("report-directory");
  const bounds=directory.getBoundingClientRect(), active=link.getBoundingClientRect();
  if(active.top<bounds.top)directory.scrollTop+=active.top-bounds.top;
  else if(active.bottom>bounds.bottom)directory.scrollTop+=active.bottom-bounds.bottom;
}

function syncReportChapter(){
  if(!reportCards.size||byId("report-reader").hidden||byId("preview").hidden)return;
  const guide=Math.min(95,Math.round(window.innerHeight*.18));
  let chapter=reportCards.keys().next().value;
  for(const [id,card] of reportCards){
    if(card.getBoundingClientRect().top>guide)break;
    chapter=id;
  }
  highlightChapter(chapter);
}

function queueChapterHighlight(){
  if(scrollUpdate)return;
  scrollUpdate=requestAnimationFrame(()=>{
    scrollUpdate=0;
    syncReportChapter();
  });
}

let reportPreviewFailed=false;

async function readReportPreview(key, url, retry=false){
  if(reportKey===key&&(!retry||reportLoading||reportModel))return;
  const sameReport=reportKey?.split(":")[0]===key.split(":")[0];
  if(!sameReport)resetReportPreview();
  reportKey=key;
  reportModel=null;
  reportPreviewFailed=false;
  const blocks=byId("report-blocks");
  blocks.setAttribute("aria-busy","true");
  for(const mark of blocks.querySelectorAll(".report-edit")){
    mark.setAttribute("aria-disabled","true");
    mark.tabIndex=-1;
  }
  byId("report-status").textContent="正在加载报告章节。";
  const request=api(url,undefined,{},AbortSignal.timeout(20000)).then(response=>response.json());
  reportLoading=request;
  try{
    const content=await request;
    if(reportKey!==key||reportLoading!==request)return;
    const previous=reportChapter, prior=reportCards.get(previous)?.getBoundingClientRect();
    reportModel=content;
    byId("report-status").textContent=content.sections.length?"":"这份报告没有可展示的文本或表格。";
    renderReportSections();
    const restored=reportCards.get(previous);
    if(restored&&prior&&prior.bottom>0&&prior.top<innerHeight){
      window.scrollBy(0,restored.getBoundingClientRect().top-prior.top);
    }
    syncReportChapter();
  }catch(error){
    if(reportKey===key&&reportLoading===request){
      clearReportContent();
      reportPreviewFailed=true;
      const detail=error.name==="TimeoutError"?"读取章节超时。":error.message;
      byId("report-status").textContent=detail+" 请重试预览。";
    }
  }finally{
    if(reportLoading===request){
      reportLoading=null;
      blocks.removeAttribute("aria-busy");
      buttons();
    }
  }
}

function resetReportPreview(){
  reportKey=null;
  reportModel=null;
  reportLoading=null;
  reportPreviewFailed=false;
  byId("report-blocks").removeAttribute("aria-busy");
  clearReportContent();
}

function clearReportContent(){
  reportChapter="";
  reportCards.clear();
  reportLinks.clear();
  byId("report-directory").replaceChildren();
  byId("report-blocks").replaceChildren();
}

document.addEventListener("DOMContentLoaded",()=>{
  window.addEventListener("scroll",queueChapterHighlight,{passive:true});
  window.addEventListener("resize",queueChapterHighlight);
  byId("report-top").onclick=()=>{
    const preview=byId("preview");
    preview.scrollIntoView({block:"start"});
    preview.querySelector("h2").focus({preventScroll:true});
  };
  byId("report-directory").onclick=event=>{
    const link=event.target.closest("a[data-chapter]");
    if(!link||event.ctrlKey||event.metaKey||event.shiftKey||event.altKey)return;
    const card=reportCards.get(link.dataset.chapter);
    if(!card)return;
    event.preventDefault();
    card.scrollIntoView({block:"start"});
    card.focus({preventScroll:true});
    highlightChapter(link.dataset.chapter);
  };
  const blocks=byId("report-blocks");
  blocks.onclick=event=>{
    if(reportLoading)return;
    const update=event.target.closest("button[data-apply-chapter]");
    if(update){applyDraftChapter(update.dataset.applyChapter);return;}
    const mark=event.target.closest("[data-report-tag]");
    if(mark&&draft&&!eventReport?.archived)locateDraftMark(mark);
  };
  blocks.onkeydown=event=>{
    const mark=event.target.closest("[data-report-tag]");
    if(mark&&(event.key==="Enter"||event.key===" ")){
      event.preventDefault();
      if(!event.repeat&&!reportLoading)mark.click();
    }
  };
});
