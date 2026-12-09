"use strict";

const byId = id => document.getElementById(id);
const labels = {ANNUAL:"年报", QUARTERLY:"季报", INTERIM:"中报"};
const kinds = {number:"Number", percentage:"Percentage", text:"Text", date:"Date"};
let token = "", products = [], activeProduct = null, productDetails = null, activeVersion = null;
let busy = false, fieldChanges = {}, fieldPage = 0, reportTypes = [];

function node(tag, text, klass) {
  const element = document.createElement(tag);
  if (text !== undefined) element.textContent = text;
  if (klass) element.className = klass;
  return element;
}

function button(label, action, klass = "") {
  const control = node("button", label, klass);
  control.type = "button";
  control.onclick = action;
  return control;
}

function link(label, href) {
  const a = node("a", label, "button");
  a.href = href;
  return a;
}

function tag(text, mood = "") {
  return node("span", text, "status-tag " + mood);
}

function notice(text = "", error = false) {
  byId("message").textContent = text;
  byId("message").classList.toggle("error", error);
}

async function api(path, body, name) {
  const options = body === undefined ? {} : {
    method:"POST", body:name ? body : JSON.stringify(body),
    headers:{"X-AFS-Token":token, ...(name ? {"X-Filename":encodeURIComponent(name)} : {})}
  };
  const response = await fetch(path, options);
  const payload = await response.json();
  if (!response.ok) throw new Error(payload.error || "操作失败。");
  return payload;
}

function setBusy(value) {
  busy = value;
  byId("template-file").disabled = busy;
}

async function task(operation) {
  if (busy) return;
  setBusy(true);
  notice();
  try {
    await operation();
  } catch (error) {
    notice(error.message, true);
  } finally {
    setBusy(false);
  }
}

function productUrl(product = activeProduct) {
  return "/api/products/" + encodeURIComponent(product);
}

function templateUrl(version = activeVersion.id) {
  return productUrl() + "/templates/" + encodeURIComponent(version);
}

function renderTree() {
  const tree = byId("product-tree");
  const search = byId("product-search").value.trim().toLowerCase();
  const groups = new Map();
  for (const product of products) {
    if (![product.name, product.id, product.group_name].join(" ").toLowerCase().includes(search)) continue;
    const group = product.group_name || "未分组";
    if (!groups.has(group)) groups.set(group, []);
    groups.get(group).push(product);
  }
  const openGroups = new Map([...tree.querySelectorAll("details")].map(item => [item.dataset.group, item.open]));
  tree.replaceChildren();
  for (const [group, members] of groups) {
    const detail = node("details"), list = node("ul");
    detail.dataset.group = group;
    detail.open = Boolean(search) || members.some(item => item.id === activeProduct) || (openGroups.get(group) ?? true);
    detail.append(node("summary", group), list);
    for (const product of members) {
      const row = node("li");
      const action = button(product.name, () => task(() => openProduct(product.id)), "tree-product");
      if (activeProduct === product.id) action.setAttribute("aria-current", "page");
      row.append(action);
      list.append(row);
    }
    tree.append(detail);
  }
  if (!groups.size) tree.append(node("p", search ? "未找到产品。" : "新建产品后导入 Word 模板。"));

}

async function loadProducts() {
  const data = await api("/api/products");
  token = data.token;
  reportTypes = data.report_types || [];
  const type = byId("template-type"), saved = type.value;
  type.replaceChildren(...reportTypes.map(item=>new Option(item.name,item.id)));
  if (reportTypes.some(item=>item.id===saved)) type.value = saved;
  products = data.products;
  renderTree();
}

function emptyRow(target, cells, text) {
  const row = node("tr"), cell = node("td", text, "empty");
  cell.colSpan = cells;
  row.append(cell);
  target.append(row);
}

function dateLabel(date) {
  return new Date(date).toLocaleString("zh-CN", {hour12:false});
}

function periodLabel(record) {
  return record.period_start + " 至 " + record.period_end;
}

function setProductTab(tab) {
  byId("version-view").hidden = tab !== "versions";
  byId("archive-view").hidden = tab !== "archive";
  for (const name of ["versions", "archive"]) {
    if (name === tab) byId(name + "-tab").setAttribute("aria-current", "page");
    else byId(name + "-tab").removeAttribute("aria-current");
  }
}

async function openProduct(id, requestedVersion) {
  const details = await api(productUrl(id));
  const product = products.find(item => item.id === id);
  activeProduct = id;
  productDetails = details;
  byId("archive-tab").hidden = !details.history.length;
  byId("product-start").hidden = true;
  byId("product").hidden = false;
  byId("product-title").textContent = product.name;
  byId("product-meta").textContent = product.id + (product.group_name ? " · " + product.group_name : "");
  renderTree();
  const requested = details.templates.find(item=>item.id===requestedVersion);
  if (requested) byId("template-type").value = requested.report_type;
  const versions = details.templates.filter(item => item.report_type === byId("template-type").value);
  const select = byId("version-list");
  select.replaceChildren();
  for (const version of versions) {
    select.add(new Option("v" + version.revision + " · " +
      (version.active ? "已启用" : version.confirmed_at ? "历史版本" : "待确认"), version.id));
  }
  const version = requested?.id || versions.find(item=>item.active)?.id || versions[0]?.id;
  byId("versions-label").hidden = !version;
  setProductTab("versions");
  if (version) {
    select.value = version;
    await showVersion(version);
  } else {
    activeVersion = null;
    byId("version-help").textContent = "导入 Word 以扫描占位符。";
    byId("version-content").replaceChildren();
  }
  const periods = byId("archive-period");
  periods.replaceChildren(new Option("全部报告期", ""));
  const periodsSeen = new Set();
  for (const row of details.history) {
    const key = [row.report_type,row.period_start,row.period_end].join("|");
    if (!periodsSeen.has(key)) {
      periods.add(new Option(labels[row.report_type] + " · " + periodLabel(row), key));
      periodsSeen.add(key);
    }
  }
  renderArchive();
}

function renderArchive() {
  const value = byId("archive-period").value, body = byId("archive-rows");
  body.replaceChildren();
  const entries = productDetails.history.filter(row => !value || value === [row.report_type,row.period_start,row.period_end].join("|"));
  byId("archive-count").textContent = entries.length + " 次导入";
  if (!entries.length) emptyRow(body, 4, "该产品暂无导入档案。");
  for (const entry of entries) {
    const row = node("tr"), period = node("td", labels[entry.report_type]), input = node("td", entry.filename);
    const check = node("td"), actions = node("td"), links = node("div", undefined, "buttons");
    period.append(node("small", periodLabel(entry)), entry.mode === "TEST" ? tag("TEST", "test") : tag("正式"));
    input.append(node("small", "v" + entry.revision + " · " + dateLabel(entry.created_at)));
    check.append(tag(entry.provided + " / " + entry.expected + " 字段", entry.blocking ? "problem" : "ok"),
      node("small", entry.blocking + " 项拦截 · " + entry.warnings + " 项提示"));
    const url = "/api/imports/" + entry.id;
    links.append(button("明细", () => task(() => showRecord(entry.id))), link("Excel", url + "/excel"));
    if (entry.has_word) links.append(link("Word", url + "/word"));
    if (entry.has_pdf) links.append(link("PDF", url + "/pdf"));
    actions.append(links); row.append(period, input, check, actions); body.append(row);
  }
}

async function showRecord(id) {
  const record = await api("/api/imports/" + id);
  const result = record.result, url = "/api/imports/" + id;
  byId("record-summary").textContent = record.product_id + " · " + record.period_end + " · " + record.mode + " · v" + record.template.revision;
  const downloads = byId("record-downloads");
  downloads.replaceChildren(link("下载归档 Excel", url + "/excel"), link("导出字段与 Check 明细", url + "/audit"),
    button("复制复核提示词", () => task(() => copyPrompt("review")), "text-button"));
  if (record.word_hash) downloads.append(link("下载归档 Word", url + "/word"));
  if (record.pdf_hash) downloads.append(link("下载归档 PDF", url + "/pdf"));
  const findings = [...result.integrity, ...result.results];
  const content = byId("record-results");
  content.replaceChildren(node("p", "匹配 " + result.provided + " / " + result.expected + " 字段 · " +
    result.blocking + " 项拦截 · " + result.warnings + " 项提示"));
  if (findings.length) {
    const wrap = node("div", undefined, "table-wrap"), table = node("table", undefined, "record-table");
    const head = node("thead"), header = node("tr"), rows = node("tbody");
    for (const label of ["Field ID / Rule", "Result", "Detail"]) header.append(node("th", label));
    head.append(header); table.append(head, rows); wrap.append(table); content.append(wrap);
    for (const item of findings) {
      const row = node("tr");
      row.append(node("td", item.field || item.rule), node("td", item.state), node("td", item.detail));
      rows.append(row);
    }
  }
  byId("record-dialog").showModal();
}

async function showVersion(version) {
  activeVersion = await api(templateUrl(version));
  fieldChanges = {};
  fieldPage = 0;
  renderVersion();
}

function renderVersion() {
  const version = activeVersion, profile = version.profile, draft = !version.confirmed_at;
  byId("version-help").textContent = "";
  const root = byId("version-content"), summary = node("div", undefined, "version-overview");
  const title = node("div"), filename = node("strong", version.filename), actions = node("div", undefined, "buttons");
  const state = draft ? tag("待确认") : productDetails.templates.some(item=>item.id===version.id&&item.active)?
    tag("已启用", "ok") : tag("历史版本");
  const info = node("p");
  info.append(state, document.createTextNode(" · v" + version.revision + " · " + dateLabel(version.created_at)));
  title.append(filename, info);
  const downloads = node("details", undefined, "version-downloads");
  const files = node("div", undefined, "version-download-links");
  files.append(link("下载 Word", templateUrl() + "/word"), link("导出字段与规则", templateUrl() + "/audit"));
  downloads.append(node("summary", "下载", "button"), files);
  actions.append(downloads);
  if (!draft) actions.append(button("复制为新版本", () => task(async () => {
    const next = await api(templateUrl() + "/clone", {});
    await openProduct(activeProduct, next.id);
    notice("已创建待确认的版本。");
  })));
  summary.append(title, actions);
  const metrics = node("div", undefined, "version-metrics");
  for (const item of [[Object.keys(profile.fields).length,"个字段"], [profile.rules.length,"条规则"]]) {
    const label = node("span");
    label.append(node("b", String(item[0])), document.createTextNode(item[1]));
    metrics.append(label);
  }
  const differences = node("details", undefined, "version-changes");
  differences.append(node("summary", "查看版本变化"));
  for (const [key, label] of Object.entries({added:"新增字段", removed:"移除字段", rules_to_review:"需重新配置的规则"})) {
    if (!version.changes[key].length) continue;
    const list = node("ul");
    for (const value of version.changes[key]) list.append(node("li", value));
    differences.append(node("strong", label), list);
  }
  if (differences.children.length === 1) differences.append(node("p", "字段清单与来源版本一致。", "empty"));
  if (version.changes.rules_to_review.length) {
    const warning = node("p", "部分旧规则引用了变化的字段。请在启用前检查规则配置。", "message error");
    root.replaceChildren(warning, summary, metrics, differences);
  } else root.replaceChildren(summary, metrics, differences);
  root.append(fieldEditor(profile.fields, draft), ruleEditor(profile.rules, draft));
  if (draft) {
    const controls = node("div", undefined, "buttons profile-actions");
    controls.append(button("保存草稿", () => task(async () => {
      await saveProfile();
      renderVersion();
      notice("已保存待确认版本。");
    })), button("启用模板", () => task(async () => {
      await saveProfile();
      const confirmed = await api(templateUrl() + "/confirm", {});
      await loadProducts();
      await openProduct(activeProduct, confirmed.id);
      notice("已确认并启用 v" + confirmed.revision + "。");
    }), "primary"));
    root.append(controls);
  }
}

function fieldEditor(fields, draft) {
  const wrap = node("details", undefined, "field-editor");
  wrap.open = draft;
  wrap.append(node("summary", "查看字段清单"));
  const options = node("div", undefined, "version-options"), searchLabel = node("label", "搜索字段"), search = node("input");
  const holder = node("div", undefined, "table-wrap"), table = node("table", undefined, "profile-table");
  const heading = node("thead"), top = node("tr"), body = node("tbody"), position = node("span");
  const previous = button("上一页", () => {fieldPage--; draw();});
  const next = button("下一页", () => {fieldPage++; draw();});
  search.type = "search";
  search.placeholder = "Field ID 或 Field Name";
  search.oninput = () => {fieldPage = 0; draw();};
  searchLabel.append(search);
  options.append(searchLabel, previous, next, position);
  for (const name of ["Field ID","Field Name","Data Type","Decimals","Zero Display","Required"]) top.append(node("th", name));
  heading.append(top); table.append(heading, body); holder.append(table);
  wrap.append(options, holder);
  function draw() {
    const term = search.value.trim().toLowerCase(), limit = 20;
    const entries = Object.entries(fields).filter(([key, field]) => (key + " " + field.name).toLowerCase().includes(term));
    const total = entries.length, start = fieldPage * limit;
    position.textContent = total ? (start + 1) + "–" + Math.min(start + limit, total) + " / " + total : "0";
    previous.disabled = !fieldPage;
    next.disabled = start + limit >= total;
    body.replaceChildren();
    if (!total) emptyRow(body, 6, "没有匹配的字段。");
    for (const [key, field] of entries.slice(start, start + limit)) {
      const row = node("tr"), current = {...field, ...fieldChanges[key]};
      const type = node("select"), places = node("input"), zero = node("select"), required = node("input");
      for (const [value, label] of Object.entries(kinds)) type.add(new Option(label, value));
      type.value = current.kind;
      places.type = "number"; places.min = 0; places.max = 10; places.value = current.places;
      zero.add(new Option("0","number"));
      zero.add(new Option(current.dash || "-","dash"));
      zero.value = current.zero_dash ? "dash" : "number";
      required.type = "checkbox"; required.checked = current.required;
      const controls = [[type, "kind", () => type.value], [places, "places", () => Number(places.value)],
                        [zero, "zero_dash", () => zero.value === "dash"],
                        [required, "required", () => required.checked]];
      row.append(node("td", key), node("td", current.name));
      for (const [control, property, value] of controls) {
        const cell = node("td");
        control.disabled = !draft || (control === zero && !["number","percentage"].includes(type.value));
        control.setAttribute("aria-label", property + " " + key);
        control.onchange = () => {
          if (!control.validity.valid || (control === places && places.value === "")) {
            control.value = (fieldChanges[key] || {})[property] ?? current[property];
            return;
          }
          (fieldChanges[key] ??= {})[property] = value();
          if (control === type) zero.disabled = !draft || !["number","percentage"].includes(type.value);
        };
        cell.append(control); row.append(cell);
      }
      body.append(row);
    }
  }
  draw();
  return wrap;
}

function ruleEditor(rules, draft) {
  const section = node("details", undefined, "rule-editor");
  section.append(node("summary", "Check 规则"), button("复制规则提示词", () => task(() => copyPrompt("rule")), "text-button"));
  if (draft) {
    const rulesInput = node("textarea");
    rulesInput.id = "rules-json";
    rulesInput.setAttribute("aria-label", "Check 规则 JSON");
    rulesInput.value = JSON.stringify(rules, null, 2);
    section.append(node("p", "请粘贴经核对的完整 JSON 数组，包含要保留的旧规则和本次新增规则。保存会以此数组更新整组规则。"), rulesInput);
  } else {
    const list = node("ul");
    for (const rule of rules) list.append(node("li", rule.id));
    if (rules.length) section.append(list);
    else section.append(node("p", "该版本没有规则。", "empty"));
  }
  return section;
}

async function saveProfile() {
  let rules;
  try {
    rules = JSON.parse(byId("rules-json").value);
  } catch {
    throw new Error("Check 规则的 JSON 格式有误。");
  }
  activeVersion = await api(templateUrl() + "/profile", {fields:fieldChanges, rules});
  fieldChanges = {};
}

const rulePrompt = `【AFS 模板 Check 规则】

请用同一产品、同一报告类型、同一模板版本的 Fields 和 Check Rules 清单核对或提出规则。保留现有规则的 ID 和定义，并列出建议新增、修改或移除的规则，由我确认。引用的 Field ID 必须逐字来自 Fields。若正在准备新 Word 模板，可先用经我确认的字段清单提出规则，待工作台扫描后再以实际 Fields 核对 JSON。

一、如何判定规则
• 检查主表小计、跨表同口径金额、期初至期末的变动，以及比较期和本期之间有依据的承接。逐条用表名、行列、表头、附注或底稿定位解释依据，核对期间、币种、单位、正负号及是否重述。展示值恰好相等只能作为待核线索。
• 每期都必须有值的字段用字段清单的 Required。只在某条件下必填的字段，将字段本身的 Required 设为 false，再用 kind 为 required 的规则，填 target 和 when。实际零值是已提供的值。
• 对账规则用 kind 为 reconcile，把比较式拆为 left、operator、right。表达式写裸 Field ID、数字常量、括号和 + - * /，单个表达式最长 1500 字符。比较符支持 ==、!=、>、>=、<、<=。避免 Excel 单元格引用、SUM、ROUND、ABS、AND、OR、IF 或其他函数。多条件无法表达、分母可能为零、字段缺失或口径不明时列为待确认。
• when 留空字符串表示始终适用，也可填一次比较，如 BS.BORROWINGS.CURRENT > 0。条件为假时结果为 SKIP。条件或公式因缺值无法计算时，结果按 severity 标为 BLOCK 或 WARN。
• 所有比较规则的 tolerance 填 "0"。使用 Excel 的原始输入精度。运算前统一币种、单位和正负号。对 == 而言，两侧差额必须为 0 才通过。
• severity 用 block 或 warn。口径已确认且错账时应阻止出稿的规则用 block。需人工复核的异常提示用 warn。逐条说明选择依据。Rule ID 用稳定、易读且唯一的英文名称，最长 150 字符。模板最多 200 条。

二、请分开输出人工核对表和可粘贴 JSON
1. 人工核对表列名使用 Rule ID | Action (Keep/Add/Modify/Remove) | Purpose | Field IDs | Word / Excel Evidence | Period | Currency / Unit | Tolerance Basis | Severity | Expected Test Result | Status。对新增和修改，至少给出一个应通过、一个应失败的例子。有条件的规则再给一个条件不适用的例子。
2. 另列 Pending Questions。每项写清规则或字段、原报告位置、已知证据、歧义、建议处理和需要我决定的事。对待确认的建议先不改动已有规则。若缺少完整旧规则，又需要追加，请先请我提供编辑框里的原 JSON。
3. 只有我确认后才输出最终规则，单独放在一个 JSON 代码块，首字符为 [、尾字符为 ]。键和字符串用双引号。无注释、尾逗号、Markdown 表格、说明文字或额外外层对象。输出可整组替换的数组，包含要保留的旧规则和已确认的改动。逐条确认 ID 唯一，引用字段齐全，required 用 target，reconcile 用 left、operator、right、tolerance。先自行核对 JSON 可解析、字段可识别。复制时只选 [ ] 及其中内容，粘贴至待确认的模板版本 → Check 规则 → 保存字段和规则。已启用的版本先点「复制为新版本」。保存校验格式和引用，再用有代表性的 Excel 数据验证规则结果后启用。

以下是两种规则的 JSON 结构示例。换成当前模板的字段和业务口径后再使用。第二条如果要做到「仅有借款时必填」，目标字段本身的 Required 须关闭。

[
  {
    "id": "Balance sheet balances (Current)",
    "kind": "reconcile",
    "left": "BS.TOTAL_ASSETS.CURRENT",
    "operator": "==",
    "right": "BS.TOTAL_LIABILITIES.CURRENT + BS.TOTAL_PARTNERS_CAPITAL.CURRENT",
    "tolerance": "0",
    "when": "",
    "severity": "block"
  },
  {
    "id": "Interest disclosure required when borrowings exist",
    "kind": "required",
    "target": "CASH_FLOW.CASH_PAID_DURING_THE_YEAR_FOR_INTEREST.CURRENT",
    "when": "BS.BORROWINGS.CURRENT > 0",
    "severity": "block"
  }
]`;

const wordPrompt = `【AFS Word 模板制作】

当前打开的是财务报告原件或已有模板。请先在不修改文件的情况下扫描可变内容并交付清单，经我确认后再修改 .docx 副本。若有上一版模板或工作台导出的 Fields 和 Check Rules，以同一产品、报告类型和口径的已确认配置为准。缺少材料时先列出需补的内容。

一、识别回填位置
• 逐节检查正文、主表、附注及相关页眉页脚、脚注和尾注。找出逐期变化的金额、比例、期间标题、日期和需要替换的文字。表格记录章节、表名、行标签、列标题及单元格位置。段落记录章节和原句短引。续表核对首张表的表头。
• 用表头和报告日期确定本期、比较期、实际起止日或时点。相同标签可能涉及期末余额、期间流量、重述比较数、期后事项，逐项核对。章号、附注引用号、页码、Word 自动字段、固定文本与固定单位保留。图片、图表、嵌入对象或无法稳定定位的值单列待处理。
• 根据原文识别数据类型、币种、单位、正负号、显示位数和零值样式。保留真实 0、空白、破折号三者的区别。显示破折号的含义不明确时请我确认。百分比数据按 Excel 小数填写，例如 12.5% 对应 0.125。Date 字段默认显示 YYYY-MM-DD。若报告要求英文长日期，请在清单中提出显示要求和 Text 方案。Number 和 Percentage 的小数位设为 0 到 10，保留 Excel 原始精度。

二、给出稳定的英文 Field ID
• Word 内使用半角双花括号，占位符中间不留空格，如 {{BS.TOTAL_ASSETS.CURRENT}}。Field ID 最长 120 字符，首字符是 A–Z，由大写英文字母、数字、下划线与点组成。下划线连接同一段内的单词，点连接非空层级。禁止全角标点、连字符及空格，如 {{BS.Total Assets}} 或 {{BS..TOTAL_ASSETS}}。
• 建议按「报表或附注前缀.指标名称.期间角色」命名。常用前缀 BS、OPS、CASH_FLOW、SOI、NOTES。用 CURRENT 表示本期，PRIOR 表示比较期。固定历史年或期后事项分别可用 FY2023、SUBSEQUENT，并在清单写清含义。按日期和列标题识别期间，不按列顺序判断。日期字段可用 {{REPORT.PERIOD_END.CURRENT}}；报告标题中的年份可用 {{REPORT.YEAR.CURRENT}}。
• 字段名称使用稳定的会计概念，避开当前金额、页码和行号。确需拆分时，用稳定的实体、币种、口径或显示角色区分。同一指标的重复位置只有在期间、口径、币种、单位、方向及显示要求一致时才复用同一个 ID。不同字段即使数值相同也保留各自的 ID。已使用的 ID 保持稳定；如建议改名，列明 Old ID → New ID 和受影响的规则、Excel 映射。

三、先交付核对清单，再修改 Word
1. 报告概况列出产品、报告类型、实际期间及整体币种和单位。字段清单每个拟替换位置一行，使用 Field ID | Field Name | Word Location | Original Display | Data Type (Number/Percentage/Date/Text) | Decimals | Required | Period Role | Actual Period | Currency | Unit | Format / Sign | Excel Source | Status。Field Name 用英文。同一 ID 多处出现时分别定位并汇总次数。未提供 Excel 时将来源标为 Pending。
2. 列出 Pending Questions。逐项标明章节、原文或表格位置、歧义、可选方案、推荐及需我提供的证据。优先列出期间或重述口径不明、破折号可能代表缺数、单位缩放、固定文字是否逐期更新、重复字段是否同口径、仅在条件满足时必填、以及公式无法追溯的情况。该项确认前保留原文。
3. 经确认后才在 .docx 副本里逐点替换，保留章节、表格、字体、字号、页眉页脚、标点和固定币种符号。比如 “an amount of US$3,601,292.” 改成 “an amount of US\${{NOTES.SUBSEQUENT_DISTRIBUTION.SUBSEQUENT}}.”，只替换金额。小数、千分位、百分号、负号或负数括号属于同一个待回填值，由显示格式生成。每个占位符完整放在同一段落或同一单元格的同一段落内。保留原来的段落和其他内容。无法安全修改 Word 时，交付逐项定位与替换前后的对照表。
4. 修改后逐项核对预期唯一 ID 数、占位符总数和每个 ID 的位置。单列漏项、未确认项或意外改动。导入 Word 后用工作台的实扫字段清单核对名称、类型、精度和必填，确认后再下载取数页。

` + rulePrompt;

const prompts = {
  word:wordPrompt,
  rule:rulePrompt,
  review:"请核对这份工作台导出的 Fields、Check Rules、Check Results 和 Imported Values。按 Field ID 及实际期间检查取数来源、币种、单位、规则公式与差额。逐条列出疑点、证据和建议改法，保留无法确认的项目供人工复核。"
};

async function copyPrompt(kind) {
  const prompt = prompts[kind];
  try {
    await navigator.clipboard.writeText(prompt);
  } catch {
    const active = document.activeElement, field = node("textarea");
    field.value = prompt;
    field.className = "clipboard-copy";
    (document.querySelector("dialog[open]") || document.body).append(field);
    field.select();
    try {
      if (!document.execCommand("copy")) throw new Error("剪贴板不可用，请检查浏览器权限。");
    } finally {
      field.remove();
      active?.focus();
    }
  }
  notice("已复制 Copilot 提示词。");
}

byId("product-search").oninput = renderTree;
byId("copy-word").onclick = () => task(() => copyPrompt("word"));
byId("versions-tab").onclick = () => setProductTab("versions");
byId("archive-tab").onclick = () => setProductTab("archive");
byId("version-list").onchange = () => task(() => showVersion(byId("version-list").value));
byId("template-type").onchange = () => task(() => openProduct(activeProduct));
byId("archive-period").onchange = renderArchive;
byId("template-file").onchange = event => {
  const input = event.target, file = input.files[0];
  if (file) task(async () => {
    try {
      const type = "?" + new URLSearchParams({report_type:byId("template-type").value});
      const result = await api(productUrl() + "/templates"+type, file, file.name);
      await openProduct(activeProduct, result.id);
      notice("Word 已扫描，确认字段和规则后即可启用。");
    } finally {
      input.value = "";
    }
  });
};
byId("add-product").onclick = () => {
  if (busy) return;
  byId("product-error").textContent = "";
  byId("new-product-form").reset();
  byId("product-dialog").showModal();
};
byId("cancel-product").onclick = () => byId("product-dialog").close();
byId("new-product-form").onsubmit = event => {
  event.preventDefault();
  task(async () => {
    byId("product-error").textContent = "";
    try {
      const product = await api("/api/products", {
        id:byId("new-id").value, name:byId("new-name").value, group_name:byId("new-group").value
      });
      byId("product-dialog").close();
      await loadProducts();
      await openProduct(product.id);
    } catch (error) {
      if (!byId("product-dialog").open) throw error;
      byId("product-error").textContent = error.message;
    }
  });
};
byId("close-record").onclick = () => byId("record-dialog").close();
byId("add-type").onclick = () => {
  byId("type-form").reset();
  byId("type-error").textContent="";
  byId("type-dialog").showModal();
};
byId("cancel-type").onclick = () => byId("type-dialog").close();
byId("type-form").onsubmit = event=>{
  event.preventDefault();
  task(async()=>{
    try {
      const type=await api("/api/report-types",{name:byId("type-name").value});
      byId("type-dialog").close();
      await loadProducts();
      byId("template-type").value=type.id;
      await openProduct(activeProduct);
    } catch(error) {
      if(!byId("type-dialog").open)throw error;
      byId("type-error").textContent=error.message;
    }
  });
};
task(async () => {
  await loadProducts();
  const query=new URLSearchParams(location.search);
  if(reportTypes.some(item=>item.id===query.get("type")))byId("template-type").value=query.get("type");
  const product=products.find(item=>item.id===query.get("product"))||products[0];
  if(product)await openProduct(product.id);
  else byId("product-start").hidden=false;
});
