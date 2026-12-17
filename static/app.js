const $ = id => document.getElementById(id);
const STATUSES = ["All", "Ready", "PDF Rendered", "Mailed", "Failed"];
const S = { event: null, info: null, draft: null, files: {}, sel: 0, fmt: "PDF",
            q: "", filter: "All", logQ: "", logFilter: "All", busy: false,
            baseSent: 0, timer: null };

/* ---------- helpers ---------- */
function h(tag, props = {}, ...kids) {
  const el = document.createElement(tag);
  for (const [k, v] of Object.entries(props)) {
    if (k === "class") el.className = v;
    else if (k.startsWith("on")) el[k] = v;
    else if (v === true) el.setAttribute(k, "");
    else if (v !== false && v != null) el.setAttribute(k, v);
  }
  el.append(...kids.flat().filter(x => x != null && x !== false));
  return el;
}
const slug = s => encodeURIComponent(s);

let toastTimer = null;
function show(text, isError) {
  const m = $("message");
  clearTimeout(toastTimer);
  m.textContent = text || "";
  m.hidden = !text;
  m.classList.toggle("error", !!isError);
  // errors stay until dismissed; friendly notices fade away on their own
  if (text && !isError) toastTimer = setTimeout(() => { m.hidden = true; }, 7000);
}
$("message").onclick = () => { $("message").hidden = true; };

async function api(url, options = {}) {
  options.headers = { "X-Requested-With": "certificates", ...options.headers };
  let response;
  try { response = await fetch(url, options); }
  catch { throw new Error("Cannot reach the server. Is app.py still running on the laptop?"); }
  const data = await response.json().catch(() => null);
  if (!response.ok || data === null)
    throw new Error((data && data.error) || "Request failed. Reload the page.");
  return data;
}
const post = (url, body) => api(url, { method: "POST",
  headers: { "Content-Type": "application/json" }, body: JSON.stringify(body || {}) });

/* ---------- derived data ---------- */
const students = () => S.draft ? S.draft.students : (S.info ? S.info.students : []);
const sheet = () => S.draft?.sheet || S.info?.sheet || null;
const template = () => S.draft?.template || S.info?.template || null;
const generated = () => !!(S.info && S.info.generated && !S.draft);

function matches(st, q, filter) {
  if (filter !== "All" && st.status !== filter) return false;
  if (!q) return true;
  return [st.sno, st.name, st.register, st.email, st.error, st.status]
    .some(v => String(v || "").toLowerCase().includes(q));
}
const visible = () => students().filter(st => matches(st, S.q, S.filter));
const count = status => students().filter(st => st.status === status).length;

function setHref(id, url) {
  if (url) $(id).setAttribute("href", url); else $(id).removeAttribute("href");
}

/* ---------- rendering ---------- */
function render() {
  const list = students(), info = S.info, sh = sheet(), tp = template();
  $("recordCount").textContent = `${list.length} RECORDS`;

  // stepper
  const hasFiles = (info?.has_excel && info?.has_template) || (S.draft && sh && tp);
  const step = !hasFiles ? 1 : !generated() ? 2 : 3;
  document.querySelectorAll(".step").forEach(el => {
    const n = +el.dataset.step;
    el.classList.toggle("done", n < step);
    if (n === step) el.setAttribute("aria-current", "step"); else el.removeAttribute("aria-current");
  });

  // spreadsheet card
  $("rowBadge").textContent = `${sh ? sh.row_count : 0} ROWS`;
  $("sheetName").textContent = S.files.excel?.name || (info?.has_excel ? "participants.xlsx (saved)" : "No file yet");
  $("sheetFile").classList.toggle("loaded", !!(S.files.excel || info?.has_excel));
  $("templateFileRow").classList.toggle("loaded", !!(S.files.template || info?.has_template));
  const cols = sh?.columns || {};
  const labels = { serial: "S.No", name: "Student Name", register: "Register Number", email: "Mail ID" };
  $("sheetChips").replaceChildren(...Object.entries(labels).map(([k, label]) =>
    h("span", { class: "chip " + (cols[k] ? "ok" : k === "serial" ? "opt" : sh ? "miss" : "") },
      label + (cols[k] ? "" : k === "serial" ? " (optional)" : sh ? " — missing" : ""))));
  $("sheetNotes").replaceChildren(
    ...(sh?.errors || []).map(t => h("li", { class: "e" }, t)),
    ...(sh?.warnings || []).map(t => h("li", {}, t)));

  // template card
  $("templateName").textContent = S.files.template?.name || (info?.has_template ? "certificate_template.pptx (saved)" : "No file yet");
  $("aspectBadge").textContent = tp && !tp.error ? `${tp.aspect} SLIDE` : "—";
  const tokenChips = (tp?.tokens || []).map(t =>
    h("span", { class: "chip " + (t.field ? "ok" : "miss") }, t.token));
  $("templateChips").replaceChildren(...tokenChips);
  const notes = [];
  if (tp?.error) notes.push(h("li", { class: "e" }, tp.error));
  else if (tp && !tp.tokens.length && (tp.legacy.name || tp.legacy.details))
    notes.push(h("li", {}, "No {{fields}} found — using the older text-box mode (name and branch/year boxes)."));
  else if (tp && !tp.tokens.length)
    notes.push(h("li", { class: "e" }, "No {{Student Name}} field found in this template."));
  for (const t of tp?.tokens || []) if (!t.field) notes.push(h("li", { class: "e" }, `${t.token} is not a known field and will be left as is.`));
  $("templateNotes").replaceChildren(...notes);

  renderMatrix(sh, tp);

  // save button
  const pending = S.files.excel || S.files.template;
  $("saveFiles").disabled = S.busy || !pending || (!S.event && !$("eventName").value.trim()) ||
    !!(S.draft?.sheet?.errors?.length) || !!S.draft?.template?.error;

  renderProgress();
  renderPreview();
  renderTable();
  renderLog();
  lockButtons();
}

function renderMatrix(sh, tp) {
  const cols = sh?.columns || {};
  const tokenFor = f => (tp?.tokens || []).find(t => t.field === f);
  const legacy = tp && !tp.tokens.length && tp.legacy.name;
  const row = (label, col, target, optional) => {
    const bound = !!col && (target === null || !!target || legacy);
    return h("div", { class: "map" + (optional ? " off" : "") },
      h("span", {}, label), h("span", { "aria-hidden": "true" }, "→"),
      h("span", { class: "to" + (target === null ? " plain" : bound ? "" : " miss") },
        target === null ? "Recipient Email" : target ? target.token : legacy ? "text box" : (tp ? "not in template" : "—")));
  };
  const rows = [
    row("Student Name", cols.name, tokenFor("name") || false),
    row("Register Number", cols.register, tokenFor("register") || false),
    row("Mail ID", cols.email, null),
    row("S.No (Optional)", cols.serial, tokenFor("serial") || false, true)];
  $("matrix").replaceChildren(...rows);
  const bound = (cols.name && (tokenFor("name") || legacy) ? 1 : 0) +
    (cols.register && (tokenFor("register") || legacy) ? 1 : 0) + (cols.email ? 1 : 0) +
    (cols.serial && tokenFor("serial") ? 1 : 0);
  $("boundCount").textContent = `${bound}/4 Bound`;
}

function eligible() { return students().filter(s => s.sendable); }

function renderProgress() {
  const list = students();
  const total = generated() ? list.filter(s => s.sendable || s.status === "Mailed").length : list.length;
  let done = count("Mailed");
  if (S.busy && S.jobAction === "send") done = Math.min(S.baseSent + (S.liveSent || 0), total);
  const pct = total ? Math.round(done / total * 100) : 0;
  $("railText").textContent = `${done} / ${total} Dispatched`;
  $("railPct").textContent = pct + "%";
  $("railBar").style.width = pct + "%";
  $("logBar").style.width = pct + "%";
  $("logPct").textContent = pct + "%";
  document.querySelector(".progress").setAttribute("aria-valuenow", pct);
}

function badge(status) {
  const cls = { "Mailed": "mailed", "PDF Rendered": "rendered", "Ready": "ready", "Failed": "failed" }[status];
  return h("span", { class: "status " + cls, role: "status" }, status);
}

function selected() {
  const list = students();
  return list.find(s => s.index === S.sel) || list[0] || null;
}

function renderPreview() {
  const st = selected(), list = students();
  const eventName = S.event || $("eventName").value.trim() || "New event";
  $("certEvent").textContent = eventName;
  $("prevBtn").disabled = $("nextBtn").disabled = !st;
  if (!st) {
    $("recordLabel").textContent = "No records";
    $("certName").textContent = "Upload a spreadsheet to begin";
    $("certReg").textContent = "—"; $("certSno").textContent = "NO. —";
    $("certFile").textContent = "—"; $("certStatus").textContent = "";
    $("certLinks").replaceChildren(); $("pdfFrameBox").hidden = true;
    $("previewNote").textContent = "";
    return;
  }
  $("recordLabel").textContent = `Record ${String(st.index + 1).padStart(2, "0")} of ${list.length} · ${st.email || "no email"}`;
  $("certSno").textContent = "NO. " + st.sno;
  $("certName").textContent = st.name || "(missing name)";
  $("certReg").textContent = st.register || "—";
  const ext = S.fmt.toLowerCase();
  $("certFile").textContent = (st.stem || `${st.sno}_${st.name.replace(/\s+/g, "_")}`) + "." + ext;
  $("certStatus").textContent = st.status + (st.error ? " — " + st.error : "");
  const file = st[ext];
  const base = `/files/${slug(S.event || "")}/${ext}/${slug(file || "")}`;
  $("certLinks").replaceChildren(...(file && generated() ? [
    h("a", { class: "link", href: base, target: "_blank", rel: "noopener" }, ext === "pdf" ? "Open PDF" : "Download PPTX")] : []));
  const frame = $("pdfFrame"), box = $("pdfFrameBox");
  const showPdf = S.fmt === "PDF" && !!file && generated();
  box.hidden = !showPdf;
  if (showPdf) { const src = base + "#toolbar=0"; if (frame.getAttribute("src") !== src) frame.setAttribute("src", src); }
  else frame.removeAttribute("src");
  $("previewNote").textContent = !generated() ? "Showing spreadsheet data. Generate certificates to preview the real file."
    : file ? (S.fmt === "PPTX" ? "PPTX files can't render in the browser — download to open in PowerPoint." : "")
    : S.fmt === "PDF" ? "No PDF for this student yet. Use “Generate PPTX & PDFs” (needs Microsoft PowerPoint)." : "No PPTX was generated for this student.";
}

function renderTable() {
  const list = students(), shown = visible();
  const tags = [["MAILED", count("Mailed"), "lime"], ["PDF", count("PDF Rendered"), ""],
                ["READY", count("Ready"), ""], ["FAILED", count("Failed"), ""]];
  $("countTags").replaceChildren(...tags.map(([t, n, c]) => h("span", { class: "tag " + c }, `${n} ${t}`)));
  $("statusFilter").replaceChildren(...STATUSES.map(f => h("button", {
    type: "button", "aria-pressed": String(S.filter === f),
    onclick: () => { S.filter = f; renderTable(); } }, f)));
  $("rows").replaceChildren(...shown.map(st => {
    const on = st.index === (selected()?.index);
    const tr = h("tr", { tabindex: "0", "data-index": st.index, "aria-selected": on ? "true" : null,
        onclick: () => pick(st.index),
        onkeydown: e => { if (e.key === "Enter" || e.key === " ") { e.preventDefault(); pick(st.index); } } },
      h("td", { class: "m" }, st.sno),
      h("td", { class: "n" }, st.name || "—"),
      h("td", { class: "m" }, st.register || "—"),
      h("td", { class: "ms" }, st.email || "—", ...st.issues.filter(i => /email/i.test(i)).map(i => h("span", { class: "issue" }, i))),
      h("td", {}, h("span", { class: "fmt" + (st.pptx ? "" : " off") }, "PPTX"), h("span", { class: "fmt" + (st.pdf ? "" : " off") }, "PDF")),
      h("td", {}, badge(st.status), ...st.issues.filter(i => !/email/i.test(i)).map(i => h("span", { class: "issue" }, i))));
    return tr;
  }));
  const empty = $("emptyRows");
  empty.hidden = shown.length > 0;
  empty.textContent = list.length ? "No students match this search or filter." :
    "No records yet. Choose a spreadsheet to see its rows here.";
}

function pick(index) {
  S.sel = index;
  renderPreview();
  document.querySelectorAll("#rows tr").forEach(tr => {
    const on = +tr.dataset.index === index;
    if (on) tr.setAttribute("aria-selected", "true"); else tr.removeAttribute("aria-selected");
  });
}
function step(delta) {
  const list = visible();
  if (!list.length) return;
  const at = list.findIndex(s => s.index === S.sel);
  const next = list[(at + delta + list.length) % list.length];
  pick(next.index);
  document.querySelector(`#rows tr[data-index="${next.index}"]`)?.scrollIntoView({ block: "nearest" });
}

/* ---------- delivery log ---------- */
function renderLog() {
  const list = students();
  const queued = list.filter(s => s.sendable || s.status === "Mailed").length;
  $("stQueued").textContent = queued;
  $("stSent").textContent = count("Mailed");
  $("stPdf").textContent = list.filter(s => s.pdf).length;
  $("stFailed").textContent = count("Failed");
  setHref("exportLog", S.event && list.length ? `/download/${slug(S.event)}/log.csv` : null);
  setHref("logZip", S.event && S.info?.pdf ? `/download/${slug(S.event)}/pdf` : null);

  $("logFilter").replaceChildren(...STATUSES.map(f => h("button", {
    type: "button", "aria-pressed": String(S.logFilter === f),
    onclick: () => { S.logFilter = f; renderLog(); } }, f)));
  const shown = list.filter(s => matches(s, S.logQ, S.logFilter));
  $("logRows").replaceChildren(...shown.map(s => h("tr", {},
    h("td", { class: "m" }, s.sno), h("td", {}, s.name || "—"),
    h("td", { class: "m" }, s.register || "—"), h("td", { class: "ms" }, s.email || "—"),
    h("td", { class: "ms" }, s.time || "—"),
    h("td", {}, badge(s.status), s.error ? h("span", { class: "reason" }, s.error) : null),
    h("td", {}, h("div", { class: "row gap-s wrap" },
      s.status === "Failed" && generated()
        ? h("button", { type: "button", class: "btn sm", onclick: () => retry(s.register),
            "aria-label": `Retry ${s.name}` }, "Retry") : null,
      s.pdf && generated()
        ? h("a", { class: "btn sm", target: "_blank", rel: "noopener",
            href: `/files/${slug(S.event || "")}/pdf/${slug(s.pdf)}`,
            "aria-label": `Open PDF for ${s.name}` }, "Open PDF") : null)))));
  const empty = $("emptyLog");
  empty.hidden = shown.length > 0;
  empty.textContent = list.length ? "No log rows match this filter." : "Nothing queued yet.";
}

/* ---------- buttons / jobs ---------- */
function lockButtons() {
  const gen = generated(), noDraft = !S.draft;
  const set = (id, off) => { $(id).disabled = !!off; };
  set("btnGenerate", S.busy || !noDraft || !(S.info?.has_excel && S.info?.has_template) || !!S.info?.sheet?.errors?.length);
  set("btnTest", S.busy || !gen);
  set("btnCheck", S.busy || !gen);
  set("btnSendAll", S.busy || !noDraft || !(S.info?.has_excel && S.info?.has_template) || !!S.info?.sheet?.errors?.length);
  set("retryAll", S.busy || !gen || !count("Failed"));
  // show a spinner on the button whose task is running
  const LOAD = { generate: "btnGenerate", pdf: "btnGenerate", send: "btnSendAll",
                 test: "btnTest", check: "btnCheck", retry: "retryAll" };
  const busyId = S.busy ? (S.sendFlow ? "btnSendAll" : LOAD[S.jobAction]) : null;
  for (const id of ["btnGenerate", "btnSendAll", "btnTest", "btnCheck", "retryAll"])
    $(id).classList.toggle("loading", id === busyId);
  for (const [id, kind, n] of [["zipPptx", "pptx", S.info?.pptx], ["zipPdf", "pdf", S.info?.pdf]]) {
    setHref(id, gen && n ? `/download/${slug(S.event)}/${kind}` : null);
  }
}

const mailForm = () => ({ sender: $("sender").value, subject: $("subject").value,
                          body: $("body").value, password: $("password").value });

function waitForJob() {
  return new Promise(resolve => {
    const tick = async () => {
      clearTimeout(S.timer);
      let job;
      try { job = await api("/api/job"); }
      catch (e) { show(e.message, true); S.timer = setTimeout(tick, 3000); return; }
      S.busy = job.running; S.jobAction = job.action;
      S.liveSent = job.log.filter(l => l.startsWith("Sent:")).length;
      if (job.action) {
        $("jobCard").hidden = false;
        $("jobTitle").textContent = `${job.action} · ${job.event} · ` +
          (job.running ? "running…" : job.ok ? "finished" : "failed (see below)");
        $("jobLog").textContent = job.log.join("\n");
        $("jobLog").scrollTop = $("jobLog").scrollHeight;
      }
      if (job.running) { renderProgress(); lockButtons(); S.timer = setTimeout(tick, 1000); return; }
      await refresh();
      resolve(job);
    };
    tick();
  });
}

async function start(action, body) {
  show("");
  S.busy = true; S.jobAction = action; S.liveSent = 0;
  S.baseSent = count("Mailed");
  lockButtons();
  try { await post(`/api/events/${slug(S.event)}/${action}`, body); }
  catch (e) { S.busy = false; show(e.message, true); lockButtons(); return null; }
  const job = await waitForJob();
  if (!job.ok) show(`${action} did not finish cleanly — see the task output in the Dispatch & Delivery Log tab.`, true);
  return job;
}

async function generateAll() {
  const job = await start("generate", { use_sno: $("useSno").checked });
  if (!job || !job.ok) return false;
  const pdf = await start("pdf");
  return !!(pdf && pdf.ok);
}

function openConfirm() {
  const list = students();
  const waiting = list.filter(s => s.sendable && s.status !== "Mailed");
  const already = list.filter(s => s.status === "Mailed").length;
  const excluded = list.filter(s => !s.sendable && s.status !== "Mailed");
  const invalid = excluded.filter(s => s.issues.some(i => /email/i.test(i) && !/Duplicate/.test(i))).length;
  const dupReg = excluded.filter(s => s.issues.some(i => /Duplicate register/.test(i))).length;
  const dupMail = list.filter(s => s.issues.includes("Duplicate email")).length;
  const tp = template();
  const fields = tp?.tokens?.length ? tp.tokens.map(t => t.token).join(" ") : "text boxes (older template)";
  const rows = [["Recipients to email now", waiting.length], ["Already mailed (skipped)", already],
    ["Excluded: missing/invalid email", invalid], ["Excluded: duplicate register no.", dupReg],
    ["Excluded: other issues", Math.max(excluded.length - invalid - dupReg, 0)],
    ["Template fields detected", fields], ["Sender", $("sender").value || "—"]];
  $("confirmList").replaceChildren(...rows.flatMap(([k, v]) => [h("dt", {}, k), h("dd", {}, String(v))]));
  const warn = $("confirmWarn");
  warn.hidden = !(dupMail || !$("password").value);
  warn.textContent = [dupMail ? `${dupMail} rows share an email address; each still gets its own certificate.` : "",
    !$("password").value ? "Enter the Gmail App Password under Mail settings first." : ""].filter(Boolean).join(" ");
  $("confirmGo").disabled = !waiting.length || !$("password").value;
  $("confirm").returnValue = "";
  $("confirm").showModal();
}

$("confirm").addEventListener("close", async () => {
  if ($("confirm").returnValue === "go") await start("send", mailForm());
});

function retry(register) { return doRetry(register); }
async function doRetry(register) {
  if (!$("password").value) { show("Enter the Gmail App Password under Mail settings, then retry.", true);
    document.querySelector(".mailbox").open = true; return; }
  await start("retry", { ...mailForm(), register: register || "" });
  setView("log");
}

$("btnGenerate").onclick = generateAll;
$("btnCheck").onclick = () => start("check").then(() => setView("log"));
$("btnTest").onclick = async () => {
  if (!$("password").value) { show("Enter the Gmail App Password under Mail settings first.", true);
    document.querySelector(".mailbox").open = true; return; }
  await start("test", mailForm());
};
$("btnSendAll").onclick = async () => {
  if (!generated() || S.info.stale) {
    S.sendFlow = true;
    let ok = false;
    try { ok = await generateAll(); } finally { S.sendFlow = false; lockButtons(); }
    if (!ok) return;
  }
  openConfirm();
};
$("retryAll").onclick = () => doRetry("");

/* ---------- views ---------- */
function setView(name) {
  const log = name === "log";
  $("viewWorkspace").hidden = log; $("viewLog").hidden = !log;
  $("tabWorkspace").setAttribute("aria-selected", String(!log));
  $("tabLog").setAttribute("aria-selected", String(log));
}
$("tabWorkspace").onclick = () => setView("workspace");
$("tabLog").onclick = () => setView("log");

document.querySelectorAll(".seg [data-fmt]").forEach(b => b.onclick = () => {
  S.fmt = b.dataset.fmt;
  document.querySelectorAll(".seg [data-fmt]").forEach(x => x.setAttribute("aria-pressed", String(x === b)));
  renderPreview();
});
$("prevBtn").onclick = () => step(-1);
$("nextBtn").onclick = () => step(1);
document.addEventListener("keydown", e => {
  if (e.key !== "ArrowLeft" && e.key !== "ArrowRight") return;
  if (/^(INPUT|TEXTAREA|SELECT)$/.test(e.target.tagName) || $("confirm").open || $("viewWorkspace").hidden) return;
  e.preventDefault();
  step(e.key === "ArrowRight" ? 1 : -1);
});
$("search").oninput = e => { S.q = e.target.value.trim().toLowerCase(); renderTable(); };
$("logSearch").oninput = e => { S.logQ = e.target.value.trim().toLowerCase(); renderLog(); };
$("eventName").oninput = render;

/* ---------- events, files ---------- */
async function loadEvents(selectName) {
  const names = await api("/api/events");
  $("eventPick").replaceChildren(h("option", { value: "" }, names.length ? "Choose an event…" : "No events yet"),
    ...names.map(n => h("option", { value: n }, n)));
  $("eventPick").value = selectName ?? S.event ?? "";
}

async function select(name) {
  S.event = name; S.info = null; S.draft = null; S.files = {}; S.sel = 0;
  $("excelFile").value = ""; $("templateFile").value = "";
  $("eventNameRow").hidden = !!name;
  show("");
  await loadEvents(name || "");
  await refresh();
}

async function refresh() {
  const name = S.event;
  const data = name ? await api("/api/events/" + slug(name)) : null;
  if (name !== S.event) return;
  S.info = data;
  if (data && !data.students.some(s => s.index === S.sel)) S.sel = data.students[0]?.index ?? 0;
  render();
}

async function checkFiles(kind, file) {
  S.files[kind] = file || undefined;
  const form = new FormData();
  for (const k of ["excel", "template"]) if (S.files[k]) form.set(k, S.files[k]);
  if (!S.files.excel && !S.files.template) { S.draft = null; render(); return; }
  try {
    const result = await api("/api/parse", { method: "POST", body: form });
    const sh = result.sheet, tp = result.template;
    S.draft = {
      sheet: sh || S.info?.sheet || null, template: tp || S.info?.template || null,
      students: sh ? sh.rows.map(r => ({ ...r, status: "Ready", error: "", time: "", pptx: "", pdf: "", sendable: false, stem: "" }))
                   : (S.info?.students || []) };
    S.sel = S.draft.students[0]?.index ?? 0;
    if (sh?.errors.length) show(sh.errors.join(" "), true); else show("");
    if (tp?.error) show(tp.error, true);
  } catch (e) { S.draft = null; show(e.message, true); }
  render();
}
$("excelFile").onchange = e => checkFiles("excel", e.target.files[0]);
$("templateFile").onchange = e => checkFiles("template", e.target.files[0]);

/* drag & drop onto the upload boxes (clicking them still opens the file picker) */
window.addEventListener("dragover", e => e.preventDefault());   // stop the browser opening a dropped file
window.addEventListener("drop", e => e.preventDefault());
document.querySelectorAll(".dropzone").forEach(zone => {
  const input = $(zone.dataset.for), allowed = zone.dataset.accept.split(",");
  const over = on => zone.classList.toggle("over", on);
  zone.addEventListener("dragenter", e => { e.preventDefault(); over(true); });
  zone.addEventListener("dragover", e => { e.preventDefault(); over(true); });
  zone.addEventListener("dragleave", e => { if (!zone.contains(e.relatedTarget)) over(false); });
  zone.addEventListener("drop", e => {
    e.preventDefault(); e.stopPropagation(); over(false);
    const file = e.dataTransfer?.files?.[0];
    if (!file) return;
    if (!allowed.some(ext => file.name.toLowerCase().endsWith(ext))) {
      show(`Please drop a ${allowed.join(" or ")} file here.`, true); return;
    }
    const dt = new DataTransfer(); dt.items.add(file);
    input.files = dt.files;
    input.dispatchEvent(new Event("change"));
  });
});

$("saveFiles").onclick = async () => {
  const form = new FormData();
  const name = S.event || $("eventName").value.trim();
  form.set("event", name);
  if (S.files.excel) form.set("excel", S.files.excel);
  if (S.files.template) form.set("template", S.files.template);
  try {
    const result = await api("/api/upload", { method: "POST", body: form });
    await select(result.event);
    show("Files saved. Next: Generate PPTX & PDFs.");
  } catch (e) { show(e.message, true); }
};

$("newEvent").onclick = () => select(null);
$("eventPick").onchange = e => e.target.value ? select(e.target.value) : select(null);

(async () => {
  try {
    const names = await api("/api/events");
    await select(names.length === 1 ? names[0] : null);
    await waitForJob();   // picks up a task already running, e.g. after a page reload
  } catch (e) { show(e.message, true); }
})();
