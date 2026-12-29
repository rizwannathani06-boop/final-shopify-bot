const $ = (s, el = document) => el.querySelector(s);
const esc = (s) => String(s ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));

let STATE = null;
let viewJob = "";     // job shown on screen; "" = the active job
let clockOffset = 0;
let ui = {};          // per-bot DOM refs + last rendered signatures
let selected = localStorage.getItem("selectedBot") || "scrape";  // bot page shown on the right

const STATUS_LABEL = {
  idle: "Idle", ready: "Ready", running: "Running", waiting: "Limit - waiting", stopping: "Stopping",
  done: "Done", failed: "Failed", stopped: "Stopped", limit: "Limit reached",
};

// ---------------------------------------------------------------- helpers
async function api(path, opts = {}) {
  const res = await fetch(path, opts);
  let data = {};
  try { data = await res.json(); } catch { /* empty body */ }
  if (!res.ok) throw new Error(data.detail || `Request failed (${res.status})`);
  return data;
}
const post = (path, body) => api(path, {
  method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify(body || {}),
});
const botUrl = (id, tail) => `/api/jobs/${encodeURIComponent(STATE.job)}/bots/${id}/${tail}`;

function toast(text, kind = "") {
  const t = document.createElement("div");
  t.className = `toast ${kind}`;
  t.textContent = text;
  $("#toasts").appendChild(t);
  setTimeout(() => t.remove(), kind === "err" ? 7000 : 4000);
}

function fmtSize(b) {
  if (b < 1024) return `${b} B`;
  if (b < 1048576) return `${(b / 1024).toFixed(1)} KB`;
  return `${(b / 1048576).toFixed(1)} MB`;
}
function fmtDur(sec) {
  if (sec == null || !isFinite(sec) || sec < 0) return "-";
  sec = Math.round(sec);
  const h = Math.floor(sec / 3600), m = Math.floor((sec % 3600) / 60), s = sec % 60;
  return h ? `${h}h ${m}m` : m ? `${m}m ${s}s` : `${s}s`;
}
function fmtTime(ts) {
  if (!ts) return "";
  return new Date(ts * 1000).toLocaleString("en-GB", { day: "2-digit", month: "short", hour: "2-digit", minute: "2-digit" });
}
const now = () => Date.now() / 1000 + clockOffset;
const statusLabel = (b) => (b.display === "waiting" && b.wait?.state === "offline" ? "No internet - waiting" : STATUS_LABEL[b.display] || b.display);
const isActive = (b) => ["running", "waiting", "stopping"].includes(b.display);
const canResume = (b) => b.resumable && b.remaining > 0 && ["stopped", "failed", "limit"].includes(b.display);
const plural = (n, word) => `${n} ${word}`;

function openPath(path, mode = "file") {
  post("/api/open", { path, mode }).catch((e) => toast(e.message, "err"));
}
function download(path) {
  window.location.href = `/api/download?path=${encodeURIComponent(path)}`;
}
function downloadZip(path) {
  toast("Preparing the ZIP file, please wait...");
  window.location.href = `/api/zip?path=${encodeURIComponent(path)}`;
}

// ---------------------------------------------------------------- modal
function modal(title, bodyHtml, buttons = [], wide = false) {
  $("#modalTitle").textContent = title;
  $("#modalBody").innerHTML = bodyHtml;
  $("#modal").classList.toggle("wide", wide);
  const foot = $("#modalFoot");
  foot.innerHTML = "";
  buttons.forEach((b) => {
    const el = document.createElement("button");
    el.className = `btn ${b.cls || ""}`;
    el.textContent = b.label;
    el.onclick = () => { if (b.onClick) b.onClick(); if (b.close !== false) closeModal(); };
    foot.appendChild(el);
  });
  $("#modalBack").classList.remove("hidden");
}
function closeModal() { $("#modalBack").classList.add("hidden"); }
$("#modalClose").onclick = closeModal;
$("#modalBack").addEventListener("click", (e) => { if (e.target.id === "modalBack") closeModal(); });
document.addEventListener("keydown", (e) => {
  if (e.key === "Escape") { closeModal(); $("#lightbox").classList.add("hidden"); }
});
$("#lightbox").onclick = () => $("#lightbox").classList.add("hidden");

// ---------------------------------------------------------------- bot actions
function confirmRun(b, action) {
  const resume = !action && canResume(b);
  const label = action ? action.label : resume ? "Resume" : "Run";
  const inputs = b.inputs.map((f) => `${esc(f.name)}${f.rows != null ? ` (${f.rows} rows)` : ""}`).join("<br>");
  const imgs = b.images.map((i) => `${esc(i.label)}: ${i.count} images in ${i.folders} SKU folders`).join("<br>") || "-";
  const notes = [];
  if (resume) notes.push(`${plural(b.remaining, b.unit)} are left. Finished items are skipped and the bot continues from where it stopped.`);
  if (b.progress.next && (resume || b.progress.last)) {
    notes.push(`Last complete: ${b.progress.last || "none yet"}. The bot continues from ${b.progress.next}.`);
  }
  else if (b.resumable && b.progress.done) notes.push("Items that are already finished in this job will be skipped.");
  if (b.id === "scrape" && !action) {
    const picked = document.querySelector("input[name=pageScrapSource]:checked")?.value || "ebay";
    modal("Product Scrap", `
      <p>Choose the source. The sheet and images are saved in the Product Scrap folder, which Split and Fix Image Names already use.</p>
      <label class="lbl"><input type="radio" name="scrapSource" value="ebay" ${picked === "ebay" ? "checked" : ""}> eBay</label>
      <label class="lbl"><input type="radio" name="scrapSource" value="amazon" ${picked === "amazon" ? "checked" : ""}> Amazon</label>
      <label class="lbl"><input type="radio" name="scrapSource" value="costway" ${picked === "costway" ? "checked" : ""}> Costway</label>
      <div class="note hidden" id="costwayNote">Uses the Costway file already uploaded in Product Scrap. SKUs in that file stay as they are. Image - 01 to Image - 10 are downloaded into each SKU folder, then output.xlsx is written for Split and SEO. Updated Price is the cost, Sale Price is the selling price, and RRP is the compare-at price.</div>
      <div class="note" id="browserNote">If the site asks for verification, solve it in the Chrome window that opens. The bot will wait.</div>
    `, [
      { label: "Cancel", cls: "ghost" },
      { label: "OK", cls: "primary", onClick: () => runBot(b.id, "run", document.querySelector("input[name=scrapSource]:checked")?.value || "ebay") },
    ]);
    const syncSource = () => {
      const costway = document.querySelector("input[name=scrapSource]:checked")?.value === "costway";
      $("#costwayNote").classList.toggle("hidden", !costway);
      $("#browserNote").classList.toggle("hidden", costway);
    };
    document.querySelectorAll("input[name=scrapSource]").forEach((el) => el.addEventListener("change", syncSource));
    syncSource();
    return;
  }
  if (b.id === "seo" && !action) {
    const picked = b.source || "desktop";
    const inputs = b.inputs.map((f) => `${esc(f.name)}${f.rows != null ? ` (${f.rows} rows)` : ""}`).join("<br>") || "-";
    modal(`${b.name}: ${label}?`, `
      <p>How should the SEO content be written? Every batch file in the input folder is done, in order.</p>
      <label class="lbl"><input type="radio" name="seoSource" value="desktop" ${picked === "desktop" ? "checked" : ""}> Claude Desktop (the chat window)</label>
      <label class="lbl"><input type="radio" name="seoSource" value="local" ${picked === "local" ? "checked" : ""}> Local (Claude Code on this PC)</label>
      <div class="kv">
        <div class="k">Batches</div><div class="v">${inputs}</div>
        <div class="k">Output folder</div><div class="v">${esc(b.output_dir)}</div>
      </div>
      ${notes.map((n) => `<div class="note">${esc(n)}</div>`).join("")}
      <div class="note" id="seoDesktopNote">Claude Desktop must be open and signed in. The bot types into its window, so do not use the PC while it runs.</div>
      <div class="note hidden" id="seoLocalNote">Claude Code reads each product row, looks at its images itself and writes the content. No window is used, so you can keep working. The same CSV, image names and Bunny upload as Claude Desktop. Claude Code must be signed in once (run claude in PowerShell, type /login).</div>
    `, [
      { label: "Cancel", cls: "ghost" },
      { label: `Start ${label.toLowerCase()}`, cls: "primary", onClick: () => runBot(b.id, "run", document.querySelector("input[name=seoSource]:checked")?.value || "desktop") },
    ]);
    const syncSeo = () => {
      const local = document.querySelector("input[name=seoSource]:checked")?.value === "local";
      $("#seoLocalNote").classList.toggle("hidden", !local);
      $("#seoDesktopNote").classList.toggle("hidden", local);
    };
    document.querySelectorAll("input[name=seoSource]").forEach((el) => el.addEventListener("change", syncSeo));
    syncSeo();
    return;
  }
  if (b.id === "images") notes.push("A ChatGPT Chrome window will open. If it asks you to sign in, sign in there.");
  modal(`${b.name}: ${label}?`, `
    <div class="kv">
      <div class="k">Job</div><div class="v">${esc(STATE.job)}</div>
      <div class="k">Input</div><div class="v">${inputs}</div>
      <div class="k">Input folder</div><div class="v">${esc(b.input_dir)}</div>
      <div class="k">Output folder</div><div class="v">${esc(b.output_dir)}</div>
      <div class="k">Images</div><div class="v">${imgs}</div>
    </div>
    ${notes.map((n) => `<div class="note">${esc(n)}</div>`).join("")}
  `, [
    { label: "Cancel", cls: "ghost" },
    { label: `Start ${label.toLowerCase()}`, cls: "primary", onClick: () => runBot(b.id, action ? action.id : "run") },
  ]);
}

async function runBot(id, action, source) {
  try { const r = await post(botUrl(id, "run"), { action, source: source || "" }); toast(r.message, "ok"); refresh(); }
  catch (e) { toast(e.message, "err"); }
}

function confirmStop(b) {
  const extra = b.resumable ? " You can resume it later from the same point." : "";
  modal(`Stop ${b.name}?`, `<p>The bot will stop immediately. Work that is already finished stays saved.${extra}</p>`, [
    { label: "Keep running", cls: "ghost" },
    { label: "Stop the bot", cls: "stop", onClick: async () => {
      try { const r = await post(botUrl(b.id, "stop")); toast(r.message); refresh(); }
      catch (e) { toast(e.message, "err"); }
    } },
  ]);
}

async function upload(id, fileList) {
  const b = STATE.bots.find((x) => x.id === id);
  if (!fileList.length) return;
  if (isActive(b)) return toast("The bot is running. Upload again after it has finished or been stopped.", "err");
  const fd = new FormData();
  [...fileList].forEach((f) => fd.append("files", f));
  try {
    const r = await api(botUrl(id, "upload"), { method: "POST", body: fd });
    toast(r.message, "ok");
    refresh();
  } catch (e) { toast(e.message, "err"); }
}

async function usePrevious(id) {
  try { const r = await post(botUrl(id, "use-previous")); toast(r.message, "ok"); refresh(); }
  catch (e) { toast(e.message, "err"); }
}

async function runTool(id, tool, ask) {
  if (ask && !confirm(ask)) return;
  try { const r = await post(botUrl(id, `tool/${tool}`)); toast(r.message, "ok"); }
  catch (e) { toast(e.message, "err"); }
}

async function gallery(key) {
  let g;
  try { g = await api(`/api/jobs/${encodeURIComponent(STATE.job)}/gallery/${key}`); }
  catch (e) { return toast(e.message, "err"); }
  const total = g.folders.reduce((a, f) => a + f.count, 0);
  const render = (q) => {
    const list = g.folders.filter((f) => f.sku.toLowerCase().includes(q.toLowerCase()));
    return list.slice(0, 150).map((f) => `
      <div class="gsku">
        <div class="gsku-head"><div><b>${esc(f.sku)}</b><span>${f.count} images</span></div>
          <button class="btn sm ghost" data-open="${esc(f.path)}">Open folder</button></div>
        <div class="ggrid">${f.images.map((im) =>
          `<img loading="lazy" src="/api/img?path=${encodeURIComponent(im.path)}" title="${esc(im.name)}" data-name="${esc(im.name)}">`).join("")}</div>
      </div>`).join("") + (list.length > 150 ? `<p class="empty">Showing the first 150 SKUs. Use the search box to find others.</p>` : "")
      || `<p class="empty">No images found.</p>`;
  };
  modal(`${g.label}: ${g.folders.length} SKUs, ${total} images`,
    `<input class="gsearch" id="gq" placeholder="Search by SKU..."><div id="glist">${render("")}</div>`,
    [{ label: "Open folder", cls: "ghost", close: false, onClick: () => openPath(g.path, "folder") },
     { label: "Download ZIP", cls: "ghost", close: false, onClick: () => downloadZip(g.path) },
     { label: "Close", cls: "primary" }], true);
  $("#gq").oninput = (e) => { $("#glist").innerHTML = render(e.target.value); };
  $("#glist").parentElement.onclick = (e) => {
    const t = e.target;
    if (t.dataset.open) openPath(t.dataset.open, "folder");
    if (t.tagName === "IMG") {
      $("#lightboxImg").src = t.src;
      $("#lightboxName").textContent = t.dataset.name;
      $("#lightbox").classList.remove("hidden");
    }
  };
}

// ---------------------------------------------------------------- jobs
function switchJob(name) {
  post("/api/jobs/activate", { name })
    .then((r) => { viewJob = name; resetCards(); toast(r.message, "ok"); refresh(); })
    .catch((e) => toast(e.message, "err"));
}

let skuLoadedFor = "";

function resetCards() {
  $("#views").innerHTML = "";
  ui = {};
  skuLoadedFor = "";
}

function selectBot(id) {
  selected = id;
  bigFileOpen = false;
  localStorage.setItem("selectedBot", id);
  render();
  if (id === "stock") loadStock();
  const target = id === "reviews" ? $("#reviewsView") : id === "sku" ? $("#skuView") : id === "stock" ? $("#stockView") : $("#views");
  if (target) target.scrollIntoView({ block: "start" });
  const r = ui[id];
  if (r && r.log) r.log.scrollTop = r.log.scrollHeight;
}

function jobSummaryText(j) {
  const s = j.summary;
  const part = (id, unit) => (s[id].total ? `${s[id].done}/${s[id].total} ${unit}` : "-");
  return { scrape: part("scrape", "products"), seo: part("seo", "products"), images: part("images", "images") };
}

function showJobs() {
  const rows = STATE.jobs.map((j) => {
    const t = jobSummaryText(j);
    const flags = [
      j.active ? `<span class="badge b-ready">Open</span>` : "",
      j.running.length ? `<span class="badge b-running">${j.running.length} running</span>` : "",
      ...["seo", "images"].filter((id) => ["limit", "stopped", "failed"].includes(j.summary[id].display) && j.summary[id].remaining)
        .map((id) => `<span class="badge b-limit">${id === "seo" ? "SEO" : "Images"}: ${j.summary[id].remaining} left</span>`),
    ].join(" ");
    return `<tr>
      <td><b>${esc(j.name)}</b><div class="fmeta">${fmtTime(j.created)}</div></td>
      <td>${t.scrape}</td><td>${t.seo}</td><td>${t.images}</td>
      <td>${flags}</td>
      <td class="right">${j.active ? "" : `<button class="btn sm primary" data-job="${esc(j.name)}">Open job</button>`}</td>
    </tr>`;
  }).join("");
  modal("All jobs", `
    <p class="empty">Every job keeps its own inputs, outputs, images and logs. Open any job to view its files or resume a stopped bot.</p>
    <table class="jobs"><thead><tr><th>Job</th><th>Scraped</th><th>SEO</th><th>Images</th><th>Status</th><th></th></tr></thead>
    <tbody>${rows}</tbody></table>`,
  [{ label: "Open jobs folder", cls: "ghost", close: false, onClick: () => openPath(STATE.root + "\\jobs", "folder") },
   { label: "Close", cls: "primary" }], true);
  $("#modalBody").onclick = (e) => {
    const n = e.target.closest("[data-job]");
    if (n) { closeModal(); switchJob(n.dataset.job); }
  };
}

function newJob() {
  const def = `Job ${new Date().toISOString().slice(0, 10)}`;
  modal("Start a new job", `
    <p>A new, empty job is created and opened. The current job <b>${esc(STATE.job)}</b> is kept exactly as it is.
    You can open it again at any time from <b>All jobs</b>, for example to resume SEO or image generation after a limit reset.</p>
    <label class="lbl">Job name</label>
    <input class="gsearch" id="jobName" value="${esc(def)}" maxlength="80">`,
  [{ label: "Cancel", cls: "ghost" },
   { label: "Create job", cls: "primary", onClick: async () => {
     try {
       const r = await post("/api/jobs", { name: $("#jobName").value });
       viewJob = r.job; resetCards(); toast(r.message, "ok"); refresh();
     } catch (e) { toast(e.message, "err"); }
   } }]);
  setTimeout(() => $("#jobName")?.select(), 50);
}

$("#jobSelect").onchange = (e) => switchJob(e.target.value);
function showMaster() {
  if (!STATE || !STATE.master) return;
  const files = STATE.master.files.map((f) => (
    f.missing
      ? `<li><div><div class="fname">${esc(f.name)}</div><div class="fmeta">${esc(f.label)} | Created when the first product is saved</div></div></li>`
      : fileRow(f, "out")
  )).join("");
  modal("Master files", `
    <p class="empty">Each job still keeps its own SEO file and its own scrape file. These three files collect every job.
    A product already stored under the same SKU is not copied again. The source link is the eBay link from the scrape file for that SKU.</p>
    <ul class="files" id="masterFiles">${files}</ul>`,
  [{ label: "Open master folder", cls: "ghost", close: false, onClick: () => openPath(STATE.master.dir, "folder") },
   { label: "Close", cls: "primary" }], true);
  bindFileActions($("#masterFiles"));
}

$("#jobsBtn").onclick = showJobs;
$("#masterBtn").onclick = showMaster;
$("#newJobBtn").onclick = newJob;
$("#openJob").onclick = () => STATE && openPath(STATE.job_dir, "folder");
$("#collectionRunBtn").onclick = () => {
  const b = STATE && STATE.bots.find((x) => x.id === "collections");
  if (!b) return;
  selectBot("collections");
  if (["running", "waiting"].includes(b.display)) confirmStop(b);
  else confirmRun(b);
};
$("#mappingRunBtn").onclick = () => {
  const b = STATE && STATE.bots.find((x) => x.id === "mapping");
  if (!b) return;
  selectBot("mapping");
  if (["running", "waiting"].includes(b.display)) confirmStop(b);
  else runBot("mapping", "run");
};

// ---------------------------------------------------------------- cards
function buildCard(b) {
  const el = document.createElement("article");
  el.className = "view";
  el.id = `view-${b.id}`;
  el.innerHTML = `
    <div class="view-head">
      <div class="title"><div class="num">${b.step}</div>
        <div><div class="eyebrow">${esc(b.eyebrow)}</div>
          <h2>${esc(b.name)} <span class="badge" data-r="badge"></span></h2><p>${esc(b.desc)}</p></div></div>
      <div class="head-actions">
        <span class="extra" data-r="extra"></span>
        <button class="btn stop lg" data-r="stop">Stop</button>
        <button class="btn primary lg" data-r="run">Run</button>
      </div>
    </div>
    <div class="ready-err" data-r="readyErr"></div>
    ${b.id === "scrape" ? `<section class="panel">
      <div class="panel-title"><h3>Source</h3></div>
      <div class="source-row">
        <label class="lbl"><input type="radio" name="pageScrapSource" value="ebay" checked> eBay</label>
        <label class="lbl"><input type="radio" name="pageScrapSource" value="amazon"> Amazon</label>
        <label class="lbl"><input type="radio" name="pageScrapSource" value="costway"> Costway</label>
      </div>
      <div class="note hidden" data-r="costwayNote">Uses the Costway file already uploaded below. SKUs in that file stay as they are. Image - 01 to Image - 10 are downloaded into each SKU folder, then output.xlsx is written for Split and SEO. Updated Price is the cost, Sale Price is the selling price, and RRP is the compare-at price.</div>
    </section>` : ""}
    ${b.id === "reviewwrite" ? `<section class="panel">
      <div class="panel-title"><h3>Custom instruction</h3><div class="acts"><button class="btn sm primary" data-r="instructionSave" type="button">Save</button></div></div>
      <textarea class="sku-links review-instruction" data-r="instruction" spellcheck="true" placeholder="Type the instruction to paste with every review command"></textarea>
      <div class="fixed-command">Pasted with this fixed command every time:
give me 600 reviews for
[product type]
range (3 - 5) divide equally</div>
    </section>` : ""}
    ${b.id === "seo" ? `<section class="panel">
      <div class="panel-title"><h3>Run mode</h3></div>
      <div class="source-row" data-r="seoMode">
        <label class="lbl"><input type="radio" name="seoMode" value="desktop"> Claude Desktop (the chat window)</label>
        <label class="lbl"><input type="radio" name="seoMode" value="local"> Local (Claude Code on this PC)</label>
      </div>
      <div class="note" data-r="seoModeNote"></div>
    </section>
    <section class="panel hidden" data-r="workersPanel">
      <div class="panel-title"><h3>Workers (Local mode)</h3><span class="workers-sum" data-r="workersSum"></span></div>
      <div class="workers-grid" data-r="workersGrid"></div>
      <div class="wrecent" data-r="workersRecent"></div>
    </section>
    <section class="panel">
      <div class="panel-title"><h3>Vendor</h3></div>
      <div class="source-row">
        <input type="text" data-r="vendor" value="${esc(b.vendor || "")}" placeholder="Pretty and Practical">
        <button class="btn sm primary" data-r="vendorSave">Save vendor</button>
      </div>
      <div class="note">If Claude leaves the Vendor column empty, the bot fills it with this name. A change is used from the next SEO run.</div>
    </section>` : ""}
    ${b.id === "collections" ? `<section class="panel">
      <div class="panel-title"><h3>Shopify link</h3></div>
      <div class="source-row">
        <input type="text" data-r="shopLink" value="${esc(b.shopify_link || "")}" placeholder="https://admin.shopify.com/store/.../collections">
        <button class="btn sm primary" data-r="shopLinkSave">Save link</button>
      </div>
      <div class="note">The bot opens only this store's collections pages and nothing else. Paste the collections page link of the store to use.</div>
    </section>` : ""}
    <section class="panel">
      <div class="panel-title"><h3>Progress</h3><span class="sub" data-r="times"></span></div>
      <div class="progress"><i data-r="bar"></i></div>
      <div class="stats">
        <div class="stat"><div class="v" data-r="done">0</div><div class="l">Completed</div></div>
        <div class="stat"><div class="v" data-r="left">0</div><div class="l">Remaining</div></div>
        <div class="stat"><div class="v" data-r="total">0</div><div class="l">Total ${esc(b.unit)}</div></div>
        <div class="stat"><div class="v" data-r="pct">0%</div><div class="l">Time left: <span data-r="eta">-</span></div></div>
      </div>
      <div class="counts hidden" data-r="counts"></div>
      <div class="dup-list hidden" data-r="dups"></div>
      <div class="counts hidden" data-r="types"></div>
      <div class="point hidden" data-r="point"></div>
      <div class="now" data-r="now"></div>
      <div class="limitbox hidden" data-r="limit"></div>
      <div class="msg hidden" data-r="msg"></div>
    </section>
    <div class="grid2${SHOP_BOTS.includes(b.id) ? " hidden" : ""}">
      <section class="panel">
        <div class="panel-title"><h3>Input</h3><div class="acts"><button class="btn sm ghost" data-r="openIn">Open input folder</button></div></div>
        <div class="drop" data-r="drop">
          <b>Drag a file here</b> or click to choose
          <small>${esc(b.input_hint)} | ${b.accept.join(", ")}${b.multi ? " | multiple files allowed" : ""}</small>
          <input type="file" hidden data-r="file" accept="${b.accept.join(",")}" ${b.multi ? "multiple" : ""}>
        </div>
        <div class="input-row" data-r="prevRow"></div>
        <ul class="files" data-r="inputs"></ul>
      </section>
      <section class="panel">
        <div class="panel-title"><h3>Output</h3><div class="acts"><button class="btn sm ghost" data-r="openOut">Open output folder</button></div></div>
        <ul class="files" data-r="outputs"></ul>
        <div class="imgstats" data-r="imgs"></div>
      </section>
    </div>
    <section class="panel">
      <div class="panel-title"><h3>Live log</h3><div class="acts"><button class="btn sm ghost" data-r="clearLog">Clear log</button></div></div>
      <pre class="log" data-r="log"></pre>
    </section>`;
  const r = {};
  el.querySelectorAll("[data-r]").forEach((n) => (r[n.dataset.r] = n));
  r.el = el;

  r.file.addEventListener("click", (e) => e.stopPropagation());
  r.drop.onclick = (e) => { if (e.target !== r.file) r.file.click(); };
  r.file.onchange = () => { upload(b.id, r.file.files); r.file.value = ""; };
  ["dragenter", "dragover"].forEach((ev) => r.drop.addEventListener(ev, (e) => { e.preventDefault(); r.drop.classList.add("over"); }));
  ["dragleave", "drop"].forEach((ev) => r.drop.addEventListener(ev, (e) => { e.preventDefault(); r.drop.classList.remove("over"); }));
  r.drop.addEventListener("drop", (e) => upload(b.id, e.dataTransfer.files));
  r.openIn.onclick = () => openPath(cur(b.id).input_dir, "folder");
  r.run.onclick = () => confirmRun(cur(b.id));
  if (b.id === "scrape" && r.costwayNote) {
    el.querySelectorAll("input[name=pageScrapSource]").forEach((input) => {
      input.addEventListener("change", () => {
        r.costwayNote.classList.toggle("hidden", input.value !== "costway" || !input.checked);
      });
    });
  }
  if (r.instruction) r.instruction.value = b.instruction || "";
  if (r.instructionSave) {
    r.instructionSave.onclick = async () => {
      try { toast((await post("/api/reviewwrite/instruction", { instruction: r.instruction.value })).message); }
      catch (er) { toast(er.message, "err"); }
    };
  }
  if (r.seoMode) {
    r.seoMode.querySelectorAll("input").forEach((input) => {
      input.onchange = async () => {
        try { toast((await post(botUrl("seo", "source"), { source: input.value })).message, "ok"); refresh(); }
        catch (er) { toast(er.message, "err"); refresh(); }
      };
    });
  }
  if (r.vendorSave) {
    r.vendorSave.onclick = async () => {
      try { toast((await post("/api/seo/vendor", { vendor: r.vendor.value })).message); }
      catch (er) { toast(er.message, "err"); }
    };
  }
  if (r.shopLinkSave) {
    r.shopLinkSave.onclick = async () => {
      try { toast((await post("/api/collections/link", { link: r.shopLink.value })).message); }
      catch (er) { toast(er.message, "err"); }
    };
  }
  r.stop.onclick = () => confirmStop(cur(b.id));

  if (b.previous) {
    const btn = document.createElement("button");
    btn.className = "btn sm ghost";
    btn.textContent = b.previous.label;
    btn.onclick = () => usePrevious(b.id);
    r.prevRow.appendChild(btn);
    r.prevBtn = btn;
  }
  [...b.actions.map((a) => ({ ...a, kind: "action" })), ...b.tools.map((t) => ({ ...t, kind: "tool" }))].forEach((a) => {
    const btn = document.createElement("button");
    btn.className = "btn ghost";
    btn.textContent = a.label;
    btn.onclick = () => (a.kind === "action" ? confirmRun(cur(b.id), a) : runTool(b.id, a.id, a.confirm));
    if (a.kind === "action") btn.dataset.needsIdle = "1";
    r.extra.appendChild(btn);
  });

  r.openOut.onclick = () => openPath(cur(b.id).output_dir, "folder");
  r.clearLog.onclick = async () => {
    try { await post(botUrl(b.id, "clear-log")); r.sigLog = null; refresh(); } catch (er) { toast(er.message, "err"); }
  };

  ui[b.id] = r;
  return el;
}

const cur = (id) => STATE.bots.find((b) => b.id === id);

function fileRow(f, kind) {
  const meta = [f.label, f.rows != null ? `${f.rows} rows` : "", fmtSize(f.size), fmtTime(f.mtime)].filter(Boolean).join(" | ");
  const p = esc(f.path);
  return `<li><div><div class="fname">${esc(f.name)}</div><div class="fmeta">${esc(meta)}</div></div>
    <div class="fact">
      <button class="btn sm ghost" data-act="file" data-p="${p}">Open</button>
      <button class="btn sm ghost" data-act="select" data-p="${p}">Show in folder</button>
      ${kind === "out" ? `<button class="btn sm primary" data-act="dl" data-p="${p}">Download</button>` : ""}
    </div></li>`;
}

function bindFileActions(container) {
  container.onclick = (e) => {
    const t = e.target.closest("[data-act]");
    if (!t) return;
    const p = t.dataset.p;
    if (t.dataset.act === "dl") download(p);
    else if (t.dataset.act === "zip") downloadZip(p);
    else if (t.dataset.act === "gallery") gallery(p);
    else openPath(p, t.dataset.act);
  };
}

function logHtml(lines) {
  return lines.map((l) => {
    const cls = /^=====/.test(l) ? "h"
      : /^LIMIT:|usage limit|limit reached/i.test(l) ? "w"
      : /error|traceback|stopped:|crash|failed|not found|exception/i.test(l) ? "e"
      : /\bdone\b|saved|finished|\bok\b/i.test(l) ? "g" : "";
    return cls ? `<span class="${cls}">${esc(l)}</span>` : esc(l);
  }).join("\n");
}

function renderCard(b) {
  const r = ui[b.id];
  const st = b.display;
  const active = isActive(b);
  r.el.className = `view s-${st}${b.id === selected ? "" : " hidden"}`;
  r.badge.className = `badge b-${st}`;
  r.badge.textContent = statusLabel(b);

  // input
  const sigIn = JSON.stringify(b.inputs);
  if (sigIn !== r.sigIn) {
    r.sigIn = sigIn;
    r.inputs.innerHTML = b.inputs.length ? b.inputs.map((f) => fileRow(f, "in")).join("")
      : `<li class="empty plain">No input file yet.</li>`;
    bindFileActions(r.inputs);
  }
  r.drop.classList.toggle("locked", active);
  if (r.prevBtn) r.prevBtn.disabled = active;

  // progress
  const p = b.progress;
  const total = p.total || 0, done = total ? Math.min(p.done || 0, total) : (p.done || 0);
  const pct = total ? Math.floor((done / total) * 100) : (b.status === "done" ? 100 : 0);
  r.bar.style.width = `${pct}%`;
  r.done.textContent = done;
  r.left.textContent = Math.max(total - done, 0);
  r.total.textContent = total;
  r.pct.textContent = `${pct}%`;
  let eta = null;
  if (b.display === "running" && p.first_ts && done > p.start_done) {
    eta = (total - done) / ((done - p.start_done) / (now() - p.first_ts));
  }
  r.eta.textContent = b.display === "running" ? fmtDur(eta) : "-";
  const end = b.ended || (active ? now() : null);
  r.times.textContent = b.started ? `Started ${fmtTime(b.started)} | Duration ${fmtDur(end - b.started)}` : "";
  r.now.innerHTML = b.display === "running" && p.item ? `Currently working on: <b>${esc(p.item)}</b>` : "";
  const showPoint = (p.last || p.next) && !(b.status === "done" && !p.next);
  r.point.classList.toggle("hidden", !showPoint);
  r.point.innerHTML = showPoint
    ? `<span>Last complete: <b>${esc(p.last || "none yet")}</b></span>`
      + (p.next ? `<span>${active ? "Next" : "Continues from"}: <b>${esc(p.next)}</b></span>` : "")
    : "";
  const counts = p.counts ? Object.entries(p.counts) : [];
  r.counts.classList.toggle("hidden", !counts.length);
  r.counts.innerHTML = counts.map(([k, v]) => `<span class="chip c-${esc(k.toLowerCase())}"><b>${v}</b> ${esc(k)}</span>`).join("")
    + (counts.length && b.id !== "collections" ? `<span class="chip"><b>${Math.max(total - done, 0)}</b> Remaining</span>` : "");
  const dups = b.duplicates || [];
  r.dups.classList.toggle("hidden", !dups.length);
  r.dups.innerHTML = dups.length ? `<div class="dup-title">Same product, counted once. Check these SKUs manually:</div>`
    + dups.map((d) => `<div class="dup-row"><b>${esc(d.sku)}</b> is the same product as <b>${esc(d.same_as || "the first SKU")}</b></div>`).join("") : "";
  const menu = b.id === "collections" ? b.menu_pending : null;
  r.types.classList.toggle("hidden", b.types_count === undefined && !menu);
  r.types.innerHTML = menu
    ? `<span class="chip c-pending"><b>${menu.product_types || 0}</b> New product types Pending</span>`
      + `<span class="chip c-active"><b>${menu.product_types_done || 0}</b> New product types Done</span>`
      + `<span class="chip c-pending"><b>${menu.collections || 0}</b> New collections Pending</span>`
      + `<span class="chip c-active"><b>${menu.collections_done || 0}</b> New collections Done</span>`
    : b.types_count === undefined ? ""
    : `<span class="chip"><b>${b.types_count}</b> Product ${b.types_count === 1 ? "type" : "types"} in the collection sheet (all jobs)</span>`;

  // usage limit / no internet
  if (b.wait && b.wait.state === "offline") {
    r.limit.innerHTML = `<b>No internet connection.</b> ${esc(b.wait.message || "")}
      <br>${plural(b.remaining, b.unit)} left. Nothing needs to be done: the bot continues by itself when the connection is back.`;
    r.limit.classList.remove("hidden");
  } else if (b.wait) {
    const until = b.wait.until;
    const countdown = until ? `Resets in <b>${fmtDur(until - now())}</b> (at ${fmtTime(until)}).` : "";
    r.limit.innerHTML = `<b>Usage limit reached.</b> ${esc(b.wait.message || "")} ${countdown}
      <br>${plural(b.remaining, b.unit)} left. You can leave it waiting, or stop it now and click Resume after the reset.`;
    r.limit.classList.remove("hidden");
  } else {
    r.limit.classList.add("hidden");
  }

  const showMsg = b.message && !["idle", "running"].includes(b.status);
  const msgKind = b.status === "failed" ? "err" : b.status === "done" ? "ok" : ["limit", "stopped"].includes(b.status) ? "warn" : "";
  r.msg.className = `msg ${msgKind} ${showMsg ? "" : "hidden"}`;
  r.msg.textContent = b.message;

  // controls
  const resume = canResume(b);
  r.run.textContent = resume ? `Resume (${plural(b.remaining, b.unit)} left)` : "Run";
  if (r.seoMode) {
    const mode = b.source || "desktop";
    r.seoMode.querySelectorAll("input").forEach((input) => {
      input.checked = input.value === mode;
      input.disabled = active;
    });
    r.seoModeNote.textContent = mode === "local"
      ? "Run and Resume use Claude Code on this PC. It reads each product row, looks at the images itself and writes the content. No window is used, so you can keep working. Same CSV, image names and Bunny upload as Claude Desktop. Claude Code must be signed in once (run claude in PowerShell, type /login)."
      : "Run and Resume use the Claude Desktop chat window. Claude Desktop must be open and signed in, and the bot types into its window.";
    SEO_LOCAL = mode === "local";
    r.workersPanel.classList.toggle("hidden", !(SEO_LOCAL && (active || b.workers)));
    if (b.workers && !WORKERS_POLL_DATA) paintWorkers(r, { running: active, data: b.workers });
  }
  r.run.disabled = active || !!b.ready_error;
  r.stop.disabled = !["running", "waiting"].includes(b.display);
  r.extra.querySelectorAll("[data-needs-idle]").forEach((x) => (x.disabled = active || !!b.ready_error));
  r.readyErr.textContent = !active && b.ready_error ? b.ready_error : "";

  // outputs
  const sigOut = JSON.stringify([b.outputs, b.images]);
  if (sigOut !== r.sigOut) {
    r.sigOut = sigOut;
    r.outputs.innerHTML = b.outputs.map((f) => fileRow(f, "out")).join("")
      || (b.images.length ? "" : `<li class="empty plain">No output files yet.</li>`);
    r.imgs.innerHTML = b.images.map((i) => `
      <div class="imgbox"><div class="t">${esc(i.label)}</div>
        <div class="m">${i.count} images in ${i.folders} SKU folders</div>
        <div class="a">
          <button class="btn sm ghost" data-act="gallery" data-p="${i.key}" ${i.count ? "" : "disabled"}>View gallery</button>
          <button class="btn sm ghost" data-act="folder" data-p="${esc(i.path)}">Open folder</button>
          <button class="btn sm ghost" data-act="zip" data-p="${esc(i.path)}" ${i.count ? "" : "disabled"}>Download ZIP</button>
        </div></div>`).join("");
    bindFileActions(r.outputs);
    bindFileActions(r.imgs);
  }

  // log
  const sigLog = b.log.length + "|" + (b.log[b.log.length - 1] || "");
  if (sigLog !== r.sigLog) {
    r.sigLog = sigLog;
    const atBottom = r.log.scrollHeight - r.log.scrollTop - r.log.clientHeight < 40;
    r.log.innerHTML = b.log.length ? logHtml(b.log) : `<span class="empty">No log output yet.</span>`;
    if (atBottom) r.log.scrollTop = r.log.scrollHeight;
  }
}

function asinFromLink(text) {
  const raw = String(text || "").trim();
  const found = raw.match(/(?:\/(?:dp|gp\/product|gp\/aw\/d|product)\/|(?:[?&]asin=))([A-Z0-9]{10})(?=[/?#&]|$)/i)
    || raw.match(/^([A-Z0-9]{10})$/i)
    || raw.match(/\/(B[A-Z0-9]{9})(?=[/?#]|$)/i);
  return found ? found[1].toUpperCase() : "";
}

function productCode(text) {
  const raw = String(text || "").trim();
  const ebayUrl = /ebay\./i.test(raw) || /\/itm\//i.test(raw);
  const amazonUrl = /amazon\.|amzn\./i.test(raw) || /\/dp\/|\/gp\//i.test(raw);
  const ebay = raw.match(/\/itm\/(?:[^/?#]+\/)?(\d{10,14})(?=[/?#&]|$)/i);
  if (ebayUrl && !amazonUrl) return ebay ? { code: ebay[1], source: "eBay" } : null;
  if (/^\d{10,14}$/.test(raw)) return { code: raw, source: "eBay" };
  const asin = asinFromLink(raw);
  if (asin && !ebayUrl) return { code: asin, source: "Amazon" };
  if (ebay) return { code: ebay[1], source: "eBay" };
  return asin ? { code: asin, source: "Amazon" } : null;
}

function skuFromCode(code, prefix) {
  const clean = (prefix || "").trim() || "PNP";
  const half = Math.floor(code.length / 2);
  return `${clean}-${code.slice(half)}${code.slice(0, half)}-New`;
}

function paintSkuPreview() {
  const prefix = $("#skuPrefix").value;
  const amazon = "B0CTWHSSM8";
  const ebay = "176289062048";
  $("#skuSample").innerHTML = `Amazon ${amazon} becomes <b>${esc(skuFromCode(amazon, prefix))}</b>. eBay ${ebay} becomes <b>${esc(skuFromCode(ebay, prefix))}</b>.`;
  const first = $("#skuLinks").value.split(/\n/).map((line) => line.trim()).find(Boolean) || "";
  const found = productCode(first);
  if (!first) { $("#skuLive").innerHTML = ""; return; }
  if (!found) { $("#skuLive").textContent = "The first line has no Amazon ASIN or eBay item id."; return; }
  const half = Math.floor(found.code.length / 2);
  const tailName = found.code.length === 10 ? "last 5" : "second half";
  const headName = found.code.length === 10 ? "first 5" : "first half";
  $("#skuLive").innerHTML = `First link: ${esc(found.source)} <b>${esc(found.code)}</b> → ${tailName} <b>${esc(found.code.slice(half))}</b> + ${headName} <b>${esc(found.code.slice(0, half))}</b> → <b>${esc(skuFromCode(found.code, prefix))}</b>`;
}

function renderSku() {
  const info = STATE.sku || { prefix: "PNP", links: "", rows: [], skipped: [], output: null, count: 0 };
  if (skuLoadedFor !== STATE.job) {
    skuLoadedFor = STATE.job;
    if (document.activeElement !== $("#skuPrefix")) $("#skuPrefix").value = info.prefix || "PNP";
    if (document.activeElement !== $("#skuLinks")) $("#skuLinks").value = info.links || "";
  }
  paintSkuPreview();
  const out = $("#skuOutput");
  if (!info.output) {
    out.innerHTML = `<li class="empty plain">No file yet. Paste the links, then click Create SKUs.</li>`;
  } else {
    out.innerHTML = fileRow(info.output, "out");
    bindFileActions(out);
  }
  const rows = info.rows || [];
  const skipped = info.skipped || [];
  const made = rows.map((row) => `<div class="dup-row"><b>${esc(row.sku)}</b> from ${esc(row.source || "Amazon")} ${esc(row.id || row.asin)}</div>`).join("");
  const missed = skipped.map((row) => `<div class="dup-row">${esc(row.reason)}: ${esc(row.link)}</div>`).join("");
  const more = info.count > rows.length ? `<p class="empty">Showing the first ${rows.length} of ${info.count}. The Excel file has every SKU.</p>` : "";
  $("#skuResult").innerHTML = (made || missed)
    ? `${made ? `<div class="dup-title">${info.count} SKUs</div>${made}` : ""}${more}${missed ? `<div class="dup-title">Skipped</div>${missed}` : ""}`
    : "";
}

async function uploadSkuFile(fileList) {
  const file = [...fileList][0];
  if (!file) return;
  const fd = new FormData();
  fd.append("file", file);
  try {
    const r = await api(`/api/jobs/${encodeURIComponent(STATE.job)}/sku/upload`, { method: "POST", body: fd });
    $("#skuLinks").value = r.links;
    if (STATE.sku) STATE.sku.links = r.links;
    paintSkuPreview();
    toast(r.message, "ok");
  } catch (e) { toast(e.message, "err"); }
}

async function createSkus() {
  const prefix = $("#skuPrefix").value.trim() || "PNP";
  $("#skuPrefix").value = prefix;
  try {
    const r = await post(`/api/jobs/${encodeURIComponent(STATE.job)}/sku/create`, {
      links: $("#skuLinks").value,
      prefix,
    });
    toast(r.message, "ok");
    refresh();
  } catch (e) { toast(e.message, "err"); }
}

async function useSkuInScrape() {
  try {
    const r = await post(`/api/jobs/${encodeURIComponent(STATE.job)}/sku/use-scrape`);
    toast(r.message, "ok");
    selectBot("scrape");
    refresh();
  } catch (e) { toast(e.message, "err"); }
}

function skuNavItem() {
  const info = STATE.sku || {};
  const count = info.count || 0;
  return `<button class="nitem${selected === "sku" ? " on" : ""}" data-go="sku" title="SKU Allocation">
      <div class="nrow"><span class="nnum">0</span><span class="nname">SKU Allocation</span><span class="ndot"></span></div>
      <div class="nmeta"><span>${count ? `${count} SKU${count === 1 ? "" : "s"}` : "Paste product links"}</span><span>${count ? "Ready" : ""}</span></div>
      <div class="nbar"><i style="width:${count ? 100 : 0}%"></i></div>
    </button>`;
}

function reviewsNavItem() {
  const info = STATE.reviews_pending;
  const ready = info && info.selected;
  const count = ready ? info.count : null;
  const meta = !ready ? "Choose a product file"
    : count ? `${count} type${count === 1 ? "" : "s"} pending` : "Folders ready";
  return `<button class="nitem${selected === "reviews" ? " on" : ""}" data-go="reviews" title="Reviews Allocation">
      <div class="nrow"><span class="nnum">4+</span><span class="nname">Reviews Allocation</span><span class="ndot"></span></div>
      <div class="nmeta"><span>${esc(meta)}</span><span>${ready && !count ? "Ready" : ""}</span></div>
      <div class="nbar"><i style="width:${ready && !count ? 100 : 0}%"></i></div>
    </button>`;
}

function botNavItem(b) {
  const st = b.display;
  const t = b.progress.total, d = t ? Math.min(b.progress.done, t) : b.progress.done;
  const pct = t ? Math.floor((d / t) * 100) : (b.status === "done" ? 100 : 0);
  const c = b.progress.counts || {};
  const meta = b.id === "reviewwrite"
    ? (t ? `${d} / ${t} types` : "Types with no reviews folder")
    : b.id === "collections" ? `${c.Pending || 0} pending | ${c.Active || 0} active`
    : t ? `${d} / ${t} ${b.unit}${b.remaining && !isActive(b) && b.resumable ? ` (${b.remaining} left)` : ""}`
      : (b.inputs.length ? `${b.inputs.length} input file${b.inputs.length > 1 ? "s" : ""}` : "No input");
  return `<button class="nitem s-${st}${b.id === selected ? " on" : ""}" data-go="${b.id}" title="${esc(b.name)}">
      <div class="nrow"><span class="nnum">${b.step}</span><span class="nname">${esc(b.name)}</span><span class="ndot"></span></div>
      <div class="nmeta"><span>${esc(meta)}</span><span>${esc(statusLabel(b))}</span></div>
      <div class="nbar"><i style="width:${pct}%"></i></div>
    </button>`;
}

function renderNav() {
  const nav = $("#nav");
  const html = skuNavItem() + STATE.bots.map((b) => {
    if (b.id === "reviewwrite" || SHOP_BOTS.includes(b.id)) return "";
    const item = botNavItem(b);
    if (b.id === "inventory") {
      const write = STATE.bots.find((x) => x.id === "reviewwrite");
      return item + (write ? botNavItem(write) : "") + reviewsNavItem();
    }
    return item;
  }).join("");
  const shopHtml = STATE.bots.filter((b) => SHOP_BOTS.includes(b.id)).map(botNavItem).join("") + stockNavItem();
  [[nav, html], [$("#shopNav"), shopHtml]].forEach(([box, markup]) => {
    if (box.dataset.html !== markup) {
      box.dataset.html = markup;
      box.innerHTML = markup;
    }
    box.onclick = (e) => {
      const n = e.target.closest("[data-go]");
      if (n) selectBot(n.dataset.go);
    };
  });
}

const SHOP_BOTS = ["collections", "mapping"];

// ---------------------------------------------------------------- inventory update (stock file)
let STOCK = null;
let stockVendor = "costway";

function stockNavItem() {
  const result = STOCK && STOCK.result;
  const meta = result ? `${result.count} products in the last file` : "SKU and QTY file";
  return `<button class="nitem${selected === "stock" ? " on" : ""}" data-go="stock" title="Inventory Update">
      <div class="nrow"><span class="nnum">S</span><span class="nname">Inventory Update</span><span class="ndot"></span></div>
      <div class="nmeta"><span>${esc(meta)}</span><span>${result ? "Ready" : ""}</span></div>
      <div class="nbar"><i style="width:${result ? 100 : 0}%"></i></div>
    </button>`;
}

let stockLoading = false;
let stockFailed = false;
async function loadStock(retry = true) {
  if (stockLoading || (!retry && stockFailed)) return;
  stockLoading = true;
  try {
    const info = await api("/api/stock");
    const first = !STOCK;
    STOCK = info;
    stockFailed = false;
    if (first) stockVendor = info.vendor || "costway";
    renderStock(first);
    if (STATE) renderNav();
  } catch (e) {
    if (!stockFailed) toast(`Inventory Update could not load: ${e.message}. Restart the dashboard.`, "err");
    stockFailed = true;
  }
  finally { stockLoading = false; }
}

function stockRuleRow(rule) {
  const num = (v) => (v == null ? "" : esc(v));
  return `<tr>
    <td><input class="gsearch" type="number" min="0" step="1" data-k="start" value="${num(rule.start)}"></td>
    <td><input class="gsearch" type="number" min="0" step="1" data-k="end" value="${num(rule.end)}" placeholder="No limit"></td>
    <td><select class="gsearch" data-k="mode">
      <option value="set"${rule.mode !== "divide" ? " selected" : ""}>Set to</option>
      <option value="divide"${rule.mode === "divide" ? " selected" : ""}>Divide QTY by</option>
    </select></td>
    <td><input class="gsearch" type="number" min="0" step="1" data-k="value" value="${num(rule.value)}"></td>
    <td class="right"><button class="btn sm ghost" type="button" data-del>Remove</button></td>
  </tr>`;
}

function paintStockRules(rules) {
  $("#stockRules").innerHTML = rules.map(stockRuleRow).join("");
}

function readStockRules() {
  return [...$("#stockRules").querySelectorAll("tr")].map((tr) => {
    const get = (k) => tr.querySelector(`[data-k="${k}"]`).value.trim();
    return { start: get("start"), end: get("end"), mode: get("mode"), value: get("value") };
  });
}

function renderStockVendors() {
  $("#stockVendors").innerHTML = STOCK.vendors.map((v) => `<label>
      <input type="radio" name="stockVendor" value="${esc(v.id)}"${v.id === stockVendor ? " checked" : ""}> ${esc(v.name)}
    </label>`).join("");
  const vendor = STOCK.vendors.find((v) => v.id === stockVendor);
  $("#stockVendorNote").textContent = vendor && !vendor.ready
    ? `${vendor.name} logic has not been added yet. Its ranges can be saved, but Submit will not make a file.` : "";
  $("#stockSubmit").disabled = !(vendor && vendor.ready);
  $("#stockZeroRow").classList.toggle("hidden", stockVendor !== "costway");
}

function renderStock(withRules) {
  if (!STOCK) return;
  renderStockVendors();
  if (withRules) {
    paintStockRules(STOCK.rules[stockVendor] || []);
    $("#stockZero").checked = STOCK.zero_missing !== false;
  }
  const up = STOCK.upload;
  $("#stockInput").innerHTML = up
    ? `<li><div><div class="fname">${esc(up.name)}</div><div class="fmeta">${up.count} SKUs${up.skipped ? ` | ${up.skipped} rows skipped` : ""}</div></div>
        <div class="fact"><button class="btn sm ghost" type="button" data-act="file" data-p="${esc(up.path)}">Open</button></div></li>`
    : `<li class="empty plain">No file yet.</li>`;
  bindFileActions($("#stockInput"));
  $("#stockOutput").innerHTML = STOCK.output ? fileRow(STOCK.output, "out") : `<li class="empty plain">No file yet. Upload the SKU and QTY file, then click Submit.</li>`;
  bindFileActions($("#stockOutput"));
  const r = STOCK.result;
  if (!r) { $("#stockResult").innerHTML = ""; return; }
  const rows = r.rows.map((x) => `<tr><td><b>${esc(x.sku)}</b><div class="fmeta">${esc(x.handle)}</div></td><td>${x.qty}</td><td>${x.value}</td></tr>`).join("");
  const more = r.count > r.rows.length ? `<p class="empty">Showing the first ${r.rows.length} of ${r.count}. The file has every product.</p>` : "";
  const missing = r.missing.length
    ? `<div class="dup-title">${r.missing_count} SKUs not in products_master.csv (left out)</div>${r.missing.map((s) => `<div class="dup-row">${esc(s)}</div>`).join("")}` : "";
  const noRule = r.no_rule.length
    ? `<div class="dup-title">QTY outside every range (left out)</div>${r.no_rule.map((x) => `<div class="dup-row"><b>${esc(x.sku)}</b> QTY ${x.qty}</div>`).join("")}` : "";
  const skipped = r.skipped.length
    ? `<div class="dup-title">Skipped rows in the upload</div>${r.skipped.map((x) => `<div class="dup-row"><b>${esc(x.sku)}</b> ${esc(x.reason)}</div>`).join("")}` : "";
  const zeroedList = r.zeroed || [];
  const zeroed = zeroedList.length
    ? `<div class="dup-title">${r.zeroed_count} Costway SKUs from the master were not in the file, set to 0</div>${zeroedList.map((x) => `<div class="dup-row"><b>${esc(x.sku)}</b> <span class="fmeta">${esc(x.handle)}</span></div>`).join("")}${r.zeroed_count > zeroedList.length ? `<p class="empty">Showing the first ${zeroedList.length}. The file has all of them.</p>` : ""}` : "";
  $("#stockResult").innerHTML = `${zeroed}${missing}${noRule}${skipped}
    <table class="jobs"><thead><tr><th>SKU</th><th>QTY</th><th>On hand (new)</th></tr></thead><tbody>${rows}</tbody></table>${more}`;
}

async function uploadStockFile(fileList) {
  if (!fileList || !fileList.length) return;
  const fd = new FormData();
  fd.append("file", fileList[0]);
  try {
    const r = await api("/api/stock/upload", { method: "POST", body: fd });
    STOCK = r.info;
    renderStock(false);
    toast(r.message, "ok");
  } catch (e) { toast(e.message, "err"); }
}

async function saveStock(path) {
  try {
    const r = await post(path, { vendor: stockVendor, rules: readStockRules(), zero_missing: $("#stockZero").checked });
    STOCK = r.info;
    renderStock(true);
    renderNav();
    toast(r.message, "ok");
  } catch (e) { toast(e.message, "err"); }
}

function renderJobs() {
  const sel = $("#jobSelect");
  const sig = JSON.stringify(STATE.jobs.map((j) => [j.name, j.running.length])) + STATE.job;
  if (sel.dataset.sig !== sig) {
    sel.dataset.sig = sig;
    sel.innerHTML = STATE.jobs.map((j) =>
      `<option value="${esc(j.name)}" ${j.name === STATE.job ? "selected" : ""}>${esc(j.name)}${j.running.length ? ` (${j.running.length} running)` : ""}</option>`).join("");
  }
  // bots still running or waiting in other jobs
  const elsewhere = STATE.jobs.filter((j) => !j.active && j.running.length);
  const banner = $("#elsewhere");
  banner.innerHTML = elsewhere.map((j) =>
    `Running in job <b>${esc(j.name)}</b>: ${j.running.map((id) => esc(STATE.bots.find((b) => b.id === id)?.name || id)).join(", ")}
     <button class="btn sm ghost" data-job="${esc(j.name)}">Open job</button>`).join("<br>");
  banner.classList.toggle("hidden", !elsewhere.length);
  banner.onclick = (e) => { const n = e.target.closest("[data-job]"); if (n) switchJob(n.dataset.job); };
}

function reviewSetup() {
  const chosen = document.querySelector("input[name=countOption]:checked");
  const parts = (chosen ? chosen.value : "20-50").split("-").map(Number);
  return {
    count_start: parts[0],
    count_end: parts[1],
    rating_start: Number($("#avgFrom").value),
    rating_end: Number($("#avgTo").value),
  };
}

function renderReviewOptions() {
  const setup = reviewSetup();
  const hint = $("#reviewMixHint");
  const from = Math.round(setup.rating_start * 10);
  const to = Math.round(setup.rating_end * 10);
  const ok = from >= 40 && to <= 50 && from <= to && setup.count_start < 90 && setup.count_end < 90;
  hint.textContent = ok
    ? `Averages from ${(from / 10).toFixed(1)} to ${(to / 10).toFixed(1)}. Reviews ${setup.count_start}–${setup.count_end}.`
    : "Average must be from 4.0 to 5.0, and the start cannot be above the end.";
  hint.classList.toggle("mix-bad", !ok);
  return ok;
}

function renderPending(info) {
  const box = $("#reviewPending");
  const count = info ? info.count : 0;
  $("#reviewPendingCount").textContent = info ? count : "–";
  box.classList.toggle("has-pending", !!info && count > 0);
  box.classList.toggle("clear", !!info && count === 0);
  $("#reviewPendingSub").textContent = !info ? "Scanning types"
    : count === 0 ? "Every type has a folder" : `${count} type${count === 1 ? "" : "s"} need a folder`;
  const summary = $("#pendingSummary");
  if (!summary) return;
  if (!info) {
    summary.textContent = "Scanning the product types.";
    return;
  }
  if (!info.selected) {
    $("#reviewPendingCount").textContent = "–";
    box.classList.remove("has-pending", "clear");
    $("#reviewPendingSub").textContent = "Choose a product file";
    summary.textContent = "Select the product file above. Pending types are counted from its Type column.";
    return;
  }
  if (info.error) {
    summary.textContent = info.error;
    return;
  }
  if (!count) {
    summary.innerHTML = `0 types are pending. ${info.products} product${info.products === 1 ? "" : "s"} in the input sheet already match a folder in collections reviews.`;
    return;
  }
  summary.innerHTML = `<table class="jobs"><thead><tr><th>Type</th><th>Products</th><th>Handles</th></tr></thead><tbody>
    ${info.types.map((t) => `<tr><td>${esc(t.type)}</td><td>${t.products}</td><td>${esc(t.handles)}</td></tr>`).join("")}
    </tbody></table>`;
}

function renderReviewInput(info) {
  const list = $("#reviewInputFile");
  if (!list) return;
  if (!info || !info.input) {
    list.innerHTML = "";
    return;
  }
  list.innerHTML = `<li><div><div class="fname">${esc(info.input_name)}</div><div class="fmeta">${info.products} product${info.products === 1 ? "" : "s"}</div></div>
    <div class="fact"><button class="btn sm ghost" type="button" data-act="file" data-p="${esc(info.input)}">Open</button></div></li>`;
  bindFileActions(list);
}

async function uploadReviewInput(fileList) {
  if (!fileList || !fileList.length) return;
  const fd = new FormData();
  fd.append("file", fileList[0]);
  try {
    const r = await api(`/api/reviews/input?job=${encodeURIComponent(STATE.job)}`, { method: "POST", body: fd });
    toast(r.message, "ok");
    refresh();
  } catch (e) { toast(e.message, "err"); }
}

function openReviewStart() {
  if (!STATE || !STATE.reviews_pending || !STATE.reviews_pending.selected) {
    toast("Choose a product file first.", "err");
    return;
  }
  if (!renderReviewOptions()) {
    toast($("#reviewMixHint").textContent, "err");
    return;
  }
  const setup = reviewSetup();
  $("#reviewStartBtn").disabled = true;
  post(`/api/reviews/preview?job=${encodeURIComponent(STATE.job)}`, setup).then((data) => {
    const ready = data.products.filter((p) => p.reviews > 0);
    if (!ready.length) {
      toast("No product could be given reviews from its folder.", "err");
      return;
    }
    const rows = data.products.map((p) => `<tr>
      <td><b>${esc(p.handle)}</b><div class="fmeta">${esc(p.sku)} · ${esc(p.title)}</div></td>
      <td class="${p.pending ? "pending-type" : ""}">${esc(p.type)}${p.pending ? "<div class=\"fmeta\">Folder missing</div>" : `<div class="fmeta">${esc(p.folder)}</div>`}</td>
      <td>${p.reviews || "—"}${p.reduced ? "<div class=\"fmeta\">Lowered to fit the folder</div>" : ""}</td>
      <td>${p.reviews ? Number(p.rating).toFixed(1) : "—"}</td>
    </tr>`).join("");
    modal("Review plan", `
      <p class="empty">Averages ${setup.rating_start.toFixed(1)}–${setup.rating_end.toFixed(1)}. Reviews ${setup.count_start}–${setup.count_end}. Each row is that product's own count and average.</p>
      <table class="jobs plan-table"><thead><tr><th>Handle</th><th>Type</th><th>Reviews</th><th>Average rating</th></tr></thead>
      <tbody>${rows}</tbody></table>`,
    [
      { label: "Cancel", cls: "ghost" },
      { label: "Save output", cls: "primary", close: false, onClick: () => saveReviewPlan(ready, setup) },
    ], true);
  }).catch((e) => toast(e.message, "err"))
    .finally(() => {
      if (!$("#reviewPage").classList.contains("s-running")) $("#reviewStartBtn").disabled = false;
    });
}

async function saveReviewPlan(products, setup) {
  const items = products.map((p) => ({
    handle: p.handle, sku: p.sku, type: p.type, title: p.title,
    reviews: p.reviews, rating: p.rating, match_mix: false,
  }));
  try {
    const started = await post(`/api/reviews/plan?job=${encodeURIComponent(STATE.job)}`, { ...setup, exact_average: true, products: items });
    reviewSawRunning = true;
    closeModal();
    paintReviewProgress({ status: "running", done: 0, total: started.total || items.length, item: "", started: Date.now() / 1000, ended: 0, message: "" });
    watchReviewRun();
  } catch (e) {
    toast(e.message, "err");
  }
}

let reviewPoll = null;
let reviewSawRunning = false;

function paintReviewProgress(p) {
  const box = $("#reviewProgress");
  if (!box || !p) return;
  const running = p.status === "running";
  box.classList.toggle("hidden", !p.status || p.status === "idle");
  const total = p.total || 0;
  const done = total ? Math.min(p.done || 0, total) : (p.done || 0);
  const pct = total ? Math.floor((done / total) * 100) : (p.status === "done" ? 100 : 0);
  $("#reviewBar").style.width = `${pct}%`;
  $("#reviewDone").textContent = done;
  $("#reviewLeft").textContent = Math.max(total - done, 0);
  $("#reviewTotal").textContent = total;
  $("#reviewPct").textContent = `${pct}%`;
  let eta = null;
  if (running && p.started && done > 0) eta = (total - done) / (done / (now() - p.started));
  $("#reviewEta").textContent = running ? fmtDur(eta) : "-";
  const end = p.ended || (running ? now() : 0);
  $("#reviewTimes").textContent = p.started ? `Started ${fmtTime(p.started)} | Duration ${fmtDur(end - p.started)}` : "";
  $("#reviewNow").innerHTML = running && p.item ? `Currently working on: <b>${esc(p.item)}</b>` : "";
  $("#reviewPage").classList.toggle("s-running", running);
  if ($("#reviewStartBtn")) $("#reviewStartBtn").disabled = running;
  if (running) reviewSawRunning = true;
  if (p.status === "done" && reviewSawRunning) {
    reviewSawRunning = false;
    refresh();
    const note = p.message && p.message.includes("Skipped") ? `<p class="empty">${esc(p.message)}</p>` : "";
    modal("Reviews allocated successfully", `<p>The reviews are in the output file.</p>${note}`, [
      { label: "Close", cls: "ghost" },
      { label: "Open file", cls: "primary", onClick: () => openPath(p.path, "file") },
    ]);
  }
  if (p.status === "failed" && reviewSawRunning) {
    reviewSawRunning = false;
    toast(p.message || "Reviews could not be allocated.", "err");
  }
}

function watchReviewRun() {
  if (reviewPoll) return;
  reviewPoll = setInterval(async () => {
    try {
      const p = await api(`/api/reviews/progress?job=${encodeURIComponent(STATE.job)}`);
      paintReviewProgress(p);
      if (p.status !== "running") {
        clearInterval(reviewPoll);
        reviewPoll = null;
      }
    } catch (e) { /* the next poll retries */ }
  }, 400);
}

function renderReviewOutput(info) {
  const list = $("#reviewOutputFile");
  if (!list) return;
  if (!info || !info.exists) {
    list.innerHTML = `<li class="empty plain">No output file yet. Use Start, then Save output.</li>`;
    return;
  }
  list.innerHTML = `<li><div><div class="fname">${esc(info.name)}</div><div class="fmeta">${info.rows} review${info.rows === 1 ? "" : "s"}</div></div>
    <div class="fact"><button class="btn sm ghost" type="button" data-act="file" data-p="${esc(info.path)}">Open</button></div></li>`;
  bindFileActions(list);
}

function openReviewOutput() {
  const info = STATE && STATE.reviews_output;
  if (!info || !info.exists) {
    toast("No output file yet. Use Start, then Save output.", "err");
    return;
  }
  openPath(info.path, "file");
}

function renderCollectionTop() {
  const btn = $("#collectionRunBtn");
  const note = $("#collectionRunNote");
  const b = STATE.bots.find((x) => x.id === "collections");
  if (!b) return;
  b.name = "Collection Making and Uploading";
  const active = ["running", "waiting"].includes(b.display);
  const resume = canResume(b);
  btn.textContent = active ? "Stop Collection Making and Uploading"
    : resume ? "Resume Collection Making and Uploading"
    : "Collection Making and Uploading";
  btn.className = `btn lg ${active ? "stop" : "primary"}`;
  btn.disabled = b.display === "stopping" || (!active && !!b.ready_error);
  btn.title = !active && b.ready_error ? b.ready_error : b.name;
  const counts = b.progress.counts || {};
  note.textContent = !active && b.ready_error ? b.ready_error
    : active ? statusLabel(b)
    : `${counts.Pending || 0} pending | ${counts.Active || 0} active`;
  const pending = b.menu_pending;
  $("#newTypeCountNum").textContent = pending && pending.product_types != null ? pending.product_types : "–";
  $("#newCollectionCountNum").textContent = pending && pending.collections != null ? pending.collections : "–";
  renderMappingTop();
}

function renderMappingTop() {
  const btn = $("#mappingRunBtn");
  const note = $("#mappingRunNote");
  const b = STATE.bots.find((x) => x.id === "mapping");
  if (!b) return;
  const active = ["running", "waiting"].includes(b.display);
  btn.textContent = active ? "Stop Set Collection Mapping" : "Set Collection Mapping";
  btn.className = `btn lg ${active ? "stop" : "primary"}`;
  btn.disabled = b.display === "stopping" || (!active && !!b.ready_error);
  btn.title = !active && b.ready_error ? b.ready_error : b.name;
  note.textContent = !active && b.ready_error ? b.ready_error
    : active ? "Waiting for Claude to reply done"
    : b.status === "done" ? "Job done"
    : ["failed", "stopped"].includes(b.status) ? statusLabel(b) : "";
}

function render() {
  $("#curJob").textContent = STATE.job;
  renderCollectionTop();
  const master = STATE.master || {};
  const scrap = (master.files || []).find((f) => f.name === "scrap_master.xlsx");
  const products = master.products != null ? master.products : (scrap && scrap.rows != null ? scrap.rows : null);
  $("#masterTotalCount").textContent = products == null ? "–" : products;
  $("#jobPath").textContent = STATE.job_dir;
  $("#jobPath").title = STATE.job_dir;
  renderJobs();
  const reviewsOn = selected === "reviews";
  const skuOn = selected === "sku";
  const stockOn = selected === "stock";
  $("#reviewsView").classList.toggle("hidden", !reviewsOn);
  $("#skuView").classList.toggle("hidden", !skuOn);
  $("#stockView").classList.toggle("hidden", !stockOn);
  $("#views").classList.toggle("hidden", reviewsOn || skuOn || stockOn);
  if (stockOn && !STOCK) loadStock(false);
  if (!reviewsOn && !skuOn && !stockOn && !STATE.bots.some((b) => b.id === selected)) selected = "sku";
  const views = $("#views");
  STATE.bots.forEach((b) => {
    if (!ui[b.id]) views.appendChild(buildCard(b));
    renderCard(b);
  });
  renderSku();
  renderPending(STATE.reviews_pending);
  renderReviewInput(STATE.reviews_pending);
  renderReviewOutput(STATE.reviews_output);
  if (STATE.reviews_run && STATE.reviews_run.status === "running") watchReviewRun();
  else if (STATE.reviews_run && !reviewPoll) paintReviewProgress(STATE.reviews_run);
  renderReviewOptions();
  renderNav();
  renderAuto();
  const running = STATE.jobs.reduce((a, j) => a + j.running.length, 0);
  document.title = running ? `(${running} running) AU Shopify Automation` : "AU Shopify Automation";
}

// ---- Local SEO live worker cards (own fast endpoint, so they move even while /api/state is slow)
let SEO_LOCAL = false;
let WORKERS_POLL_DATA = null;
const W_STATE = { working: "Working", free: "Free", starting: "Starting", finished: "Finished", stopped: "Stopped" };

function paintWorkers(r, payload) {
  const d = payload && payload.data;
  if (!r || !r.workersGrid) return;
  if (!d || !d.workers) {
    r.workersGrid.innerHTML = `<div class="note">The worker cards appear here when a Local run starts.</div>`;
    r.workersSum.textContent = "";
    r.workersRecent.innerHTML = "";
    return;
  }
  const t = now();
  const live = payload.running;
  const rows = d.workers.map((w) => {
    let state = live ? w.state : w.state === "working" ? "stopped" : w.state;
    const waiting = state === "working" && /waiting for the usage limit/i.test(w.now || "");
    if (waiting) state = "waiting";
    const label = waiting ? "Waiting (limit)" : W_STATE[state] || state;
    const since = w.since ? fmtDur(t - w.since) : "";
    const body = w.sku
      ? `<div class="wsku" title="${esc(w.sku)}">${esc(w.sku)}</div>
         <div class="wmeta"><span>${esc(w.batch || "")}</span><span>product ${w.number} of ${w.of}</span>
           <span>try ${w.attempt || 1}/${w.tries || 3}</span>${since ? `<span>${since}</span>` : ""}</div>
         <div class="wnow">${esc(w.now || "starting Claude Code...")}</div>`
      : `<div class="wnow">${state === "free" ? "Taking the next product..." : state === "finished" ? "No products left in the queue." : "Starting..."}</div>`;
    return `<div class="wcard ${state}"><div class="whead"><span class="wname">Worker ${w.n}</span><span class="wstate">${label}</span></div>${body}</div>`;
  });
  r.workersGrid.innerHTML = rows.join("");
  const working = d.workers.filter((w) => w.state === "working").length;
  r.workersSum.textContent = live ? `${working} of ${d.workers.length} working` : "last run";
  const recent = (d.recent || []).slice(0, 6).map((x) => {
    const cls = /^PASS/.test(x.result) ? "ok" : /skipped|error|stopped/i.test(x.result) ? "bad" : "warn";
    return `<div><b>${esc(x.sku)}</b> (${esc(x.batch)}, worker ${x.worker}) - <span class="${cls}">${esc(x.result)}</span> ${fmtTime(x.at)}</div>`;
  });
  r.workersRecent.innerHTML = recent.length ? `<div style="margin-bottom:4px">Last finished:</div>${recent.join("")}` : "";
}

setInterval(async () => {
  if (!STATE || !SEO_LOCAL || !ui.seo || ui.seo.workersPanel.classList.contains("hidden")) return;
  try {
    WORKERS_POLL_DATA = await api(`/api/jobs/${encodeURIComponent(STATE.job)}/bots/seo/workers`);
    paintWorkers(ui.seo, WORKERS_POLL_DATA);
  } catch { /* the next tick tries again */ }
}, 1500);

let busy = false;
async function refresh() {
  if (busy) return;
  busy = true;
  try {
    const data = await api(`/api/state${viewJob ? `?job=${encodeURIComponent(viewJob)}` : ""}`);
    if (STATE && STATE.job !== data.job) resetCards();
    STATE = data;
    viewJob = data.job;
    clockOffset = STATE.now - Date.now() / 1000;
    $("#conn").className = "conn ok";
    $("#connText").textContent = "Connected";
    render();
  } catch (e) {
    $("#conn").className = "conn bad";
    $("#connText").textContent = "Dashboard server is not running";
  } finally {
    busy = false;
  }
}

let bigFileOpen = false;

function renderAuto() {
  const auto = (STATE && STATE.auto) || { mode: "manual", has_file: false, sections: [] };
  $("#modeManual").classList.toggle("on", auto.mode !== "auto");
  $("#modeAuto").classList.toggle("on", auto.mode === "auto");
  $("#bigFileBtn").classList.toggle("on", bigFileOpen);
  $("#autoPanel").classList.toggle("hidden", !bigFileOpen);
  $("#autoBar").classList.toggle("hidden", bigFileOpen || !auto.has_file);
  const total = (auto.sections || []).length;
  const at = (auto.section_index || 0) + 1;
  const current = auto.current;
  $("#autoFileInfo").textContent = auto.has_file
    ? `${auto.file_name}: ${auto.rows} products, ${total} sections. Now section ${at} of ${total}`
      + (current ? ` (${current.rows} products, ${current.source}).` : ".")
    : "No file uploaded yet. Manual and Auto both split this file into 100s.";
  const minQty = auto.min_qty ?? 4;
  if (document.activeElement !== $("#autoMinQty")) $("#autoMinQty").value = minQty;
  $("#autoQtyInfo").textContent = auto.has_file
    ? `Now: QTY more than ${minQty}` + (auto.qty_dropped ? `, ${auto.qty_dropped} products of the big file left out.` : ".")
    : "Used when the big file is split. Default 4.";
  $("#autoQtyApply").disabled = !auto.has_file;
  $("#autoStatus").textContent = auto.message || "";
  const g = auto.group;
  const groupText = g ? `Sections ${g.start} to ${g.end} together, now: ${g.stage_name}${g.stage === "scrape" || g.stage === "rest" ? ` (section ${at})` : ""}. ` : "";
  const bar = groupText + (auto.message || $("#autoFileInfo").textContent);
  $("#autoBarText").textContent = bar;
  if (document.activeElement !== $("#groupSize")) $("#groupSize").value = String(auto.group_size || 1);
  const rnd = auto.round;
  $("#roundGrid").classList.toggle("hidden", !rnd);
  if (rnd) {
    const label = { done: "Done", running: "Running", waiting: "Your turn", paused: "Paused", pending: "Pending" };
    $("#roundGrid").innerHTML = rnd.sections.map((s) => `<div class="rcard"><div class="rhead">Section ${s.number}</div>${
      Object.entries(s.steps).map(([id, st]) => `<div class="rstep ${st}"><span>${esc(rnd.names[id] || id)}</span><b>${label[st] || st}</b></div>`).join("")
    }</div>`).join("");
  }
  const running = auto.status === "running" || auto.status === "waiting_manual";
  document.querySelectorAll("#autoSteps input").forEach((el) => { el.disabled = running; });
  $("#autoNext").disabled = !auto.has_file || running || at >= total;
  $("#autoContinue").disabled = auto.status !== "waiting_manual";
}

async function setRunMode(mode) {
  try {
    await post(`/api/jobs/${encodeURIComponent(STATE.job)}/auto/mode`, { mode });
    await refresh();
  } catch (e) { toast(e.message, "err"); }
}

async function uploadBigFile(files) {
  const file = files && files[0];
  if (!file) return;
  const body = new FormData();
  body.append("file", file);
  body.append("min_qty", String(Math.max(0, parseInt($("#autoMinQty").value, 10) || 0)));
  toast("Splitting the file into sections of 100...");
  try {
    const data = await api(`/api/jobs/${encodeURIComponent(STATE.job)}/auto/upload`, { method: "POST", body });
    bigFileOpen = true;
    toast(data.message);
    await refresh();
  } catch (e) { toast(e.message, "err"); }
}

$("#modeManual").onclick = () => setRunMode("manual");
$("#modeAuto").onclick = () => setRunMode("auto");
$("#bigFileBtn").onclick = () => { bigFileOpen = !bigFileOpen; renderAuto(); };
$("#autoFile").addEventListener("click", (e) => e.stopPropagation());
$("#autoDrop").onclick = (e) => { if (e.target !== $("#autoFile")) $("#autoFile").click(); };
$("#autoFile").onchange = () => { uploadBigFile($("#autoFile").files); $("#autoFile").value = ""; };
["dragenter", "dragover"].forEach((ev) => $("#autoDrop").addEventListener(ev, (e) => { e.preventDefault(); $("#autoDrop").classList.add("over"); }));
["dragleave", "drop"].forEach((ev) => $("#autoDrop").addEventListener(ev, (e) => { e.preventDefault(); $("#autoDrop").classList.remove("over"); }));
$("#autoDrop").addEventListener("drop", (e) => uploadBigFile(e.dataTransfer.files));
$("#autoQtyApply").onclick = async () => {
  const min_qty = Math.max(0, parseInt($("#autoMinQty").value, 10) || 0);
  try { toast((await post(`/api/jobs/${encodeURIComponent(STATE.job)}/auto/min_qty`, { min_qty })).message); await refresh(); }
  catch (e) { toast(e.message, "err"); }
};
$("#autoNext").onclick = async () => {
  try { toast((await post(`/api/jobs/${encodeURIComponent(STATE.job)}/auto/next`)).message); await refresh(); }
  catch (e) { toast(e.message, "err"); }
};
$("#autoStart").onclick = async () => {
  const steps = [...document.querySelectorAll("#autoSteps .auto-step")].filter((row) => row.querySelector(".step-on").checked).map((row) => ({
    id: row.dataset.step,
    mode: row.querySelector("input[type=radio]:checked").value,
  }));
  try { toast((await post(`/api/jobs/${encodeURIComponent(STATE.job)}/auto/start`, { steps })).message); await refresh(); }
  catch (e) { toast(e.message, "err"); }
};
$("#autoContinue").onclick = async () => {
  try { toast((await post(`/api/jobs/${encodeURIComponent(STATE.job)}/auto/continue`)).message); await refresh(); }
  catch (e) { toast(e.message, "err"); }
};
$("#groupSize").onchange = async () => {
  const size = parseInt($("#groupSize").value, 10) || 1;
  try { toast((await post(`/api/jobs/${encodeURIComponent(STATE.job)}/auto/group`, { size })).message); await refresh(); }
  catch (e) { toast(e.message, "err"); }
};
$("#barResume").onclick = () => $("#autoResume").click();
$("#barContinue").onclick = () => $("#autoContinue").click();
$("#barPause").onclick = () => $("#autoStop").click();
$("#autoResume").onclick = async () => {
  try { toast((await post(`/api/jobs/${encodeURIComponent(STATE.job)}/auto/resume`)).message); await refresh(); }
  catch (e) { toast(e.message, "err"); }
};
$("#autoStop").onclick = async () => {
  try { toast((await post(`/api/jobs/${encodeURIComponent(STATE.job)}/auto/stop`)).message); await refresh(); }
  catch (e) { toast(e.message, "err"); }
};

$("#skuPrefix").addEventListener("input", paintSkuPreview);
$("#skuLinks").addEventListener("input", paintSkuPreview);
$("#skuFile").addEventListener("click", (e) => e.stopPropagation());
$("#skuDrop").onclick = (e) => { if (e.target !== $("#skuFile")) $("#skuFile").click(); };
$("#skuFile").onchange = () => { uploadSkuFile($("#skuFile").files); $("#skuFile").value = ""; };
["dragenter", "dragover"].forEach((ev) => $("#skuDrop").addEventListener(ev, (e) => { e.preventDefault(); $("#skuDrop").classList.add("over"); }));
["dragleave", "drop"].forEach((ev) => $("#skuDrop").addEventListener(ev, (e) => { e.preventDefault(); $("#skuDrop").classList.remove("over"); }));
$("#skuDrop").addEventListener("drop", (e) => uploadSkuFile(e.dataTransfer.files));
$("#skuCreate").onclick = createSkus;
$("#skuUseScrape").onclick = useSkuInScrape;
$("#skuOpenFile").onclick = () => {
  const file = STATE && STATE.sku && STATE.sku.output;
  if (!file) return toast("No SKU file yet. Click Create SKUs first.", "err");
  openPath(file.path, "file");
};
$("#stockVendors").addEventListener("change", (e) => {
  if (e.target.name !== "stockVendor" || !STOCK) return;
  STOCK.rules[stockVendor] = readStockRules();
  stockVendor = e.target.value;
  renderStock(true);
});
$("#stockRules").addEventListener("click", (e) => {
  const del = e.target.closest("[data-del]");
  if (del) del.closest("tr").remove();
});
$("#stockAddRule").onclick = () => {
  const rows = readStockRules();
  const last = rows[rows.length - 1];
  $("#stockRules").insertAdjacentHTML("beforeend", stockRuleRow({ start: last ? last.end : 0, end: null, mode: "set", value: "" }));
};
$("#stockReset").onclick = () => paintStockRules([
  { start: 0, end: 5, mode: "set", value: 0 }, { start: 5, end: 10, mode: "set", value: 1 },
  { start: 10, end: 20, mode: "set", value: 3 }, { start: 20, end: 30, mode: "set", value: 5 },
  { start: 30, end: 40, mode: "set", value: 6 }, { start: 40, end: null, mode: "divide", value: 2 },
]);
$("#stockSaveRules").onclick = () => saveStock("/api/stock/rules");
$("#stockSubmit").onclick = () => saveStock("/api/stock/submit");
$("#stockOpenFolder").onclick = () => STOCK && openPath(STOCK.folder, "folder");
$("#stockFile").addEventListener("click", (e) => e.stopPropagation());
$("#stockDrop").onclick = (e) => { if (e.target !== $("#stockFile")) $("#stockFile").click(); };
$("#stockFile").onchange = () => { uploadStockFile($("#stockFile").files); $("#stockFile").value = ""; };
["dragenter", "dragover"].forEach((ev) => $("#stockDrop").addEventListener(ev, (e) => { e.preventDefault(); $("#stockDrop").classList.add("over"); }));
["dragleave", "drop"].forEach((ev) => $("#stockDrop").addEventListener(ev, (e) => { e.preventDefault(); $("#stockDrop").classList.remove("over"); }));
$("#stockDrop").addEventListener("drop", (e) => uploadStockFile(e.dataTransfer.files));
$("#reviewStartBtn").onclick = openReviewStart;
["avgFrom", "avgTo"].forEach((id) => $(`#${id}`).addEventListener("input", renderReviewOptions));
document.querySelectorAll("input[name=countOption]").forEach((input) => input.addEventListener("change", renderReviewOptions));
$("#useSeoOutput").onclick = async () => {
  try {
    const r = await post(`/api/reviews/use-previous?job=${encodeURIComponent(STATE.job)}`);
    toast(r.message, "ok");
    refresh();
  } catch (e) { toast(e.message, "err"); }
};
$("#reviewFile").addEventListener("click", (e) => e.stopPropagation());
$("#reviewDrop").onclick = (e) => { if (e.target !== $("#reviewFile")) $("#reviewFile").click(); };
$("#reviewFile").onchange = () => { uploadReviewInput($("#reviewFile").files); $("#reviewFile").value = ""; };
["dragenter", "dragover"].forEach((ev) => $("#reviewDrop").addEventListener(ev, (e) => { e.preventDefault(); $("#reviewDrop").classList.add("over"); }));
["dragleave", "drop"].forEach((ev) => $("#reviewDrop").addEventListener(ev, (e) => { e.preventDefault(); $("#reviewDrop").classList.remove("over"); }));
$("#reviewDrop").addEventListener("drop", (e) => uploadReviewInput(e.dataTransfer.files));
$("#reviewPendingOpen").onclick = () => STATE && STATE.reviews_pending && openPath(STATE.reviews_pending.path, "file");
$("#openPendingBtn").onclick = () => STATE && STATE.reviews_pending && openPath(STATE.reviews_pending.path, "file");
$("#openPlanBtn").onclick = () => STATE && openPath(STATE.rating_plan, "file");
$("#openOutputBtn").onclick = openReviewOutput;
$("#openOutputBtn2").onclick = openReviewOutput;

refresh();
setInterval(refresh, 1500);
