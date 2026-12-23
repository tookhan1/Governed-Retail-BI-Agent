// Draws the review and handles the import window. All the arithmetic happens in Python
// (src/web_report.py); this file only formats and displays what Python returns.

const ALL = "All retailers";
const SAMPLES = { sample: "Sample data", aldi: "Aldi sample" };
const STAGES = {
  Triage: "Cleaning the files",
  Audit: "Joining the tables and checking the totals",
  Analyst: "Finding what moved",
  Deliverables: "Building the PowerPoint and Excel files",
  Page: "Drawing your review",
};
const LEVELS = { blocker: ["!", "Must fix"], warning: ["?", "Check"], ok: ["✓", "Fine"] };

const $ = (id) => document.getElementById(id);
const state = { report: null, source: "sample", retailer: ALL, search: "", category: "", sort: ["sales", -1] };

/* ---------- Small helpers ---------- */

// Builds an element. Text always goes in as text, never as HTML, because names come from CSVs.
function el(tag, props = {}, ...children) {
  const node = document.createElement(tag);
  for (const [key, value] of Object.entries(props)) {
    if (value === null || value === undefined || value === false) continue;
    if (key === "style") for (const [k, v] of Object.entries(value)) node.style.setProperty(k, v);
    else if (key.startsWith("on")) node.addEventListener(key.slice(2), value);
    else if (key === "class") node.className = value;
    else node.setAttribute(key, value === true ? "" : value);
  }
  node.append(...children.flat().filter((c) => c !== null && c !== undefined && c !== false));
  return node;
}

const whole = new Intl.NumberFormat("en-US", { maximumFractionDigits: 0 });
const cents = new Intl.NumberFormat("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
const num = (n) => whole.format(n);
const usd = (n) => `${n < 0 ? "-" : ""}$${num(Math.abs(n))}`;
const usdCents = (n) => `${n < 0 ? "-" : ""}$${cents.format(Math.abs(n))}`;
const signedUsd = (n) => (Math.round(n) > 0 ? "+" : "") + usd(n);
const signedPct = (n) => (n === null ? "n/a" : `${n > 0 ? "+" : ""}${n.toFixed(1)}%`);
const per100 = (n) => (n === null ? "n/a" : num(n));
const plural = (n, one, many = `${one}s`) => `${num(n)} ${n === 1 ? one : many}`;

function shortUsd(n) {
  const size = Math.abs(n);
  const text = size >= 1e6 ? `${(size / 1e6).toFixed(2)}M` : size >= 1e4 ? `${Math.round(size / 1e3)}K` : num(size);
  return `${n < 0 ? "-" : ""}$${text}`;
}

function shortDay(iso) {
  return new Date(`${iso}T00:00:00`).toLocaleDateString("en-US", { month: "short", day: "numeric" });
}

// A round step so that `size` fits in at most `parts` steps.
function niceStep(size, parts) {
  const rough = size / parts;
  const power = 10 ** Math.floor(Math.log10(rough));
  return power * [1, 2, 2.5, 5, 10].find((m) => m * power >= rough);
}

/* ---------- Tooltip: the same details on hover, focus and tap ---------- */

function withTip(node, title, ...lines) {
  const show = () => {
    const tip = $("tip");
    tip.replaceChildren(el("b", {}, title), ...lines.map((line) => el("div", {}, line)));
    tip.hidden = false;
    // Sit next to the drawn bar, not the taller area around it that reacts to the pointer.
    const box = (node.querySelector(":scope > i") ?? node).getBoundingClientRect();
    const left = Math.min(Math.max(8, box.left + box.width / 2 - tip.offsetWidth / 2), innerWidth - tip.offsetWidth - 8);
    const above = box.top - tip.offsetHeight - 8;
    tip.style.left = `${left}px`;
    tip.style.top = `${above > 8 ? above : Math.min(box.bottom + 8, innerHeight - tip.offsetHeight - 8)}px`;
  };
  const hide = () => { $("tip").hidden = true; };
  node.addEventListener("pointerenter", show);
  node.addEventListener("pointerleave", hide);
  node.addEventListener("focus", show);
  node.addEventListener("blur", hide);
  return node;
}

/* ---------- Sections ---------- */

const view = () => state.report.views[state.retailer];
let lastHeights = new Map(); // Blocks grow from where they were, so a filter change is easy to follow.

function drawLead() {
  const { period } = state.report;
  const v = view();
  $("headline").replaceChildren(...v.headline.map((line) => el("span", {}, line, " ")));
  const where = state.retailer === ALL ? plural(state.report.retailers.length, "retailer") : state.retailer;
  const compared = period.weeks_per_half
    ? ` Growth compares the last ${plural(period.weeks_per_half, "week")} with the first ${period.weeks_per_half}` +
      (period.weeks % 2 ? ", leaving out the middle week." : ".")
    : " One week of sales isn't enough to show growth.";
  $("scope").textContent =
    `${plural(v.products.length, "product")} at ${where}, weeks ending ${period.start} to ${period.end}.${compared}` +
    (state.retailer === ALL ? "" : " Downloads cover all retailers.");
}

function drawFilters() {
  const names = [ALL, ...state.report.retailers];
  $("retailers").replaceChildren(...names.map((name) => el("button", {
    type: "button",
    "aria-pressed": String(name === state.retailer),
    onclick: () => { state.retailer = name; draw(); },
  }, name)));

  const own = state.source === "own";
  $("source-name").textContent = own ? "Showing your files" : `Showing the ${SAMPLES[state.source].replace("Sample", "sample")}`;
  const next = state.source === "sample" ? "aldi" : "sample";
  $("source-switch").textContent = own ? "Back to the sample" : `Switch to the ${SAMPLES[next].replace("Sample", "sample")}`;
  $("source-switch").onclick = () => showSample(next);
}

function drawShelf() {
  const v = view();
  const bays = v.categories.slice(0, 6);
  const chosen = bays.map((bay) => {
    const all = v.products.filter((p) => p.category === bay.name);
    const kept = [...all].sort((a, b) => Math.abs(b.change) - Math.abs(a.change)).slice(0, 8);
    return { bay, hidden: all.length - kept.length, products: kept.sort((a, b) => b.change - a.change) };
  });
  const changes = chosen.flatMap((c) => c.products.map((p) => p.change));
  const up = Math.max(0, ...changes);
  const down = Math.max(0, ...changes.map((c) => -c));
  const heights = new Map();

  if (!up && !down) {
    $("shelf-note").textContent = "";
    $("shelf").replaceChildren(el("p", { class: "note" }, "There is no change to show. Growth needs at least two weeks of sales."));
    $("shelf-more").textContent = "";
    return;
  }

  const step = niceStep(up + down, 11);
  const space = 270;
  const scale = space / (up + down);
  const label = 66; // Room for a name and amount beyond the tallest stack.
  const zero = up * scale + (up ? label : 12);
  $("shelf-note").textContent = `Each block is ${usd(step)} of change. Above the shelf is growth, below it is decline.`;

  $("shelf").replaceChildren(...chosen.map(({ bay, products }) => {
    const plot = el("div", { class: "plot", style: {
      "--plot": `${zero + down * scale + (down ? label + 14 : 20)}px`, "--zero": `${zero}px`, "--block": `${step * scale}px`,
    } }, products.map((p, i) => {
      const height = Math.abs(p.change) * scale;
      const rises = p.change >= 0;
      heights.set(p.sku, height);
      const named = (i === 0 && rises && p.change > 0) || (i === products.length - 1 && !rises);
      const pack = el("button", {
        type: "button",
        class: `pack ${rises ? "up" : "down"}`,
        style: { "--h": `${lastHeights.get(p.sku) ?? 0}px` },
        "aria-label": `${p.name}: ${signedUsd(p.change)}, ${signedPct(p.change_pct)}. Show in the product table.`,
        onclick: () => findProducts({ search: p.name }),
      }, el("i"), named && el("span", { class: "call" }, el("b", {}, signedUsd(p.change)), p.name));
      pack.dataset.height = `${height}px`;
      return withTip(pack, `${signedUsd(p.change)} (${signedPct(p.change_pct)})`, p.name, `Was ${usd(p.before)}, now ${usd(p.after)}`);
    }));
    const tag = el("button", {
      type: "button", class: "tag",
      "aria-label": `${bay.name}: ${signedPct(bay.change_pct)}. Show its products in the table.`,
      onclick: () => findProducts({ category: bay.name }),
    },
      el("span", { class: "name" }, bay.name),
      el("span", { class: "big" }, signedPct(bay.change_pct)),
      el("span", { class: "was" }, `Was ${usd(bay.before)}`, el("br"), el("b", {}, `Now ${usd(bay.after)}`)));
    return el("div", { class: "bay" }, plot, tag);
  }));

  const hidden = chosen.reduce((sum, c) => sum + c.hidden, 0);
  const more = v.categories.length - bays.length;
  $("shelf-more").textContent = [
    hidden && `${plural(hidden, "product")} with smaller changes ${hidden === 1 ? "is" : "are"} only in the table below.`,
    more && `${plural(more, "smaller category", "smaller categories")} ${more === 1 ? "is" : "are"} only in the table below.`,
  ].filter(Boolean).join(" ");
  lastHeights = heights;
  $("shelf").offsetHeight; // Settle the starting heights, then let them grow.
  for (const pack of $("shelf").querySelectorAll(".pack")) pack.style.setProperty("--h", pack.dataset.height);
}

function drawFigures() {
  const t = view().totals;
  const items = [
    ["Sales", usd(t.sales), t.change_pct === null ? "" : `${signedPct(t.change_pct)} between halves`],
    ["Units sold", num(t.units), t.units ? `${usdCents(t.sales / t.units)} average price` : ""],
    ["Units shipped", num(t.ship_units), `${usd(t.ship_dollars)} in shipments`],
    ["Sold per 100 shipped", per100(t.sold_per_100), t.sold_per_100 === null ? "No shipments in the files" : t.sold_per_100 > 100 ? "Store stock is shrinking" : "Store stock is building"],
  ];
  $("figures").replaceChildren(...items.map(([label, value, extra]) =>
    el("div", {}, el("dt", {}, label), el("dd", { class: "value" }, value), el("dd", { class: "extra" }, extra))));
}

function drawInsights() {
  const marks = { up: "var(--up)", down: "var(--down)", stock: "var(--rail)" };
  $("insights").replaceChildren(...view().insights.map((i) =>
    el("li", { style: { "--mark": marks[i.kind] } }, el("h3", {}, i.title), el("p", {}, i.text))));
}

// One pair of bars per row: grey for the comparison, dark for the subject.
function pairRow(label, base, main, max, result, tip) {
  const width = (n) => ({ width: `${max ? (n / max) * 100 : 0}%` });
  return withTip(el("div", { class: "row", tabindex: "0", role: "img", "aria-label": `${label}: ${tip.join(", ")}` },
    el("span", { class: "label" }, label),
    el("span", { class: "bars" }, el("i", { style: width(base) }), el("i", { style: width(main) })),
    el("span", { class: "result" }, result)), label, ...tip);
}

function drawStock() {
  const v = view();
  const group = (title, rows) => {
    const max = Math.max(...rows.flatMap((r) => [r.units, r.ship_units]));
    return el("div", { class: "rows" }, el("h3", {}, title), rows.map((r) => pairRow(
      r.name, r.ship_units, r.units, max, per100(r.sold_per_100),
      [`${num(r.units)} units sold`, `${num(r.ship_units)} units shipped`])));
  };
  $("stock").replaceChildren(
    ...(state.retailer === ALL ? [group("By retailer", v.retailers)] : []), group("By category", v.categories));
}

function drawPromo() {
  const { overall, categories } = view().promo;
  const comparable = overall.lift_pct !== null;
  $("promo-note").textContent = comparable
    ? `Average units per market-week: one product, in one region of a retailer, for one week. Prices averaged ${usdCents(overall.with_price)} on promotion and ${usdCents(overall.without_price)} off it.`
    : "These files don't have both promoted and unpromoted weeks, so there is nothing to compare.";
  if (!comparable) return $("promo").replaceChildren();
  const rows = categories.filter((c) => c.lift_pct !== null);
  const max = Math.max(overall.with_units, overall.without_units, ...rows.flatMap((c) => [c.with_units, c.without_units]));
  const row = (name, c) => pairRow(name, c.without_units, c.with_units, max, signedPct(c.lift_pct), [
    `${num(c.with_units)} units promoted (${plural(c.with_rows, "market-week")})`,
    `${num(c.without_units)} units not promoted (${plural(c.without_rows, "market-week")})`,
  ]);
  $("promo").replaceChildren(
    el("div", { class: "rows" }, el("h3", {}, "Overall"), row("All categories", overall)),
    el("div", { class: "rows" }, el("h3", {}, "By category"), rows.map((c) => row(c.name, c))),
    el("p", { class: "note" }, "This shows the two went together, not that promotion caused the difference."));
}

function drawWeeks() {
  const weeks = view().weeks;
  const max = Math.max(...weeks.map((w) => w.sales), 1);
  const every = Math.ceil(weeks.length / 8);
  const middle = weeks.some((w) => w.half === "middle");
  const n = state.report.period.weeks_per_half;
  $("weeks-legend").replaceChildren(...(n ? [
    el("li", {}, `First ${plural(n, "week")}`),
    middle && el("li", { class: "is-faint" }, "Middle week, left out of growth"),
    el("li", { class: "is-main" }, `Last ${plural(n, "week")}`),
  ].filter(Boolean) : []));
  $("weeks").replaceChildren(...weeks.map((w, i) => withTip(
    el("div", { class: `week ${w.half}`, tabindex: "0", role: "img", "aria-label": `Week ending ${shortDay(w.week)}: ${usd(w.sales)}` },
      weeks.length <= 8 && el("b", {}, shortUsd(w.sales)),
      el("i", { style: { "--h": `${(w.sales / max) * 84}%` } }),
      i % every === 0 && el("span", {}, shortDay(w.week))),
    usd(w.sales), `Week ending ${shortDay(w.week)}`, `${num(w.units)} units sold`, `${num(w.ship_units)} units shipped`)));
}

const COLUMNS = [
  ["name", "Product", (p) => [p.name, el("small", {}, p.sku)]],
  ["category", "Category", (p) => p.category],
  ["sales", "Sales", (p) => usd(p.sales)],
  ["before", "First half", (p) => usd(p.before)],
  ["after", "Second half", (p) => usd(p.after)],
  ["change", "Change", (p) => signedUsd(p.change)],
  ["change_pct", "Change %", (p) => signedPct(p.change_pct)],
  ["units", "Units sold", (p) => num(p.units)],
  ["ship_units", "Units shipped", (p) => num(p.ship_units)],
  ["sold_per_100", "Per 100 shipped", (p) => per100(p.sold_per_100)],
];

function drawTable() {
  const v = view();
  const names = v.categories.map((c) => c.name);
  if (!names.includes(state.category)) state.category = "";
  $("category").replaceChildren(el("option", { value: "" }, "Every category"), ...names.map((n) => el("option", { value: n }, n)));
  $("category").value = state.category;
  $("search").value = state.search;

  const [key, direction] = state.sort;
  const wanted = state.search.trim().toLowerCase();
  const rows = v.products
    .filter((p) => (!state.category || p.category === state.category) && `${p.name} ${p.sku}`.toLowerCase().includes(wanted))
    .sort((a, b) => {
      if (a[key] === null || b[key] === null) return (a[key] === null) - (b[key] === null);
      return direction * (typeof a[key] === "string" ? a[key].localeCompare(b[key]) : a[key] - b[key]);
    });

  $("count").replaceChildren(rows.length
    ? `${num(rows.length)} of ${plural(v.products.length, "product")}, ${usd(rows.reduce((s, p) => s + p.sales, 0))} in sales. `
    : "No products match. ");
  if (state.search || state.category) {
    $("count").append(el("button", { type: "button", class: "link", onclick: () => { state.search = state.category = ""; drawTable(); } }, "Clear filters"));
  }
  const text = (k) => (k === "name" || k === "category" ? "text" : null);
  $("table").replaceChildren(
    el("thead", {}, el("tr", {}, COLUMNS.map(([k, label]) => el("th", {
      scope: "col", class: text(k), "aria-sort": k === key ? (direction > 0 ? "ascending" : "descending") : null,
    }, el("button", { type: "button", onclick: () => {
      state.sort = [k, k === key ? -direction : text(k) ? 1 : -1];
      drawTable();
      $("table").querySelector("[aria-sort] button").focus();
    } }, label))))),
    el("tbody", {}, rows.map((p) => el("tr", {}, COLUMNS.map(([k, , cell]) => el("td", { class: text(k) }, cell(p)))))));
}

function findProducts({ search = "", category = "" }) {
  Object.assign(state, { search, category });
  drawTable();
  $("products").scrollIntoView();
}

function findings(checks) {
  const order = Object.keys(LEVELS);
  return [...checks].sort((a, b) => order.indexOf(a.level) - order.indexOf(b.level)).map((c) => {
    const [mark, meaning] = LEVELS[c.level];
    return el("li", { class: c.level },
      el("span", { class: "mark", role: "img", "aria-label": meaning }, mark),
      el("div", {}, `${SLOT_NAMES[c.file] ?? c.file}: ${c.title}`, c.detail && el("small", {}, c.detail)));
  });
}

function drawChecks() {
  const { audits, period, claims_checked, checks } = state.report;
  const total = state.report.views[ALL].totals.sales;
  $("checks-note").textContent =
    `All ${num(period.rows)} sales rows and ${usdCents(total)} came through both joins unchanged. ` +
    `The charts and table above add back to the same total, and ${num(claims_checked)} numbers in the written summary were looked up in the data.`;
  const head = ["Step", "Rows before", "Rows after", "Sales before", "Sales after", "Difference"];
  $("audit").replaceChildren(
    el("thead", {}, el("tr", {}, head.map((h) => el("th", { scope: "col" }, h)))),
    el("tbody", {}, audits.map((a) => el("tr", {},
      el("td", {}, a.step), el("td", {}, num(a.rows_before)), el("td", {}, num(a.rows_after)),
      el("td", {}, usdCents(a.dollars_before)), el("td", {}, usdCents(a.dollars_after)),
      el("td", {}, usdCents(a.dollars_after - a.dollars_before))))));
  $("findings").replaceChildren(...findings(checks));
}

function draw() {
  $("tip").hidden = true;
  drawLead(); drawFilters(); drawShelf(); drawFigures(); drawInsights();
  drawStock(); drawPromo(); drawWeeks(); drawTable(); drawChecks();
}

/* ---------- Where the review comes from ---------- */

const DOWNLOADS = { "get-pptx": "qbr_presentation.pptx", "get-xlsx": "qbr_workbook.xlsx", "get-zip": "qbr_results.zip" };
let blobLinks = [];

function show(report, source, linkFor) {
  Object.assign(state, { report, source, retailer: ALL, search: "", category: "" });
  lastHeights = new Map();
  for (const [id, name] of Object.entries(DOWNLOADS)) {
    $(id).href = linkFor(name);
    $(id).download = name;
  }
  draw();
}

async function showSample(name) {
  try {
    const response = await fetch(`data/${name}.json`);
    if (!response.ok) throw new Error(response.status);
    show(await response.json(), name, (file) => `downloads/${name}/${file}`);
    blobLinks.forEach(URL.revokeObjectURL);
    blobLinks = [];
  } catch {
    $("headline").textContent = "The sample review didn't load";
    $("scope").textContent = "Check your connection and refresh the page.";
  }
}

function showOwn({ report, files }) {
  blobLinks.forEach(URL.revokeObjectURL);
  const links = Object.fromEntries(Object.entries(files).map(([name, bytes]) => [name, URL.createObjectURL(new Blob([bytes]))]));
  blobLinks = Object.values(links);
  show(report, "own", (name) => links[name]);
  scrollTo({ top: 0 });
  $("headline").tabIndex = -1;
  $("headline").focus({ preventScroll: true });
}

/* ---------- Import window ---------- */

const SLOT_NAMES = {
  "pos_weekly_sales.csv": "Sales",
  "product_master.csv": "Products",
  "client_shipments.csv": "Shipments",
};
const picked = {}; // expected name -> File
let schemas = {};
let workspace = null;
let round = 0; // Goes up whenever the files change, so a slow answer about old files is ignored.

let worker = null;
const waiting = new Map();

function python(action, data = {}) {
  if (!worker) {
    worker = new Worker("worker.js", { type: "module" });
    worker.onmessage = ({ data: message }) => {
      if (message.stage) return status(`${STAGES[message.stage]}...`);
      const { resolve, reject } = waiting.get(message.id);
      waiting.delete(message.id);
      message.error ? reject(new Error(message.error)) : resolve(message.result);
    };
    worker.onerror = () => {
      waiting.forEach(({ reject }) => reject(new Error("Python could not start in this browser. Try a current version of Chrome, Edge, Firefox or Safari.")));
      waiting.clear();
      worker = null;
    };
  }
  const id = crypto.randomUUID();
  return new Promise((resolve, reject) => {
    waiting.set(id, { resolve, reject });
    worker.postMessage({ id, action, ...data });
  });
}

function status(text, isError = false) {
  $("import-status").textContent = text;
  $("import-status").classList.toggle("error", isError);
}

// Recognise each file by its column names, so it can't end up in the wrong place.
async function recognise(file) {
  const first = (await file.slice(0, 4096).text()).replace(/^\uFEFF/, "").split(/\r?\n/)[0];
  const columns = first.split(",").map((c) => c.trim().replace(/^"|"$/g, ""));
  const scored = Object.entries(schemas).map(([name, required]) => [name, required.filter((c) => columns.includes(c)).length / required.length]);
  const [name, score] = scored.sort((a, b) => b[1] - a[1])[0];
  return score > 0.6 ? name : null;
}

async function addFiles(files, slot = null) {
  const unknown = [];
  for (const file of files) {
    const name = (await recognise(file)) ?? slot;
    if (name) picked[name] = file;
    else unknown.push(file.name);
  }
  drawSlots();
  await checkFiles();
  if (unknown.length) status(`Couldn't tell what ${unknown.join(", ")} is from its column names. Choose it under Sales, Products or Shipments instead.`, true);
}

function drawSlots() {
  $("slots").replaceChildren(...Object.entries(SLOT_NAMES).map(([name, label]) => {
    const input = el("input", { type: "file", accept: ".csv,text/csv", "aria-label": `${label} CSV`,
      onchange: (event) => event.target.files.length && addFiles(event.target.files, name) });
    return el("li", {},
      el("span", { class: "file" }, el("b", {}, label), picked[name] ? `: ${picked[name].name}` : ""),
      el("label", { class: "button" }, input, el("span", {}, picked[name] ? "Change" : "Choose file")),
      el("small", {}, `Columns: ${(schemas[name] ?? []).join(", ")}`));
  }));
}

function resetChecks() {
  workspace = null;
  $("build").disabled = true;
  $("accept-row").hidden = true;
  $("accept").checked = false;
  $("import-findings").replaceChildren();
}

async function checkFiles() {
  const mine = ++round;
  resetChecks();
  const missing = Object.keys(SLOT_NAMES).filter((name) => !picked[name]).map((name) => SLOT_NAMES[name]);
  if (missing.length) {
    status(missing.length < 3 ? `Still needed: ${missing.join(" and ")}.` : "");
    return;
  }
  try {
    status("Getting Python ready. The first time downloads about 30 MB.");
    await python("load"); // On failure this already says what to do.
    if (mine !== round) return;
    status("Checking your files...");
    const files = {};
    for (const [name, file] of Object.entries(picked)) files[name] = await file.arrayBuffer();
    const checked = await python("check", { files });
    if (mine !== round) return;
    $("import-findings").replaceChildren(...findings(checked.checks));
    workspace = checked.workspace;
    $("accept-row").hidden = checked.status !== "confirm";
    $("build").disabled = checked.status !== "ready";
    status({
      ready: "Your files are ready.",
      confirm: "Read the warnings, then tick the box to continue.",
      blocked: "Fix the items marked ! and choose the files again.",
    }[checked.status]);
  } catch (error) {
    if (mine === round) status(error.message, true);
  }
}

async function build() {
  const mine = round;
  $("build").disabled = true;
  try {
    const built = await python("build", { workspace });
    if (mine !== round) return;
    $("import").close();
    showOwn(built);
    status("Your files are ready.");
    $("build").disabled = false;
  } catch (error) {
    status(`The review couldn't be built. ${error.message}`, true);
  }
}

/* ---------- Start ---------- */

function modeLabel() {
  $("mode").textContent = document.documentElement.dataset.mode === "dark" ? "Light mode" : "Dark mode";
}

$("mode").onclick = () => {
  const next = document.documentElement.dataset.mode === "dark" ? "light" : "dark";
  document.documentElement.dataset.mode = next;
  try { localStorage.setItem("qbr-mode", next); } catch { /* Storage is blocked: the choice lasts until refresh. */ }
  modeLabel();
};
$("search").oninput = (event) => { state.search = event.target.value; drawTable(); };
$("category").onchange = (event) => { state.category = event.target.value; drawTable(); };
$("open-import").onclick = () => { $("import").showModal(); };
$("close-import").onclick = () => $("import").close();
$("accept").onchange = (event) => { $("build").disabled = !event.target.checked; };
$("build").onclick = build;
for (const type of ["dragover", "dragleave", "drop"]) {
  $("import").addEventListener(type, (event) => {
    event.preventDefault();
    $("drop").classList.toggle("over", type === "dragover");
    if (type === "drop" && event.dataTransfer.files.length) addFiles(event.dataTransfer.files);
  });
}

modeLabel();
schemas = await fetch("data/columns.json").then((r) => r.json()).catch(() => ({}));
drawSlots();
await showSample("sample");
