/* LinkedIn Post Data Compiler — browser front-end.
 *
 * Everything runs locally in the visitor's browser:
 *   1. Pyodide loads a Python runtime (WebAssembly) + openpyxl.
 *   2. We fetch core.py (the exact desktop parsing/compiling logic) and import it.
 *   3. A small Python "glue" layer below bridges uploaded bytes <-> core.py,
 *      which already accepts file-like objects, so core.py is used unchanged.
 *
 * No file is ever uploaded to a server.
 */

// ----- DOM handles --------------------------------------------------------
const $ = (id) => document.getElementById(id);
const overlay = $("overlay");
const bootMsg = $("bootMsg");
const addBtn = $("addBtn");
const fileInput = $("fileInput");
const fileList = $("fileList");
const filesEmpty = $("filesEmpty");
const contentArea = $("contentArea");
const filterInput = $("filter");
const selAllBtn = $("selAll");
const selNoneBtn = $("selNone");
const criteriaBox = $("criteria");
const includeSource = $("includeSource");
const filenameInput = $("filename");
const exportBtn = $("exportBtn");
const statusEl = $("status");

// ----- App state ----------------------------------------------------------
let py = null;                 // Pyodide instance
let glue = null;               // Python glue functions (PyProxy objects)
let fileNames = [];            // names successfully parsed, in add order
let failed = [];               // {name, error} for files that didn't parse
let fields = [];               // [{key, kind}] union across all posts
let selected = new Map();      // key -> bool (tick state, preserved across refresh)
let knownKeys = new Set();     // keys we've already assigned a default tick to
let activeFile = null;         // file whose content box is showing
const contentByFile = new Map(); // name -> content text (for repopulating the box)

// A field that's a demographic rank #4 or deeper starts unticked, to keep the
// first export tidy (mirrors the desktop app's behaviour).
function defaultChecked(key) {
  const m = key.match(/#(\d+)/);
  if (m && parseInt(m[1], 10) >= 4) return false;
  return true;
}

// Group fields for display: "Seniority #2 (%)" -> "Seniority", others -> general.
function groupOf(key) {
  const m = key.match(/^(.*?)\s+#\d+/);
  return m ? m[1] : "Post details & metrics";
}

// ----- Python glue (defined once inside Pyodide) --------------------------
const GLUE_PY = `
import io, json
import core

_posts = []

def reset():
    _posts.clear()

def add_file(name, data):
    bio = io.BytesIO(bytes(data))
    try:
        fields = core.parse_file(bio)
    except Exception as exc:
        return json.dumps({"ok": False, "name": name, "error": str(exc)})
    _posts.append(core.Post(path=name, fields=fields))
    return json.dumps({"ok": True, "name": name})

def remove_file(name):
    _posts[:] = [p for p in _posts if p.name != name]

def set_content(name, text):
    for p in _posts:
        if p.name == name:
            core.set_post_content(p, text)
            return

def fields_json():
    af = core.available_fields(_posts)
    return json.dumps([{"key": k, "kind": v} for k, v in af.items()])

def compile_to_bytes(selected_keys_json, include_source):
    keys = json.loads(selected_keys_json)
    out = io.BytesIO()
    core.compile_files(_posts, keys, out, include_source=bool(include_source))
    return out.getvalue()
`;

// ----- Boot ---------------------------------------------------------------
async function boot() {
  try {
    bootMsg.textContent = "Loading Python runtime…";
    py = await loadPyodide();

    bootMsg.textContent = "Installing openpyxl…";
    await py.loadPackage("micropip");
    const micropip = py.pyimport("micropip");
    await micropip.install("openpyxl");

    bootMsg.textContent = "Loading the compiler logic…";
    const coreSrc = await (await fetch("./core.py")).text();
    py.FS.writeFile("/home/pyodide/core.py", coreSrc);
    py.runPython("import sys; sys.path.insert(0, '/home/pyodide')");
    await py.runPythonAsync(GLUE_PY);

    glue = {
      add_file: py.globals.get("add_file"),
      remove_file: py.globals.get("remove_file"),
      set_content: py.globals.get("set_content"),
      fields_json: py.globals.get("fields_json"),
      compile_to_bytes: py.globals.get("compile_to_bytes"),
    };

    overlay.style.display = "none";
    enableUI();
  } catch (err) {
    overlay.classList.add("error");
    bootMsg.innerHTML =
      '<span class="err-text">Could not start the in-browser engine.<br>' +
      String(err) +
      "<br><br>Check your internet connection (the Python runtime is fetched from a CDN) and reload.</span>";
    console.error(err);
  }
}

function enableUI() {
  addBtn.disabled = false;
  filterInput.disabled = false;
  selAllBtn.disabled = false;
  selNoneBtn.disabled = false;
  setStatus("Ready. Add some LinkedIn post exports to begin.", "");
}

// ----- File handling ------------------------------------------------------
addBtn.addEventListener("click", () => fileInput.click());

fileInput.addEventListener("change", async () => {
  const chosen = Array.from(fileInput.files || []);
  fileInput.value = ""; // allow re-selecting the same file later
  if (!chosen.length) return;

  setStatus(`Reading ${chosen.length} file(s)…`, "");
  for (const file of chosen) {
    const buf = new Uint8Array(await file.arrayBuffer());
    const res = JSON.parse(glue.add_file(file.name, buf));
    if (res.ok) {
      if (!fileNames.includes(res.name)) fileNames.push(res.name);
      failed = failed.filter((f) => f.name !== res.name);
    } else {
      failed = failed.filter((f) => f.name !== res.name);
      failed.push({ name: res.name, error: res.error });
    }
  }
  await refreshFields();
  renderFiles();
  updateExportEnabled();

  const okCount = fileNames.length;
  if (failed.length) {
    setStatus(
      `${okCount} file(s) loaded · ${failed.length} skipped (not a recognizable export).`,
      "bad"
    );
  } else {
    setStatus(`${okCount} file(s) loaded.`, "good");
  }
});

function selectFile(name) {
  activeFile = name;
  contentArea.disabled = false;
  contentArea.value = contentByFile.get(name) || "";
  renderFiles();
}

function removeFile(name) {
  glue.remove_file(name);
  fileNames = fileNames.filter((n) => n !== name);
  failed = failed.filter((f) => f.name !== name);
  contentByFile.delete(name);
  if (activeFile === name) {
    activeFile = null;
    contentArea.value = "";
    contentArea.disabled = true;
  }
  refreshFields().then(() => {
    renderFiles();
    updateExportEnabled();
  });
}

// Save post content as the user types (debounced), then refresh the field list
// so the new "Post Content" column shows up as a tickable criterion.
let contentTimer = null;
contentArea.addEventListener("input", () => {
  if (!activeFile) return;
  const name = activeFile;
  contentByFile.set(name, contentArea.value);
  clearTimeout(contentTimer);
  contentTimer = setTimeout(async () => {
    glue.set_content(name, contentByFile.get(name) || "");
    await refreshFields();
  }, 350);
});

function renderFiles() {
  fileList.innerHTML = "";
  const allRows = [
    ...fileNames.map((n) => ({ name: n, ok: true })),
    ...failed.map((f) => ({ name: f.name, ok: false, error: f.error })),
  ];
  filesEmpty.style.display = allRows.length ? "none" : "block";

  for (const row of allRows) {
    const li = document.createElement("li");
    if (!row.ok) li.classList.add("err");
    if (row.ok && row.name === activeFile) li.classList.add("active");

    const label = document.createElement("span");
    label.className = "fname";
    label.textContent = row.ok ? row.name : `${row.name} — skipped`;
    label.title = row.ok ? row.name : row.error || "Not a recognizable export";
    li.appendChild(label);

    if (row.ok) {
      li.addEventListener("click", (e) => {
        if (e.target.classList.contains("rm")) return;
        selectFile(row.name);
      });
    }

    const rm = document.createElement("button");
    rm.className = "rm";
    rm.textContent = "✕";
    rm.title = "Remove";
    rm.addEventListener("click", () => removeFile(row.name));
    li.appendChild(rm);

    fileList.appendChild(li);
  }
}

// ----- Criteria -----------------------------------------------------------
async function refreshFields() {
  if (!fileNames.length) {
    fields = [];
    renderCriteria();
    return;
  }
  fields = JSON.parse(glue.fields_json());
  // Assign a default tick to any newly-seen key; keep existing choices intact.
  for (const f of fields) {
    if (!knownKeys.has(f.key)) {
      knownKeys.add(f.key);
      selected.set(f.key, defaultChecked(f.key));
    }
  }
  renderCriteria();
}

function renderCriteria() {
  const term = (filterInput.value || "").trim().toLowerCase();
  criteriaBox.innerHTML = "";

  if (!fields.length) {
    criteriaBox.innerHTML =
      '<p class="empty">Add files to see the available fields.</p>';
    return;
  }

  const visible = fields.filter((f) => f.key.toLowerCase().includes(term));
  if (!visible.length) {
    criteriaBox.innerHTML = '<p class="empty">No fields match that filter.</p>';
    return;
  }

  let currentGroup = null;
  for (const f of visible) {
    const g = groupOf(f.key);
    if (g !== currentGroup) {
      currentGroup = g;
      const h = document.createElement("div");
      h.className = "group-title";
      h.textContent = g;
      criteriaBox.appendChild(h);
    }

    const wrap = document.createElement("label");
    wrap.className = "crit";

    const cb = document.createElement("input");
    cb.type = "checkbox";
    cb.checked = selected.get(f.key) !== false;
    cb.addEventListener("change", () => {
      selected.set(f.key, cb.checked);
      updateExportEnabled();
    });
    wrap.appendChild(cb);

    const text = document.createElement("span");
    text.textContent = f.key;
    wrap.appendChild(text);

    criteriaBox.appendChild(wrap);
  }
}

filterInput.addEventListener("input", renderCriteria);

selAllBtn.addEventListener("click", () => {
  for (const f of fields) selected.set(f.key, true);
  renderCriteria();
  updateExportEnabled();
});
selNoneBtn.addEventListener("click", () => {
  for (const f of fields) selected.set(f.key, false);
  renderCriteria();
  updateExportEnabled();
});

// ----- Export -------------------------------------------------------------
function selectedKeys() {
  return fields.filter((f) => selected.get(f.key) !== false).map((f) => f.key);
}

function updateExportEnabled() {
  exportBtn.disabled = !(fileNames.length && selectedKeys().length);
}

exportBtn.addEventListener("click", () => {
  const keys = selectedKeys();
  if (!fileNames.length || !keys.length) return;

  setStatus("Building spreadsheet…", "");
  try {
    const result = glue.compile_to_bytes(
      JSON.stringify(keys),
      includeSource.checked
    );
    const bytes = result.toJs(); // Uint8Array
    result.destroy();

    const blob = new Blob([bytes], {
      type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    });
    let name = (filenameInput.value || "combined_posts.xlsx").trim();
    if (!name.toLowerCase().endsWith(".xlsx")) name += ".xlsx";

    const a = document.createElement("a");
    a.href = URL.createObjectURL(blob);
    a.download = name;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    setTimeout(() => URL.revokeObjectURL(a.href), 5000);

    setStatus(`Exported “${name}” (${fileNames.length} post(s), ${keys.length} column(s)).`, "good");
  } catch (err) {
    setStatus("Export failed: " + String(err), "bad");
    console.error(err);
  }
});

function setStatus(msg, kind) {
  statusEl.textContent = msg;
  statusEl.className = "status" + (kind ? " " + kind : "");
}

// Go.
boot();
