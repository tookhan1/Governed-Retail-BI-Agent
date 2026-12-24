// Runs the project's own Python (src/) inside the visitor's browser, off the main thread.
// Nothing is uploaded: files arrive from the page and the results go straight back to it.
const PYODIDE = "https://cdn.jsdelivr.net/pyodide/v314.0.8/full/";

const GLUE = `
import json
from pathlib import Path
from pyodide.ffi import to_js
from src.web_session import build_review, check_files

files, outputs = {}, {}

def add_file(name, data):
    files[name] = data.to_bytes()

def check():
    checked = check_files(dict(files), Path("/tmp/runs"), Path("configs/retailer_rules.json"))
    files.clear()
    return json.dumps(checked)

def build(workspace, on_stage):
    built = build_review(workspace, on_stage)
    outputs.clear()
    outputs.update(built["files"])
    return json.dumps(built["report"], allow_nan=False)

def output_names():
    return json.dumps(list(outputs))

def output(name):
    return to_js(outputs[name])
`;

async function start() {
  const { loadPyodide } = await import(`${PYODIDE}pyodide.mjs`);
  const py = await loadPyodide({ indexURL: PYODIDE });
  await py.loadPackage(["micropip", "pandas", "duckdb", "lxml", "pillow", "typing-extensions"]);
  await py.pyimport("micropip").install(["xlsxwriter==3.3.5", "python-pptx==1.0.2"]);
  const code = await fetch(new URL("python.zip", import.meta.url));
  if (!code.ok) throw new Error("The page's Python files could not be loaded.");
  py.unpackArchive(await code.arrayBuffer(), "zip");
  py.runPython(GLUE);
  return py;
}

let ready = null;

const actions = {
  async load() {},
  async check(py, { files }) {
    const add = py.globals.get("add_file");
    for (const [name, buffer] of Object.entries(files)) add(name, new Uint8Array(buffer));
    return JSON.parse(py.globals.get("check")());
  },
  async build(py, { workspace }) {
    const onStage = (stage) => postMessage({ stage });
    const report = JSON.parse(py.globals.get("build")(workspace, onStage));
    const output = py.globals.get("output");
    const files = {};
    for (const name of JSON.parse(py.globals.get("output_names")())) files[name] = output(name);
    return { report, files };
  },
};

self.onmessage = async ({ data }) => {
  try {
    ready ??= start().catch((error) => {
      console.error(error);
      ready = null; // Let the next try download again.
      throw new Error("Python couldn't be downloaded. Check your connection and choose the files again.");
    });
    const result = await actions[data.action](await ready, data);
    postMessage({ id: data.id, result });
  } catch (error) {
    // Python errors end with "SomeError: the message"; show only the message.
    const last = String(error.message ?? error).trim().split("\n").pop();
    postMessage({ id: data.id, error: last.replace(/^[\w.]*(Error|Exception): /, "") });
  }
};
