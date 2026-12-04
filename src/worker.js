import { loadPyodide } from "/runtime/pyodide.mjs";

let ready;
async function start() {
  const py = await loadPyodide({ indexURL: "/runtime/" });
  const files = [
    "/vendor/et_xmlfile-2.0.0-py3-none-any.whl",
    "/vendor/openpyxl-3.1.5-py2.py3-none-any.whl",
    "/engine/review.py", "/engine/exports.py", "/engine/browser_review.py",
    "/engine/font_colors.py", "/engine/import_workbook.py",
    "/templates/resman-journal-entries.xlsx"
  ];
  await Promise.all(files.map(async url => {
    const response = await fetch(url);
    if (!response.ok) throw new Error("The review engine could not load. Reload the page and retry.");
    py.FS.writeFile(url.split("/").pop(), new Uint8Array(await response.arrayBuffer()));
  }));
  py.runPython(`
import sys
sys.path.extend(["et_xmlfile-2.0.0-py3-none-any.whl", "openpyxl-3.1.5-py2.py3-none-any.whl"])
from browser_review import review
`);
  return py.globals.get("review");
}

self.onmessage = async ({ data }) => {
  const { id } = data;
  try {
    const review = await (ready ??= start());
    const result = review(...data.buffers.map(buffer => new Uint8Array(buffer)),
      JSON.stringify(data.names), data.month, data.reuseLatest);
    try {
      const [summary, zip] = result.toJs();
      self.postMessage({ id, ...JSON.parse(summary), zip }, [zip.buffer]);
    } finally {
      result.destroy();
    }
  } catch (error) {
    const lines = String(error.message).trim().split("\n");
    const message = lines.at(-1).replace(/^(ValueError|FileNotFoundError):\s*/, "");
    self.postMessage({ id, error: message });
  }
};
