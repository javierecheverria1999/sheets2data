// Runs sheets2data's Python in the background, so the page stays responsive. Files arrive here from the page and go nowhere else.
let py, web, app;

// Count bytes as they arrive, for an honest progress bar.
const real = self.fetch.bind(self);
let got = 0;
const counted = async (...args) => {
  const r = await real(...args);
  if (!r.ok || !r.body) return r;
  const count = new TransformStream({transform(part, out) { got += part.length; postMessage({got}); out.enqueue(part) }});
  return new Response(r.body.pipeThrough(count), {status: r.status, headers: r.headers});
};

const calls = {
  async load({pyodide, engine}) {
    self.fetch = counted;
    const packages = counted(engine);
    const {loadPyodide} = await import(pyodide + "pyodide.mjs");
    py = await loadPyodide({indexURL: pyodide});
    const r = await packages;
    if (!r.ok) throw new Error("The engine did not download");
    py.unpackArchive(await r.arrayBuffer(), "zip", {extractDir: "/engine"});
    self.fetch = real;
    postMessage({stage: "Starting"});
    py.runPython("import sys; sys.path.insert(0, '/engine')");
    web = py.pyimport("sheets2data.web");
  },
  open({name, files = [], zip}) {
    app?.destroy(); app = null;
    py.runPython("import shutil; [shutil.rmtree(p, ignore_errors=True) for p in ('/files', '/results')]");
    const root = "/files/" + name.replaceAll("..", "_");
    py.FS.mkdirTree(root);
    if (zip) py.unpackArchive(zip, "zip", {extractDir: root});
    for (const f of files) {
      const path = `${root}/${f.path}`;
      py.FS.mkdirTree(path.slice(0, path.lastIndexOf("/")));
      py.FS.writeFile(path, new Uint8Array(f.data));
    }
    app = web.WebApp(root, "/results", stage => postMessage({stage}));
  },
  api({path, body}) {
    const out = web.handle(app, path, body);
    if (typeof out === "string") return out;
    const bytes = out.toJs(); out.destroy();
    return bytes;
  },
};

onmessage = async ({data: {id, name, args}}) => {
  try { postMessage({id, out: await calls[name](args)}) }
  catch (e) { postMessage({id, error: String(e.message || e).trim().split("\n").pop()}) }
};
