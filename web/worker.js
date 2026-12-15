// Runs the solver (../rota.py, unchanged) in the browser, off the page's own
// thread so the page never freezes.  Nothing typed into the page is sent
// anywhere: the only requests are the downloads below, all from this same site.
// tools/get_pyodide.py puts the files in vendor/.
//
//   page -> worker   {id, what: a function of bridge.py, text: JSON}
//   worker -> page   {ready} | {failed} | {id, progress} | {id, answer} | {id, error}
const get = async url => {
  const r = await fetch(url, { cache: "no-cache" });    // ask if there is a newer one
  if (!r.ok) throw new Error(`${url}: ${r.status}`);
  return r.arrayBuffer();
};

const boot = (async () => {
  importScripts("vendor/pyodide.js");
  const py = await loadPyodide({ indexURL: new URL("vendor/", location).href });
  for (const wheel of ["et_xmlfile", "openpyxl"])
    py.unpackArchive(await get(`vendor/${wheel}.whl`), "wheel");
  for (const url of ["../rota.py", "bridge.py"])
    py.FS.writeFile(url.split("/").pop(), new Uint8Array(await get(url)));
  return py.pyimport("bridge");
})();
boot.then(() => postMessage({ ready: true }), e => postMessage({ failed: String(e) }));

onmessage = async ({ data: { id, what, text } }) => {
  const bridge = await boot;          // questions asked while loading wait here
  try {
    const answer = what === "make"
      ? bridge.make(text, (k, n) => postMessage({ id, progress: [k, n] }))
      : bridge[what](text);
    postMessage({ id, answer: JSON.parse(answer) });
  } catch (e) {
    postMessage({ id, error: String(e) });
  }
};
