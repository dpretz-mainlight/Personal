/* Local stand-in for claude.ai's window.claude, injected by tools/artifact_viewer.py.
 * Supports what Dave's saved artifacts use:
 *   use("mcp")       -> callTool("Rental Advantage DB", "mysql_query", {query}) via the local viewer
 *   use("downloads") -> save({filename, data}) as a normal browser download
 *   use("db")        -> small Firestore-like store kept in this browser (localStorage)
 *   use("user")      -> canEdit() = true
 *   use("assets")    -> no-op
 * Anything else (e.g. Claude Code Remote fire_trigger) returns a clear "not available locally" error.
 */
(function () {
  if (window.claude && window.claude.__local) return;

  // ---------- Rental Advantage queries ----------
  async function raQuery(query) {
    const r = await fetch("/__ra/query", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ query }),
    });
    return r.json();
  }
  const mcp = {
    async callTool(server, tool, args) {
      const name = String(tool || "").replace(/^.*__/, "");
      if (name === "mysql_query" && /rental|^ra|advantage/i.test(String(server || "Rental Advantage DB"))) {
        const res = await raQuery((args && args.query) || "");
        if (res.error) return { isError: true, content: [{ type: "text", text: res.error }] };
        return { isError: false, structuredContent: res, content: [{ type: "text", text: JSON.stringify(res) }] };
      }
      return {
        isError: true,
        content: [{ type: "text", text: `"${server} / ${tool}" is not available when running locally.` }],
      };
    },
  };

  // ---------- Downloads ----------
  function toBlob(data, filename) {
    if (data instanceof Blob) return data;
    if (data instanceof ArrayBuffer || ArrayBuffer.isView(data)) return new Blob([data]);
    if (typeof data === "string") {
      const m = data.match(/^data:([^;]+);base64,(.*)$/);
      if (m) {
        const bin = atob(m[2]); const u8 = new Uint8Array(bin.length);
        for (let i = 0; i < bin.length; i++) u8[i] = bin.charCodeAt(i);
        return new Blob([u8], { type: m[1] });
      }
      return new Blob([data], { type: /\.csv$/i.test(filename) ? "text/csv" : "text/plain" });
    }
    return new Blob([JSON.stringify(data, null, 2)], { type: "application/json" });
  }
  const downloads = {
    async save(opts) {
      const filename = (opts && (opts.filename || opts.name)) || "download";
      const blob = toBlob(opts && (opts.data ?? opts.content ?? opts.blob), filename);
      const a = document.createElement("a");
      a.href = URL.createObjectURL(blob); a.download = filename;
      document.body.appendChild(a); a.click(); a.remove();
      setTimeout(() => URL.revokeObjectURL(a.href), 5000);
      return { ok: true, filename };
    },
  };
  downloads.download = downloads.save;

  // ---------- Tiny Firestore-like store (localStorage) ----------
  const PREFIX = "localdb:" + location.pathname.split("/")[1] + ":";
  const listeners = new Set();
  const read = (p) => { const v = localStorage.getItem(PREFIX + p); return v == null ? null : JSON.parse(v); };
  const write = (p, v) => { v == null ? localStorage.removeItem(PREFIX + p) : localStorage.setItem(PREFIX + p, JSON.stringify(v)); listeners.forEach((f) => f(p)); };
  const meta = { fromCache: false, hasPendingWrites: false };
  const newId = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 8);

  function docSnap(path) {
    const d = read(path);
    return { id: path.split("/").pop(), ref: docRef(path), exists: d != null, metadata: meta, data: () => (d == null ? undefined : JSON.parse(JSON.stringify(d))) };
  }
  function docRef(path) {
    return {
      id: path.split("/").pop(), path,
      async get() { return docSnap(path); },
      async set(v, opts) { write(path, opts && opts.merge ? Object.assign({}, read(path) || {}, v) : v); },
      async update(v) { write(path, Object.assign({}, read(path) || {}, v)); },
      async delete() { write(path, null); },
      onSnapshot(cb) {
        const f = (p) => { if (p === path) cb(docSnap(path)); };
        listeners.add(f); setTimeout(() => cb(docSnap(path)), 0);
        return () => listeners.delete(f);
      },
      collection(sub) { return collRef(path + "/" + sub); },
    };
  }
  function collRef(path, q) {
    q = q || { where: [], order: null, limit: null };
    const childPaths = () => {
      const out = [], depth = path.split("/").length + 1;
      for (let i = 0; i < localStorage.length; i++) {
        const k = localStorage.key(i);
        if (k.startsWith(PREFIX + path + "/")) {
          const p = k.slice(PREFIX.length);
          if (p.split("/").length === depth) out.push(p);
        }
      }
      return out;
    };
    const cmp = { "==": (a, b) => a === b, "!=": (a, b) => a !== b, "<": (a, b) => a < b, "<=": (a, b) => a <= b, ">": (a, b) => a > b, ">=": (a, b) => a >= b,
      "in": (a, b) => (b || []).includes(a), "array-contains": (a, b) => Array.isArray(a) && a.includes(b) };
    function snapshot() {
      let docs = childPaths().map(docSnap).filter((s) => s.exists);
      for (const [f, op, v] of q.where) docs = docs.filter((s) => (cmp[op] || cmp["=="])(s.data()[f], v));
      if (q.order) { const [f, dir] = q.order; docs.sort((a, b) => { const x = a.data()[f], y = b.data()[f]; return (x > y ? 1 : x < y ? -1 : 0) * (dir === "desc" ? -1 : 1); }); }
      if (q.limit != null) docs = docs.slice(0, q.limit);
      return { docs, size: docs.length, empty: docs.length === 0, metadata: meta, forEach: (fn) => docs.forEach(fn), docChanges: () => docs.map((d) => ({ type: "added", doc: d })) };
    }
    return {
      path,
      doc(id) { return docRef(path + "/" + (id || newId())); },
      async add(v) { const r = docRef(path + "/" + newId()); await r.set(v); return r; },
      where(f, op, v) { return collRef(path, { ...q, where: q.where.concat([[f, op, v]]) }); },
      orderBy(f, dir) { return collRef(path, { ...q, order: [f, dir || "asc"] }); },
      limit(n) { return collRef(path, { ...q, limit: n }); },
      async get() { return snapshot(); },
      onSnapshot(cb) {
        const f = (p) => { if (p.startsWith(path + "/")) cb(snapshot()); };
        listeners.add(f); setTimeout(() => cb(snapshot()), 0);
        return () => listeners.delete(f);
      },
    };
  }
  const db = { doc: (p) => docRef(p), collection: (p) => collRef(p) };

  const user = { canEdit: () => true, isOwner: () => true, name: "Dave (local)", id: "local" };
  const assets = { async delete() { return { ok: true }; }, async list() { return []; } };

  const caps = { mcp, downloads, db, user, assets };
  window.claude = {
    __local: true,
    use(name) { return Promise.resolve(caps[name] || null); },
  };
})();
