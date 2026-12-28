// Two people with one shared vault on the simulated Microsoft server.
import assert from "node:assert/strict";
import Module from "node:module";
import esbuild from "esbuild";
import { createMockGraphServer } from "./mock-graph-server.mjs";

class MockTFile {
  constructor(path, content = "") {
    this.path = path;
    this.name = path.split("/").pop();
    this.extension = this.name.includes(".") ? this.name.split(".").pop() : "";
    this.stat = { mtime: Date.now(), ctime: Date.now(), size: content.length };
  }
}

class MockTFolder {
  constructor(path) {
    this.path = path;
    this.name = path.split("/").pop();
  }
}

class MockVault {
  constructor() {
    this.configDir = ".obsidian";
    this.files = new Map();
    this.folders = new Map();
    this.adapter = {
      exists: async (p) => this.files.has(p) || this.folders.has(p),
      list: async () => ({ files: [], folders: [] }),
      read: async (p) => this.files.get(p)?.content ?? "",
      readBinary: async (p) => {
        const entry = this.files.get(p);
        if (entry?.binary) return entry.binary;
        const u8 = Buffer.from(entry?.content ?? "", "utf8");
        return u8.buffer.slice(u8.byteOffset, u8.byteOffset + u8.byteLength);
      },
      write: async (p, content) => {
        await this.create(p, content);
      },
      writeBinary: async (p, arrayBuffer) => {
        await this.createBinary(p, arrayBuffer);
      },
      mkdir: async (p) => {
        await this.createFolder(p);
      },
      remove: async (p) => {
        this.files.delete(p);
      },
      rmdir: async (p) => {
        this.folders.delete(p);
        const prefix = `${p}/`;
        for (const k of Array.from(this.files.keys())) {
          if (k.startsWith(prefix)) this.files.delete(k);
        }
        for (const k of Array.from(this.folders.keys())) {
          if (k.startsWith(prefix)) this.folders.delete(k);
        }
      },
    };
  }
  getFiles() {
    return Array.from(this.files.values())
      .map((f) => f.file)
      .filter((f) => !f.path.startsWith(".obsidian/"));
  }
  getMarkdownFiles() {
    return Array.from(this.files.values())
      .filter((f) => f.file.extension === "md")
      .map((f) => f.file);
  }
  getAbstractFileByPath(p) {
    if (this.files.has(p)) return this.files.get(p).file;
    if (this.folders.has(p)) return this.folders.get(p);
    return null;
  }
  async read(file) {
    return this.files.get(file.path)?.content ?? "";
  }
  async readBinary(file) {
    const entry = this.files.get(file.path);
    if (entry?.binary) return entry.binary;
    const u8 = Buffer.from(entry?.content ?? "", "utf8");
    return u8.buffer.slice(u8.byteOffset, u8.byteOffset + u8.byteLength);
  }
  async create(path, content) {
    const parts = path.split("/");
    parts.pop();
    if (parts.length > 0) {
      let cur = "";
      for (const seg of parts) {
        cur = cur ? `${cur}/${seg}` : seg;
        if (!this.folders.has(cur)) {
          this.folders.set(cur, new MockTFolder(cur));
        }
      }
    }
    const existing = this.files.get(path);
    if (existing) {
      existing.content = content;
      existing.file.stat.size = content.length;
      return existing.file;
    }
    const file = new MockTFile(path, content);
    this.files.set(path, { file, content });
    return file;
  }
  async createBinary(path, arrayBuffer) {
    const parts = path.split("/");
    parts.pop();
    if (parts.length > 0) {
      let cur = "";
      for (const seg of parts) {
        cur = cur ? `${cur}/${seg}` : seg;
        if (!this.folders.has(cur)) {
          this.folders.set(cur, new MockTFolder(cur));
        }
      }
    }
    const buf = Buffer.from(arrayBuffer);
    const file = new MockTFile(path, "");
    file.stat.size = buf.byteLength;
    this.files.set(path, {
      file,
      content: "",
      binary: buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.byteLength),
    });
    return file;
  }
  async modify(file, content) {
    await this.create(file.path, content);
  }
  async modifyBinary(file, arrayBuffer) {
    await this.createBinary(file.path, arrayBuffer);
  }
  // Same behaviour as Obsidian: keeps the file, only its path changes.
  async rename(fileOrFolder, newPath) {
    const old = fileOrFolder.path;
    if (this.files.has(newPath)) throw new Error("Destination file already exists!");
    const parts = newPath.split("/").slice(0, -1);
    if (parts.length) await this.createFolder(parts.join("/"));
    if (this.files.has(old)) {
      const entry = this.files.get(old);
      this.files.delete(old);
      entry.file.path = newPath;
      entry.file.name = newPath.split("/").pop();
      this.files.set(newPath, entry);
      return;
    }
    await this.createFolder(newPath);
    for (const [k, v] of Array.from(this.files.entries())) {
      if (!k.startsWith(`${old}/`)) continue;
      const target = newPath + k.slice(old.length);
      this.files.delete(k);
      if (v.file) v.file.path = target;
      this.files.set(target, v);
    }
    for (const k of Array.from(this.folders.keys())) {
      if (k !== old && !k.startsWith(`${old}/`)) continue;
      this.folders.delete(k);
      if (k !== old) await this.createFolder(newPath + k.slice(old.length));
    }
  }
  async trash(fileOrFolder) {
    await this.delete(fileOrFolder);
  }
  async delete(fileOrFolder) {
    this.files.delete(fileOrFolder.path);
    this.folders.delete(fileOrFolder.path);
    const prefix = `${fileOrFolder.path}/`;
    for (const k of Array.from(this.files.keys())) {
      if (k.startsWith(prefix)) this.files.delete(k);
    }
    for (const k of Array.from(this.folders.keys())) {
      if (k.startsWith(prefix)) this.folders.delete(k);
    }
  }
  async createFolder(path) {
    let cur = "";
    let last = null;
    for (const seg of path.split("/").filter(Boolean)) {
      cur = cur ? `${cur}/${seg}` : seg;
      if (!this.folders.has(cur)) {
        this.folders.set(cur, new MockTFolder(cur));
      }
      last = this.folders.get(cur);
    }
    return last;
  }
  async renameFile(oldPath, newPath) {
    const entry = this.files.get(oldPath);
    assert.ok(entry, `Expected local file ${oldPath} to exist for rename`);
    this.files.delete(oldPath);
    if (entry.binary) {
      return await this.createBinary(newPath, entry.binary);
    }
    return await this.create(newPath, entry.content);
  }
  async renameFolder(oldFolder, newFolder) {
    const oldPrefix = `${oldFolder}/`;
    const movedFiles = [];
    for (const [k, v] of Array.from(this.files.entries())) {
      if (k.startsWith(oldPrefix)) {
        const rel = k.slice(oldPrefix.length);
        this.files.delete(k);
        movedFiles.push({ newPath: `${newFolder}/${rel}`, entry: v });
      }
    }
    for (const k of Array.from(this.folders.keys())) {
      if (k === oldFolder || k.startsWith(oldPrefix)) {
        this.folders.delete(k);
      }
    }
    const folderObj = await this.createFolder(newFolder);
    for (const m of movedFiles) {
      if (m.entry.binary) {
        await this.createBinary(m.newPath, m.entry.binary);
      } else {
        await this.create(m.newPath, m.entry.content);
      }
    }
    return folderObj;
  }
}

const obsidianMock = {
  TFile: MockTFile,
  TFolder: MockTFolder,
  Vault: MockVault,
  Notice: class {},
  requestUrl: async ({ url, method = "GET", headers = {}, body, throw: shouldThrow = true }) => {
    const res = await fetch(url, {
      method,
      headers,
      body: body instanceof ArrayBuffer ? Buffer.from(body) : body,
    });
    const arrayBuffer = await res.arrayBuffer();
    const text = Buffer.from(arrayBuffer).toString("utf8");
    let json = null;
    try {
      json = JSON.parse(text);
    } catch {
      // non-JSON body
    }
    if (!res.ok && shouldThrow !== false) {
      throw new Error(`HTTP ${res.status}: ${text}`);
    }
    return { status: res.status, text, json, arrayBuffer };
  },
};

const origLoad = Module._load;
Module._load = function (request) {
  if (request === "obsidian") return obsidianMock;
  return origLoad.apply(this, arguments);
};

let cachedExports = null;
async function loadSyncModules() {
  if (cachedExports) return cachedExports;
  // One bundle, as in the real plugin, so that both parts share the same error class.
  const built = await esbuild.build({
    stdin: { contents: 'export * from "./src/graph"; export * from "./src/sync";', resolveDir: process.cwd() },
    bundle: true,
    format: "cjs",
    platform: "node",
    external: ["obsidian"],
    write: false,
  });
  const m = { exports: {} };
  const fn = new Function("exports", "require", "module", built.outputFiles[0].text);
  fn(m.exports, (id) => (id === "obsidian" ? obsidianMock : origLoad(id)), m);
  cachedExports = m.exports;
  return cachedExports;
}

function makeJwt(oid, name, upn) {
  const header = Buffer.from(JSON.stringify({ alg: "none", typ: "JWT" })).toString("base64url");
  const payload = Buffer.from(JSON.stringify({ oid, name, upn })).toString("base64url");
  return `${header}.${payload}.`;
}

async function setupTwoCollaborators() {
  const { GraphVaultClient, CollaborativeSyncEngine } = await loadSyncModules();
  const mockGraph = createMockGraphServer({ port: 0, host: "127.0.0.1" });
  const port = await mockGraph.start();
  const baseUrl = `http://127.0.0.1:${port}/v1.0`;

  const aliceToken = makeJwt("00000000-0000-4000-8000-000000000101", "Alice Rivera", "alice@contoso.example.com");
  const bobToken = makeJwt("00000000-0000-4000-8000-000000000102", "Bob Martens", "bob@contoso.example.com");

  const aliceGraph = new GraphVaultClient(async () => aliceToken, () => baseUrl);
  const bobGraph = new GraphVaultClient(async () => bobToken, () => baseUrl);

  const target = await aliceGraph.createOrGetVaultFolder("SharedTeamVault", "ObsidianVaults");
  await aliceGraph.inviteCollaborators(target, ["bob@contoso.example.com"], "write");

  const aliceVault = new MockVault();
  const bobVault = new MockVault();
  const aliceStore = { files: {}, folders: {} };
  const bobStore = { files: {}, folders: {} };

  const aliceSync = new CollaborativeSyncEngine(
    aliceVault,
    aliceGraph,
    target,
    aliceStore,
    async () => {}
  );
  const bobSync = new CollaborativeSyncEngine(
    bobVault,
    bobGraph,
    target,
    bobStore,
    async () => {}
  );

  return {
    mockGraph,
    target,
    aliceVault,
    bobVault,
    aliceStore,
    bobStore,
    aliceSync,
    bobSync,
    aliceGraph,
    bobGraph,
  };
}

function toBytes(arr) {
  const u8 = new Uint8Array(arr);
  return u8.buffer.slice(u8.byteOffset, u8.byteOffset + u8.byteLength);
}


export { MockVault, loadSyncModules, setupTwoCollaborators };
