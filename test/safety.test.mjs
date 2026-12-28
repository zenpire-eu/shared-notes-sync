// Situations in which version 1.0.11 of the original plugin lost, misplaced or blocked notes.
import test from "node:test";
import assert from "node:assert/strict";
import { MockVault, loadSyncModules, setupTwoCollaborators } from "./two-vaults.mjs";

const text = (vault, path) => vault.files.get(path)?.content;
const paths = (vault) => [...vault.files.keys()].sort();
const contents = (vault) => Object.fromEntries(paths(vault).map((p) => [p, text(vault, p)]));

async function scenario(fn) {
  const c = await setupTwoCollaborators();
  c.write = async (vault, sync, path, content) => {
    await vault.create(path, content);
    await sync.syncAll();
  };
  c.server = async () => {
    const { CollaborativeSyncEngine } = await loadSyncModules();
    const vault = new MockVault();
    await new CollaborativeSyncEngine(vault, c.aliceGraph, c.target, { files: {} }, async () => {}).syncAll();
    return contents(vault);
  };
  c.find = (name) => {
    for (const drive of c.mockGraph.drives.values()) {
      for (const item of drive.items.values()) if (item.name === name && !item.deleted) return item;
    }
  };
  // What somebody does in SharePoint, Teams or the file explorer
  c.renameRemotely = async (name, newName, parentId) => {
    const item = c.find(name);
    const res = await c.aliceGraph.moveItem(c.target.driveId, item.id, parentId ?? item.parentReference.id, newName);
    assert.equal(res.status, 200);
  };
  c.settle = async () => {
    for (let i = 0; i < 2; i++) {
      await c.bobSync.syncAll();
      await c.aliceSync.syncAll();
    }
  };
  try {
    await fn(c);
  } finally {
    await c.mockGraph.stop();
  }
}

test("Note renamed in SharePoint: renamed here too, no stale copy", () =>
  scenario(async (c) => {
    await c.write(c.aliceVault, c.aliceSync, "Old.md", "text");
    await c.bobSync.syncAll();
    await c.renameRemotely("Old.md", "New.md");
    await c.settle();
    assert.deepEqual(contents(c.bobVault), { "New.md": "text" });
    assert.deepEqual(await c.server(), { "New.md": "text" });
  }));

test("Note renamed in SharePoint while edited here: both changes survive", () =>
  scenario(async (c) => {
    await c.write(c.aliceVault, c.aliceSync, "Old.md", "text");
    await c.bobSync.syncAll();
    await c.renameRemotely("Old.md", "New.md");
    await c.bobVault.create("Old.md", "text by bob");
    await c.bobSync.pushPath("Old.md"); // live push before the rename is known
    await c.settle();
    assert.deepEqual(contents(c.bobVault), { "New.md": "text by bob" });
    assert.deepEqual(contents(c.aliceVault), { "New.md": "text by bob" });
  }));

test("Remote rename to a name that an unsynced local note has: both are kept", () =>
  scenario(async (c) => {
    await c.write(c.aliceVault, c.aliceSync, "Old.md", "shared");
    await c.bobSync.syncAll();
    await c.renameRemotely("Old.md", "New.md");
    await c.bobVault.create("New.md", "my own note");
    await c.settle();
    const all = await c.server();
    assert.equal(all["New.md"], "shared");
    assert.ok(Object.values(all).includes("my own note"));
    assert.equal(Object.keys(all).length, 2);
    assert.deepEqual(contents(c.bobVault), all);
  }));

test("Two notes swap their names remotely", () =>
  scenario(async (c) => {
    await c.write(c.aliceVault, c.aliceSync, "A.md", "a");
    await c.write(c.aliceVault, c.aliceSync, "B.md", "b");
    await c.bobSync.syncAll();
    await c.renameRemotely("A.md", "T.md");
    await c.renameRemotely("B.md", "A.md");
    await c.renameRemotely("T.md", "B.md");
    await c.settle();
    assert.deepEqual(contents(c.bobVault), { "A.md": "b", "B.md": "a" });
    assert.deepEqual(await c.server(), { "A.md": "b", "B.md": "a" });
  }));

test("Folder renamed in SharePoint: later edits reach the colleague", () =>
  scenario(async (c) => {
    await c.write(c.aliceVault, c.aliceSync, "Proj/sub/a.md", "text");
    await c.bobSync.syncAll();
    await c.renameRemotely("Proj", "Project");
    await c.bobVault.create("Proj/sub/a.md", "edited by bob");
    await c.settle();
    const expected = { "Project/sub/a.md": "edited by bob" };
    assert.deepEqual(contents(c.bobVault), expected);
    assert.deepEqual(contents(c.aliceVault), expected);
    assert.equal(c.bobVault.folders.has("Proj"), false);
  }));

test("Note moved to another folder in SharePoint", () =>
  scenario(async (c) => {
    await c.write(c.aliceVault, c.aliceSync, "In/a.md", "text");
    await c.write(c.aliceVault, c.aliceSync, "Out/b.md", "b");
    await c.bobSync.syncAll();
    await c.renameRemotely("a.md", "a.md", c.find("Out").id);
    await c.settle();
    assert.deepEqual(contents(c.bobVault), { "Out/a.md": "text", "Out/b.md": "b" });
  }));

test("Rename in Obsidian keeps the version history", () =>
  scenario(async (c) => {
    for (const v of ["v1", "v2", "v3"]) await c.write(c.aliceVault, c.aliceSync, "N.md", v);
    await c.bobSync.syncAll();
    const before = c.find("N.md");
    const file = c.aliceVault.getAbstractFileByPath("N.md");
    await c.aliceVault.rename(file, "Folder/M.md");
    await c.aliceSync.renameLocalPath("N.md", file);
    const after = c.find("M.md");
    assert.equal(after.id, before.id);
    assert.equal(after.versions.length, 3);
    await c.settle();
    assert.deepEqual(contents(c.bobVault), { "Folder/M.md": "v3" });
  }));

test("Rename in Obsidian during a running sync is not taken for a deletion", () =>
  scenario(async (c) => {
    await c.write(c.aliceVault, c.aliceSync, "N.md", "text");
    const id = c.find("N.md").id;
    const file = c.aliceVault.getAbstractFileByPath("N.md");
    const original = c.aliceGraph.fetchDelta.bind(c.aliceGraph);
    let rename;
    c.aliceGraph.fetchDelta = async (...args) => {
      const result = await original(...args);
      if (!rename) {
        await c.aliceVault.rename(file, "M.md");
        rename = c.aliceSync.renameLocalPath("N.md", file);
      }
      return result;
    };
    await c.aliceSync.syncAll();
    await rename;
    await c.settle();
    assert.equal(c.find("M.md").id, id);
    assert.deepEqual(contents(c.bobVault), { "M.md": "text" });
  }));

test("Rename to a name the colleague has just used: both texts are kept", () =>
  scenario(async (c) => {
    await c.write(c.aliceVault, c.aliceSync, "Draft.md", "bob's draft");
    await c.bobSync.syncAll();
    await c.write(c.aliceVault, c.aliceSync, "Plan.md", "alice's plan");
    const file = c.bobVault.getAbstractFileByPath("Draft.md");
    await c.bobVault.rename(file, "Plan.md");
    await c.bobSync.renameLocalPath("Draft.md", file);
    await c.settle();
    const all = Object.values(await c.server()).join("\n");
    assert.match(all, /bob's draft/);
    assert.match(all, /alice's plan/);
    assert.deepEqual(contents(c.aliceVault), contents(c.bobVault));
  }));

test("Deleting a folder keeps a colleague's note that was not seen yet", () =>
  scenario(async (c) => {
    await c.write(c.aliceVault, c.aliceSync, "Proj/a.md", "1");
    await c.bobSync.syncAll();
    await c.write(c.aliceVault, c.aliceSync, "Proj/alice-new.md", "important");
    await c.bobVault.delete({ path: "Proj" });
    await c.bobSync.deleteLocalPath("Proj", true);
    await c.settle();
    assert.deepEqual(await c.server(), { "Proj/alice-new.md": "important" });
    assert.deepEqual(contents(c.bobVault), { "Proj/alice-new.md": "important" });
  }));

test("Deleting a folder deletes it for everyone if nothing new is in it", () =>
  scenario(async (c) => {
    await c.write(c.aliceVault, c.aliceSync, "Proj/sub/a.md", "1");
    await c.write(c.aliceVault, c.aliceSync, "keep.md", "k");
    await c.bobSync.syncAll();
    await c.bobVault.delete({ path: "Proj" });
    await c.settle();
    assert.deepEqual(await c.server(), { "keep.md": "k" });
    assert.equal(c.find("Proj"), undefined);
    assert.equal(c.aliceVault.folders.has("Proj"), false);
  }));

for (const withProcess of [true, false]) {
  test(`Typing while a conflict is merged is kept (vault.process ${withProcess})`, () =>
    scenario(async (c) => {
      if (withProcess) {
        c.bobVault.process = async (file, fn) => c.bobVault.modify(file, fn(text(c.bobVault, file.path)));
      }
      await c.write(c.aliceVault, c.aliceSync, "N.md", "l1\nl2\nl3");
      await c.bobSync.syncAll();
      await c.write(c.aliceVault, c.aliceSync, "N.md", "l1 alice\nl2\nl3");
      await c.bobVault.create("N.md", "l1\nl2\nl3 bob");
      const original = c.bobGraph.downloadFileText.bind(c.bobGraph);
      let typed = false;
      c.bobGraph.downloadFileText = async (...args) => {
        const result = await original(...args);
        if (!typed) {
          typed = true;
          await c.bobVault.create("N.md", "l1\nl2\nl3 bob and more");
        }
        return result;
      };
      await c.bobSync.pushPath("N.md");
      await c.settle();
      assert.equal(text(c.bobVault, "N.md"), "l1 alice\nl2\nl3 bob and more");
      assert.equal(text(c.aliceVault, "N.md"), "l1 alice\nl2\nl3 bob and more");
    }));
}

test("Upload refused twice in a row: the edit is not lost", () =>
  scenario(async (c) => {
    await c.write(c.aliceVault, c.aliceSync, "N.md", "l1\nx\nl3\ny\nl5");
    await c.bobSync.syncAll();
    await c.write(c.aliceVault, c.aliceSync, "N.md", "l1 a1\nx\nl3\ny\nl5");
    await c.bobVault.create("N.md", "l1\nx\nl3\ny\nl5 BOB");
    const original = c.bobGraph.uploadTextById.bind(c.bobGraph);
    let refused = 0;
    c.bobGraph.uploadTextById = async (...args) => {
      if (refused < 3) {
        refused++;
        await c.write(c.aliceVault, c.aliceSync, "N.md", `l1 a${refused + 1}\nx\nl3\ny\nl5`);
      }
      return original(...args);
    };
    await c.settle();
    assert.equal(text(c.bobVault, "N.md"), "l1 a4\nx\nl3\ny\nl5 BOB");
    assert.equal(text(c.aliceVault, "N.md"), "l1 a4\nx\nl3\ny\nl5 BOB");
  }));

test("Vault emptied on one device: nothing is deleted until confirmed, and it can be restored", () =>
  scenario(async (c) => {
    for (let i = 0; i < 20; i++) await c.aliceVault.create(`d/n${i}.md`, `x${i}`);
    await c.aliceSync.syncAll();
    await c.bobSync.syncAll();
    c.bobVault.files.clear();
    c.bobVault.folders.clear();
    const summary = await c.bobSync.syncAll();
    assert.equal(summary.heldDeletions, 20);
    await c.settle();
    assert.equal(Object.keys(await c.server()).length, 20);
    await c.bobSync.resolveHeldDeletions("restore");
    assert.deepEqual(contents(c.bobVault), contents(c.aliceVault));
    assert.equal(paths(c.bobVault).length, 20);

    c.bobVault.files.clear();
    c.bobVault.folders.clear();
    await c.bobSync.syncAll();
    await c.bobSync.resolveHeldDeletions("delete");
    assert.deepEqual(await c.server(), {});
  }));

test("A refused file does not stop the others and is reported", () =>
  scenario(async (c) => {
    const { GraphHttpError } = await loadSyncModules();
    const original = c.aliceGraph.uploadFileText.bind(c.aliceGraph);
    c.aliceGraph.uploadFileText = async (target, path, ...rest) => {
      if (path.includes("?")) throw new GraphHttpError(400, "invalid name");
      return original(target, path, ...rest);
    };
    for (const p of ["a.md", "What now?.md", "z.md"]) await c.aliceVault.create(p, p);
    const summary = await c.aliceSync.syncAll();
    assert.equal(summary.failed, 1);
    assert.deepEqual(Object.keys(c.aliceSync.getProblems()), ["What now?.md"]);
    assert.deepEqual(Object.keys(await c.server()), ["a.md", "z.md"]);
    const file = c.aliceVault.getAbstractFileByPath("What now?.md");
    await c.aliceVault.rename(file, "What now.md");
    await c.aliceSync.renameLocalPath("What now?.md", file);
    assert.equal((await c.aliceSync.syncAll()).failed, 0);
    assert.deepEqual(Object.keys(await c.server()), ["What now.md", "a.md", "z.md"]);
  }));

test("A remote file that cannot be written here is tried again later", () =>
  scenario(async (c) => {
    await c.write(c.aliceVault, c.aliceSync, "a.md", "a");
    await c.write(c.aliceVault, c.aliceSync, "b.md", "b");
    const create = c.bobVault.create.bind(c.bobVault);
    c.bobVault.create = async (p, t) => {
      if (p === "a.md") throw new Error("disk problem");
      return create(p, t);
    };
    assert.equal((await c.bobSync.syncAll()).failed, 1);
    assert.deepEqual(paths(c.bobVault), ["b.md"]);
    c.bobVault.create = create;
    assert.equal((await c.bobSync.syncAll()).failed, 0);
    assert.deepEqual(contents(c.bobVault), { "a.md": "a", "b.md": "b" });
  }));

test("Offline: the sync stops, keeps everything and continues later", () =>
  scenario(async (c) => {
    await c.write(c.aliceVault, c.aliceSync, "a.md", "a");
    await c.bobSync.syncAll();
    const real = c.bobGraph.getBaseUrl;
    c.bobGraph.getBaseUrl = () => "http://127.0.0.1:9/v1.0";
    c.bobStore.deltaLink = undefined;
    await c.bobVault.create("a.md", "a, offline");
    await c.bobVault.create("new.md", "offline");
    await assert.rejects(c.bobSync.syncAll());
    c.bobGraph.getBaseUrl = real;
    await c.settle();
    assert.deepEqual(contents(c.aliceVault), { "a.md": "a, offline", "new.md": "offline" });
  }));

test("Folder with the same name as the vault, and vault folder renamed: paths stay right", () =>
  scenario(async (c) => {
    await c.write(c.aliceVault, c.aliceSync, "SharedTeamVault/Plan.md", "nested");
    await c.write(c.aliceVault, c.aliceSync, "Plan.md", "top");
    await c.settle();
    const expected = { "Plan.md": "top", "SharedTeamVault/Plan.md": "nested" };
    assert.deepEqual(contents(c.bobVault), expected);
    const item = [...c.mockGraph.drives.values()].map((d) => d.items.get(c.target.rootItemId)).find(Boolean);
    await c.aliceGraph.moveItem(c.target.driveId, item.id, item.parentReference.id, "Team Notes");
    await c.write(c.aliceVault, c.aliceSync, "SharedTeamVault/Plan.md", "nested 2");
    await c.settle();
    assert.deepEqual(contents(c.bobVault), { "Plan.md": "top", "SharedTeamVault/Plan.md": "nested 2" });
  }));

test("Vault in the root of a library: its root item creates no folder", () =>
  scenario(async (c) => {
    const original = c.aliceGraph.fetchDelta.bind(c.aliceGraph);
    const target = { ...c.target, rootItemId: "root" };
    const { CollaborativeSyncEngine } = await loadSyncModules();
    c.aliceGraph.fetchDelta = async (...args) => {
      const result = await original(...args);
      const items = result.items.map((i) =>
        i.parentReference?.id === "root" ? { ...i, parentReference: { ...i.parentReference, id: "01REAL" } } : i
      );
      return { ...result, items: [{ id: "01REAL", name: "root", root: {}, folder: {}, parentReference: { driveId: "d" } }, ...items] };
    };
    const vault = new MockVault();
    const sync = new CollaborativeSyncEngine(vault, c.aliceGraph, target, { files: {} }, async () => {});
    await vault.create("Top.md", "t");
    await sync.syncAll();
    await sync.syncAll();
    assert.equal(vault.folders.has("root"), false);
    assert.deepEqual(contents(vault), { "Top.md": "t" });
  }));

test("Complete listing after an expired link: a note deleted meanwhile does not come back", () =>
  scenario(async (c) => {
    for (const p of ["a.md", "b.md", "c.md", "d.md"]) await c.aliceVault.create(p, p);
    await c.aliceSync.syncAll();
    await c.bobSync.syncAll();
    await c.aliceVault.delete({ path: "a.md" });
    await c.aliceSync.syncAll();
    c.bobStore.deltaLink = undefined;
    await c.settle();
    assert.deepEqual(paths(c.bobVault), ["b.md", "c.md", "d.md"]);
    assert.deepEqual(Object.keys(await c.server()), ["b.md", "c.md", "d.md"]);
  }));

test("Server asks to slow down: the request is repeated", () =>
  scenario(async (c) => {
    let answers = 0;
    const { GraphVaultClient } = await loadSyncModules();
    const http = await import("node:http");
    const server = http.createServer((req, res) => {
      answers++;
      if (answers < 3) return res.writeHead(429, { "Retry-After": "0" }).end("{}");
      res.writeHead(200, { "Content-Type": "application/json" }).end(JSON.stringify({ id: "x", name: "ok" }));
    });
    await new Promise((r) => server.listen(0, "127.0.0.1", r));
    try {
      const graph = new GraphVaultClient(async () => "t", () => `http://127.0.0.1:${server.address().port}`);
      assert.equal((await graph.getItemById("d", "x")).name, "ok");
      assert.equal(answers, 3);
    } finally {
      server.close();
    }
  }));

test("An idle sync writes nothing and asks the server once", () =>
  scenario(async (c) => {
    await c.write(c.aliceVault, c.aliceSync, "a.md", "a");
    await c.aliceSync.syncAll();
    let saves = 0;
    let requests = 0;
    c.aliceSync.saveStore = async () => void saves++;
    const send = c.aliceGraph.send.bind(c.aliceGraph);
    c.aliceGraph.send = (...args) => (requests++, send(...args));
    await c.aliceSync.syncAll();
    assert.equal(saves, 0);
    assert.equal(requests, 1);
  }));

test("Pictures: rename keeps them, changed on both sides keeps both, deletion reaches the colleague", () =>
  scenario(async (c) => {
    const bytes = (...b) => new Uint8Array([0, 255, ...b]).buffer;
    const read = (vault, path) => [...new Uint8Array(vault.files.get(path).binary)].slice(2);
    await c.aliceVault.createBinary("img.png", bytes(1));
    await c.aliceVault.createBinary("old.png", bytes(9));
    await c.settle();
    assert.deepEqual(read(c.bobVault, "img.png"), [1]);

    await c.renameRemotely("img.png", "photo.png");
    await c.aliceVault.delete(c.aliceVault.getAbstractFileByPath("old.png"));
    await c.settle();
    assert.deepEqual(paths(c.bobVault), ["photo.png"]);
    assert.deepEqual(paths(c.aliceVault), ["photo.png"]);

    await c.aliceVault.createBinary("photo.png", bytes(2));
    await c.bobVault.createBinary("photo.png", bytes(3));
    await c.aliceSync.syncAll();
    await c.settle();
    for (const vault of [c.aliceVault, c.bobVault]) {
      assert.equal(paths(vault).length, 2);
      assert.deepEqual(paths(vault).map((p) => read(vault, p)[0]).sort(), [2, 3]);
    }
  }));

test("A new note under a name just deleted is not overwritten by the restored old one", () =>
  scenario(async (c) => {
    await c.write(c.aliceVault, c.aliceSync, "a.md", "old");
    await c.write(c.aliceVault, c.aliceSync, "b.md", "other");
    await c.bobSync.syncAll();
    await c.aliceVault.delete(c.aliceVault.getAbstractFileByPath("a.md"));
    const remove = c.aliceGraph.deleteItemWithETag.bind(c.aliceGraph);
    c.aliceGraph.deleteItemWithETag = async (...args) => {
      c.aliceGraph.deleteItemWithETag = remove;
      await c.write(c.bobVault, c.bobSync, "a.md", "old, changed by bob"); // after alice's pull
      return remove(...args);
    };
    const original = c.aliceGraph.downloadFileText.bind(c.aliceGraph);
    c.aliceGraph.downloadFileText = async (...args) => {
      const remote = await original(...args);
      c.aliceGraph.downloadFileText = original;
      await c.aliceVault.create("a.md", "new note"); // typed while the old one is being fetched
      return remote;
    };
    await c.aliceSync.syncAll();
    await c.settle();
    for (const all of [contents(c.aliceVault), contents(c.bobVault), await c.server()]) {
      assert.match(Object.values(all).join("\n"), /new note/);
      assert.match(Object.values(all).join("\n"), /changed by bob/);
    }
  }));
