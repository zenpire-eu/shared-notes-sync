// Random work by two people and in SharePoint. Afterwards both devices and the server must be
// equal, and every line that nobody deleted must still exist.
// RUNS=500 node --test test/random.test.mjs   for a longer run; SEED=n RUNS=1 repeats one case.
import test from "node:test";
import assert from "node:assert/strict";
import { MockVault, loadSyncModules, setupTwoCollaborators } from "./two-vaults.mjs";

function random(seed) {
  let x = seed * 2654435761 + 1;
  return (n) => {
    x = (Math.imul(x ^ (x >>> 15), 2246822519) + 0x9e3779b9) | 0;
    return ((x ^ (x >>> 13)) >>> 0) % n;
  };
}

async function runCase(seed, steps, log) {
  const rnd = random(seed);
  const pick = (list) => list[rnd(list.length)];
  const c = await setupTwoCollaborators();
  const people = [
    { name: "alice", vault: c.aliceVault, sync: c.aliceSync },
    { name: "bob", vault: c.bobVault, sync: c.bobSync },
  ];
  for (const p of people) {
    p.vault.process = async (file, fn) => p.vault.modify(file, fn(p.vault.files.get(file.path).content));
  }
  const alive = new Set();
  const forget = (content) => (content.match(/L\d+/g) ?? []).forEach((l) => alive.delete(l));
  let line = 0;
  const pending = [];
  const live = (promise) => pending.push(promise.catch((e) => log(`  live: ${e.message}`)));
  const newPath = () => pick(["", "", "A/", "B/", "A/C/"]) + `n${rnd(8)}.md`;
  const drive = () => c.mockGraph.drives.get(c.target.driveId);
  const insideVault = (item) => {
    for (let i = item; i; i = drive().items.get(i.parentReference?.id)) {
      if (i.deleted) return false;
      if (i.id === c.target.rootItemId) return true;
    }
    return false;
  };

  const checkUnique = (when) => {
    for (const p of people) {
      const ids = [...Object.values(p.sync.store.files).map((f) => f.itemId), ...Object.values(p.sync.store.folders)];
      const twice = ids.find((id, n) => ids.indexOf(id) !== n);
      if (twice) throw new Error(`seed ${seed}: ${p.name} tracks ${twice} twice ${when}`);
    }
  };

  try {
    for (let i = 0; i < steps; i++) {
      checkUnique(`before step ${i}`);
      const who = pick(people);
      const files = [...who.vault.files.keys()];
      const op = rnd(12);
      if (op <= 1 || files.length === 0) {
        const path = newPath();
        if (who.vault.files.has(path)) continue;
        const id = `L${++line}`;
        alive.add(id);
        log(`${who.name} create ${path} ${id}`);
        await who.vault.create(path, `${id}\n`);
        if (rnd(2)) live(who.sync.pushPath(path));
      } else if (op <= 4) {
        const path = pick(files);
        const id = `L${++line}`;
        alive.add(id);
        const old = who.vault.files.get(path).content;
        log(`${who.name} edit ${path} ${id}`);
        await who.vault.create(path, rnd(2) ? `${old}${id}\n` : `${id}\n${old}`);
        if (rnd(2)) live(who.sync.pushPath(path));
      } else if (op === 5) {
        const path = pick(files);
        log(`${who.name} delete ${path}`);
        forget(who.vault.files.get(path).content);
        await who.vault.delete({ path });
      } else if (op === 6) {
        const path = pick(files);
        const target = newPath();
        if (who.vault.files.has(target)) continue;
        log(`${who.name} rename ${path} -> ${target}`);
        const file = who.vault.getAbstractFileByPath(path);
        await who.vault.rename(file, target);
        live(who.sync.renameLocalPath(path, file));
      } else if (op === 7) {
        const folder = who.vault.getAbstractFileByPath(pick(["A", "B", "A/C"]));
        const target = `F${rnd(3)}`;
        if (!folder || who.vault.folders.has(target)) continue;
        const from = folder.path;
        log(`${who.name} rename folder ${from} -> ${target}`);
        await who.vault.rename(folder, target);
        live(who.sync.renameLocalPath(from, who.vault.getAbstractFileByPath(target)));
      } else if (op === 8) {
        const items = [...drive().items.values()].filter(
          (x) => x.id !== c.target.rootItemId && x.name !== ".obsidian" && insideVault(x)
        );
        if (!items.length) continue;
        const item = pick(items);
        const name = item.folder ? `F${rnd(3)}` : `n${rnd(8)}.md`;
        log(`SharePoint rename ${item.name} -> ${name}`);
        live(c.aliceGraph.moveItem(c.target.driveId, item.id, item.parentReference.id, name));
      } else {
        log(`${who.name} sync`);
        const p = who.sync.syncAll();
        if (rnd(2)) await p;
        else live(p);
      }
    }
    await Promise.all(pending);
    for (let i = 0; i < 5; i++) for (const p of people) {
      const { heldDeletions } = await p.sync.syncAll();
      if (heldDeletions) await p.sync.resolveHeldDeletions("delete"); // somebody did delete all notes
      checkUnique(`at the end`);
    }

    const { CollaborativeSyncEngine } = await loadSyncModules();
    const fresh = new MockVault();
    await new CollaborativeSyncEngine(fresh, c.aliceGraph, c.target, { files: {} }, async () => {}).syncAll();
    const dump = (v) => Object.fromEntries([...v.files].map(([k, x]) => [k, x.content]).sort());
    assert.deepEqual(dump(c.aliceVault), dump(fresh), `seed ${seed}: alice differs from the server`);
    assert.deepEqual(dump(c.bobVault), dump(fresh), `seed ${seed}: bob differs from the server`);
    const all = Object.values(dump(fresh)).join("\n");
    for (const id of alive) assert.ok(new RegExp(`\\b${id}\\b`).test(all), `seed ${seed}: ${id} was lost`);
    for (const p of people) assert.deepEqual(p.sync.getProblems(), {}, `seed ${seed}`);
  } catch (err) {
    const items = [...drive().items.values()].filter((x) => !x.deleted);
    const nameOf = new Map(items.map((x) => [x.id, x.name]));
    log(`server: ${items.map((x) => `${x.id.slice(-4)} ${x.name} in ${nameOf.get(x.parentReference?.id)}`).join("; ")}`);
    for (const p of people) {
      const store = p.sync.store;
      const short = (o, f) => Object.entries(o).map(([k, v]) => `${k}=${f(v).slice(-4)}`).join(" ");
      log(`${p.name}: folders ${short(store.folders, (v) => v)} | files ${short(store.files, (v) => v.itemId)} | moves ${Object.keys(store.pendingMoves)} | retry ${Object.keys(store.retry)}`);
    }
    throw err;
  } finally {
    await c.mockGraph.stop();
  }
}

test("Random work by two people loses nothing", async () => {
  const runs = Number(process.env.RUNS ?? 60);
  const first = Number(process.env.SEED ?? 1);
  const failures = [];
  const quiet = { warn: console.warn, error: console.error, info: console.info };
  if (!process.env.VERBOSE) console.warn = console.error = console.info = () => {};
  for (let seed = first; seed < first + runs; seed++) {
    const lines = [];
    await runCase(seed, 40, (l) => lines.push(l)).catch((err) => failures.push({ seed, err, lines }));
  }
  Object.assign(console, quiet);
  if (failures.length) {
    for (const f of failures) console.log(`#${f.seed} ${f.err.message.split("\n")[0]}`);
    const { seed, err, lines } = failures[0];
    console.log(`${failures.length} of ${runs} failed (${failures.slice(0, 20).map((f) => f.seed)}). Seed ${seed}:\n${lines.join("\n")}\n${err.message}`);
    throw err;
  }
});
