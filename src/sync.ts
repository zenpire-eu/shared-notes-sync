import { TFile, TFolder, Vault } from "obsidian";
import { diff3Merge } from "node-diff3";
import { DeltaDriveItem, GraphHttpError, GraphVaultClient, RemoteVaultTarget } from "./graph";
import { SyncLogger, defaultLogger } from "./logger";

export interface SyncFileState {
  itemId: string;
  eTag: string;
  /** Last synced base text used for 3-way merge when concurrent edits occur (empty for binary files) */
  baseText: string;
  isBinary?: boolean;
  /** Fast hex digest + byte length for binary attachments */
  binaryHash?: string;
  lastSyncedMtime: number;
  lastModifiedBy?: string;
}

export interface SyncStore {
  deltaLink?: string;
  files: Record<string, SyncFileState>;
  /** Tracks remote folder relative paths -> itemId for folder deletion handling */
  folders?: Record<string, string>;
  /** Items renamed or moved locally whose new location is not on the server yet */
  pendingMoves?: Record<string, true>;
  /** Notes deleted here whose name was then given to another note; still to be deleted remotely (id -> eTag) */
  replaced?: Record<string, string>;
  /** Remote changes that could not be applied locally and are tried again */
  retry?: Record<string, DeltaDriveItem>;
}

export interface SyncSummary {
  pulled: number;
  pushed: number;
  deleted?: number;
  merged: number;
  conflicts: number;
  /** Files that could not be synced */
  failed?: number;
  /** Local deletions that wait for confirmation because there are unusually many */
  heldDeletions?: number;
}

export interface SyncHooks {
  /** Called when unusually many files are missing locally. Nothing is deleted remotely until resolveHeldDeletions(). */
  onHeldDeletions?: (missing: number, tracked: number) => void;
  /** Saves unsaved text of open editors for this path. */
  flushEditors?: (path: string) => Promise<void>;
  /** Work of a previous engine on the same vault that must finish first. */
  after?: Promise<void>;
}

type PullStats = { pulled: number; merged: number; conflicts: number };
type PushStats = { pushed: number; merged: number; conflicts: number };

/** Something was renamed or deleted, here or remotely, while it was being synced. The next sync handles that. */
class LocalFileGone extends Error {}

const NOTHING_PUSHED: PushStats = { pushed: 0, merged: 0, conflicts: 0 };

/** A file the server refused is tried again after this time, or at once when it is edited. */
const PUSH_RETRY_MS = 5 * 60 * 1000;

function depth(path: string): number {
  return path.split("/").length;
}

function parentOf(path: string): string {
  const slash = path.lastIndexOf("/");
  return slash === -1 ? "" : path.slice(0, slash);
}

function sameIgnoringCase(a: string, b: string): boolean {
  return a.toLowerCase() === b.toLowerCase();
}

/** More deletions at once than a person usually makes by hand. */
export function isMassDeletion(missing: number, tracked: number): boolean {
  if (missing >= 50) return true;
  if (missing >= 10 && missing >= tracked * 0.25) return true;
  return missing >= 3 && missing === tracked;
}

function textState(itemId: string, eTag: string, text: string, author?: string): SyncFileState {
  return { itemId, eTag, baseText: text, lastSyncedMtime: Date.now(), lastModifiedBy: author };
}

function binaryState(itemId: string, eTag: string, hash: string, author?: string): SyncFileState {
  return {
    itemId,
    eTag,
    baseText: "",
    isBinary: true,
    binaryHash: hash,
    lastSyncedMtime: Date.now(),
    lastModifiedBy: author,
  };
}

const TEXT_EXTENSIONS = new Set([
  "md",
  "canvas",
  "txt",
  "json",
  "csv",
  "yaml",
  "yml",
  "xml",
  "svg",
  "html",
  "css",
  "js",
  "ts",
]);

export function isTextPath(relPath: string): boolean {
  const name = relPath.split("/").pop() || "";
  const dotIdx = name.lastIndexOf(".");
  if (dotIdx === -1) return true;
  const ext = name.slice(dotIdx + 1).toLowerCase();
  return TEXT_EXTENSIONS.has(ext);
}

const FALLBACK_CONFIG_DIR = ["", "obsidian"].join(".");

export function isIgnoredVaultPath(
  relPath: string,
  syncObsidianConfig = false,
  configDir = FALLBACK_CONFIG_DIR
): boolean {
  const normalized = relPath.replace(/^\/+/, "");
  if (!normalized) return true;
  if (
    normalized === ".DS_Store" ||
    normalized.endsWith("/.DS_Store") ||
    normalized === ".git" ||
    normalized.startsWith(".git/") ||
    normalized === ".trash" ||
    normalized.startsWith(".trash/")
  ) {
    return true;
  }

  const cleanConfigDir = (configDir || FALLBACK_CONFIG_DIR).replace(/^\/+|\/+$/g, "");
  if (
    normalized === cleanConfigDir ||
    normalized.startsWith(`${cleanConfigDir}/`)
  ) {
    if (!syncObsidianConfig) {
      return true;
    }
    const subPath = normalized.slice(cleanConfigDir.length).replace(/^\/+/, "");
    // Never sync personal Entra ID tokens/sync state or per-user workspace layout
    if (
      subPath === "workspace.json" ||
      subPath === "workspace-mobile.json" ||
      /^plugins\/(entra-sharepoint-sync|obsidian-entra-sync|shared-notes-sync)\/(data\.json|sync-state)/.test(subPath)
    ) {
      return true;
    }
    return false;
  }

  return false;
}

export function hashBinaryBuffer(buf: ArrayBuffer): string {
  const bytes = new Uint8Array(buf);
  let h1 = 0x811c9dc5;
  let h2 = 0x01000193;
  for (let i = 0; i < bytes.length; i++) {
    h1 ^= bytes[i];
    h1 = Math.imul(h1, 0x01000193);
    h2 ^= bytes[i] + (i & 0xff);
    h2 = Math.imul(h2, 0x85ebca6b);
  }
  return `${bytes.byteLength}:${(h1 >>> 0).toString(16).padStart(8, "0")}${(h2 >>> 0)
    .toString(16)
    .padStart(8, "0")}`;
}

export class CollaborativeSyncEngine {
  private isSyncing = false;
  private suppressModifyForPaths = new Set<string>();
  private suppressDeleteForPaths = new Set<string>();
  private suppressRenameForPaths = new Set<string>();
  private queue: Promise<void> = Promise.resolve();
  private problems: Record<string, string> = {};
  private pushFailedAt = new Map<string, number>();
  private transientFailures = 0;
  /** True while a full sync pushes, i.e. when the remote state is known */
  private justPulled = false;
  private massDeletionApproved = false;
  private conflictCounter = 0;
  /** A new file whose upload is running. It has no state yet, so a rename is noted here. */
  private creating?: { path: string; renamed: boolean };
  /** Something had to be set aside: compare with a complete listing next time */
  private listAgain = false;
  private realRootId?: string;
  private onHeldDeletions?: SyncHooks["onHeldDeletions"];
  private flushEditors?: SyncHooks["flushEditors"];

  constructor(
    private vault: Vault,
    private graph: GraphVaultClient,
    private target: RemoteVaultTarget,
    private store: SyncStore,
    private saveStore: () => Promise<void>,
    private onStatusChange?: (statusText: string) => void,
    private logger: SyncLogger = defaultLogger,
    private shouldSyncObsidianConfig: () => boolean = () => true,
    hooks: SyncHooks = {}
  ) {
    this.store.folders ??= {};
    this.store.pendingMoves ??= {};
    this.store.retry ??= {};
    this.store.replaced ??= {};
    this.onHeldDeletions = hooks.onHeldDeletions;
    this.flushEditors = hooks.flushEditors;
    if (hooks.after) this.queue = hooks.after;
  }

  private getConfigDir(): string {
    return (this.vault.configDir || FALLBACK_CONFIG_DIR).replace(/^\/+|\/+$/g, "");
  }

  private isConfigDirPath(relPath: string): boolean {
    const normalized = relPath.replace(/^\/+/, "");
    const cfg = this.getConfigDir();
    return normalized === cfg || normalized.startsWith(`${cfg}/`);
  }

  private isIgnored(relPath: string): boolean {
    return isIgnoredVaultPath(
      relPath,
      this.shouldSyncObsidianConfig(),
      this.getConfigDir()
    );
  }

  isPathSuppressed(path: string): boolean {
    return this.suppressModifyForPaths.has(path);
  }

  isDeleteSuppressed(path: string): boolean {
    return this.suppressDeleteForPaths.has(path);
  }

  private getSyncableVaultFiles(): TFile[] {
    const allFiles: TFile[] =
      typeof (this.vault as unknown as { getFiles?: () => TFile[] }).getFiles ===
      "function"
        ? (this.vault as unknown as { getFiles: () => TFile[] }).getFiles()
        : this.vault.getMarkdownFiles();
    return allFiles.filter(
      (f) => !this.isConfigDirPath(f.path) && !this.isIgnored(f.path)
    );
  }

  /**
   * Lists all syncable files inside `.obsidian/` via `vault.adapter.list()`.
   */
  private async listSyncableConfigFiles(): Promise<string[]> {
    if (!this.shouldSyncObsidianConfig()) {
      return [];
    }
    const cfgDir = this.getConfigDir();
    const adapter = (this.vault as unknown as {
      adapter?: {
        exists?: (p: string) => Promise<boolean>;
        list?: (p: string) => Promise<{ files: string[]; folders: string[] }>;
      };
    }).adapter;

    if (!adapter || typeof adapter.list !== "function") {
      return [];
    }

    const result: string[] = [];
    const queue: string[] = [cfgDir];
    const visited = new Set<string>();

    while (queue.length > 0) {
      const currentDir = queue.shift()!;
      if (visited.has(currentDir)) continue;
      visited.add(currentDir);

      try {
        if (typeof adapter.exists === "function") {
          const exists = await adapter.exists(currentDir);
          if (!exists) continue;
        }
        const listed = await adapter.list(currentDir);
        for (const f of listed.files || []) {
          const norm = f.replace(/^\/+/, "");
          if (!this.isIgnored(norm)) {
            result.push(norm);
          }
        }
        for (const sub of listed.folders || []) {
          const normSub = sub.replace(/^\/+/, "");
          if (!this.isIgnored(normSub)) {
            queue.push(normSub);
          }
        }
      } catch {
        // Ignore unreadable config subdirectories
      }
    }

    return result;
  }

  private async localPathExists(relPath: string): Promise<boolean> {
    if (this.vault.getAbstractFileByPath(relPath)) {
      return true;
    }
    const adapter = (this.vault as unknown as {
      adapter?: { exists?: (p: string) => Promise<boolean> };
    }).adapter;
    if (adapter && typeof adapter.exists === "function") {
      return await adapter.exists(relPath);
    }
    return false;
  }

  /** Runs sync operations strictly one after another, so that they never see half-finished state. */
  private exclusive<T>(fn: () => Promise<T>): Promise<T> {
    const run = this.queue.then(fn, fn);
    this.queue = run.then(
      () => undefined,
      () => undefined
    );
    return run;
  }

  get isBusy(): boolean {
    return this.isSyncing;
  }

  /** Resolves when all work requested so far is done. */
  idle(): Promise<void> {
    return this.queue;
  }

  /** Paths of notes that could not be synced, with the reason. */
  getProblems(): Record<string, string> {
    return { ...this.problems };
  }

  /**
   * Full bidirectional sync:
   * 1. Send local renames, so that the server knows items under their new names.
   * 2. Pull remote changes (new/updated/renamed/deleted files & folders).
   * 3. Delete remotely what was deleted locally, unless unusually many files are missing.
   * 4. Push new and modified local files.
   * A single file that fails is reported and retried later; it does not stop the others.
   */
  async syncAll(): Promise<SyncSummary> {
    if (this.isSyncing) {
      return { pulled: 0, pushed: 0, deleted: 0, merged: 0, conflicts: 0 };
    }
    this.isSyncing = true;
    return this.exclusive(() => this.syncAllUnlocked()).finally(() => {
      this.isSyncing = false;
    });
  }

  private async syncAllUnlocked(): Promise<SyncSummary> {
    this.onStatusChange?.("Syncing...");
    this.transientFailures = 0;
    const summary: SyncSummary = {
      pulled: 0,
      pushed: 0,
      deleted: 0,
      merged: 0,
      conflicts: 0,
    };
    try {
      await this.flushMoves();

      const pullStats = await this.pullUnlocked();
      summary.pulled += pullStats.pulled;
      summary.merged += pullStats.merged;
      summary.conflicts += pullStats.conflicts;

      await this.reconcileLocalDeletions(summary);

      const paths = [
        ...this.getSyncableVaultFiles().map((f) => f.path),
        ...(await this.listSyncableConfigFiles()),
      ];
      this.justPulled = true;
      for (const path of paths) {
        const failedAt = this.pushFailedAt.get(path);
        if (failedAt !== undefined && Date.now() - failedAt < PUSH_RETRY_MS) continue;
        const stats = await this.isolated(path, () => this.pushPathUnlocked(path));
        if (!stats) {
          if (path in this.problems) this.pushFailedAt.set(path, Date.now());
          continue;
        }
        summary.pushed += stats.pushed;
        summary.merged += stats.merged;
        summary.conflicts += stats.conflicts;
      }

      for (const path of Object.keys(this.problems)) {
        const isRetry = Object.values(this.store.retry ?? {}).some(
          (item) => this.retryLabel(item) === path
        );
        if (!isRetry && !(await this.localPathExists(path))) {
          delete this.problems[path];
          this.pushFailedAt.delete(path);
        }
      }
      summary.failed = Object.keys(this.problems).length;

      this.logger.info("Completed syncAll", summary);
      const notes: string[] = [`Synced (${new Date().toLocaleTimeString()})`];
      if (summary.failed) notes.push(`${summary.failed} not synced`);
      if (summary.heldDeletions) notes.push(`${summary.heldDeletions} deletions waiting`);
      this.onStatusChange?.(notes.join(", "));
      return summary;
    } catch (err) {
      this.logger.error("syncAll failed", String(err));
      this.onStatusChange?.("Sync Error");
      throw err;
    } finally {
      this.justPulled = false;
    }
  }

  /**
   * Runs one file's work. Returns undefined if it failed for a reason that concerns this file only.
   * Problems that concern everything (offline, signed out, server overloaded) are passed on.
   */
  private async isolated<T>(label: string, fn: () => Promise<T>): Promise<T | undefined> {
    try {
      const result = await fn();
      this.transientFailures = 0;
      delete this.problems[label];
      this.pushFailedAt.delete(label);
      return result;
    } catch (err) {
      if (err instanceof LocalFileGone) return undefined;
      const status = err instanceof GraphHttpError ? err.status : undefined;
      if (status === 0 || status === 401) throw err;
      if (status === 429 || status === 507 || (status !== undefined && status >= 500)) {
        this.transientFailures++;
        if (status === 429 || status === 507 || this.transientFailures >= 3) throw err;
      }
      this.logger.error(`'${label}' was not synced`, String(err));
      this.problems[label] = String(err);
      return undefined;
    }
  }

  // ---------------------------------------------------------------------------
  // Local deletions
  // ---------------------------------------------------------------------------

  private async reconcileLocalDeletions(summary: SyncSummary): Promise<void> {
    const missing: string[] = [];
    let tracked = 0;
    for (const path of Object.keys(this.store.files)) {
      if (this.isIgnored(path)) continue;
      tracked++;
      if (!(await this.localPathExists(path))) missing.push(path);
    }

    if (isMassDeletion(missing.length, tracked) && !this.massDeletionApproved) {
      summary.heldDeletions = missing.length;
      this.logger.warn(
        `${missing.length} of ${tracked} synced files are missing locally; nothing is deleted remotely until this is confirmed`
      );
      this.onHeldDeletions?.(missing.length, tracked);
      return;
    }
    this.massDeletionApproved = false;

    for (const path of missing) {
      const state = this.store.files[path];
      if (!state || (await this.localPathExists(path)) || this.store.files[path] !== state) continue;
      const preserved = await this.isolated(path, () =>
        this.deleteRemoteFileSafely(path, state)
      );
      if (preserved === undefined) continue;
      if (preserved) {
        summary.conflicts++;
      } else {
        this.forget(path, state);
        summary.deleted = (summary.deleted || 0) + 1;
      }
    }

    const folders = this.store.folders!;
    const missingFolders: string[] = [];
    for (const path of Object.keys(folders)) {
      if (!this.isIgnored(path) && !(await this.localPathExists(path))) {
        missingFolders.push(path);
      }
    }
    missingFolders.sort((a, b) => depth(b) - depth(a));
    for (const path of missingFolders) {
      const id = folders[path];
      if (!id) continue;
      await this.isolated(path, () => this.removeRemoteFolderIfEmpty(path, id));
    }
    if (missing.length || missingFolders.length) await this.saveStore();
  }

  /** The person's answer after unusually many files went missing. */
  async resolveHeldDeletions(answer: "delete" | "restore"): Promise<SyncSummary> {
    await this.exclusive(async () => {
      if (answer === "delete") {
        this.massDeletionApproved = true;
        return;
      }
      for (const path of Object.keys(this.store.files)) {
        if (!this.isIgnored(path) && !(await this.localPathExists(path))) {
          delete this.store.files[path];
        }
      }
      for (const path of Object.keys(this.store.folders!)) {
        if (!(await this.localPathExists(path))) delete this.store.folders![path];
      }
      this.store.deltaLink = undefined; // read the whole vault again
      await this.saveStore();
    });
    return this.syncAll();
  }

  /** Never deletes a folder that still holds something, e.g. a colleague's note we have not seen yet. */
  private async removeRemoteFolderIfEmpty(path: string, id: string): Promise<boolean> {
    if (!(await this.deleteRemoteFolderIfEmpty(id))) {
      this.logger.warn(`Folder '${path}' is kept remotely: it still has content`);
      delete this.store.folders![path];
      // Items in it may be unknown here; read the whole vault again so that they appear.
      this.store.deltaLink = undefined;
      return false;
    }
    delete this.store.folders![path];
    return true;
  }

  private async deleteRemoteFolderIfEmpty(id: string): Promise<boolean> {
    // The eTag was read before the content: if something is added in between, the deletion is refused.
    const folder = await this.graph.getItemById(this.target.driveId, id);
    if (!folder) return true;
    const children = await this.graph.listChildren(this.target.driveId, id);
    if (children.length > 0) return false;
    const res = await this.graph.deleteItemWithETag(this.target.driveId, id, folder.eTag);
    return !res.conflict;
  }

  async deleteLocalPath(relPath: string, isFolder = false): Promise<number> {
    if (this.suppressDeleteForPaths.has(relPath) || this.isIgnored(relPath)) return 0;
    return this.exclusive(() => this.deleteLocalPathUnlocked(relPath, isFolder));
  }

  private async deleteLocalPathUnlocked(relPath: string, isFolder: boolean): Promise<number> {
    let deleted = 0;
    const prefix = `${relPath}/`;
    for (const [path, state] of Object.entries({ ...this.store.files })) {
      if (path !== relPath && !(isFolder && path.startsWith(prefix))) continue;
      if (!(await this.deleteRemoteFileSafely(path, state))) {
        this.forget(path, state);
        deleted++;
      }
    }
    if (isFolder) {
      const folders = Object.keys(this.store.folders!)
        .filter((p) => p === relPath || p.startsWith(prefix))
        .sort((a, b) => depth(b) - depth(a));
      for (const path of folders) {
        if (await this.removeRemoteFolderIfEmpty(path, this.store.folders![path])) deleted++;
      }
    }
    await this.saveStore();
    return deleted;
  }

  /**
   * Deletes a tracked remote file if it is unchanged since our last sync.
   * If a collaborator changed it, their version is restored locally and true is returned.
   */
  private async deleteRemoteFileSafely(
    relPath: string,
    state: SyncFileState
  ): Promise<boolean> {
    delete this.store.pendingMoves![state.itemId];
    const first = await this.graph.deleteItemWithETag(
      this.target.driveId,
      state.itemId,
      state.eTag || undefined
    );
    if (!first.conflict) return false;

    // Renamed here in the meantime, not deleted.
    const renamed = () => this.currentPath(state.itemId, relPath) !== relPath;

    // The eTag also changes with metadata; compare the content.
    if (state.isBinary || !isTextPath(relPath)) {
      const remote = await this.graph.downloadFileBinary(this.target.driveId, state.itemId);
      const remoteHash = hashBinaryBuffer(remote.data);
      if (state.binaryHash === remoteHash) {
        const second = await this.graph.deleteItemWithETag(
          this.target.driveId,
          state.itemId,
          remote.eTag || undefined
        );
        if (!second.conflict) return false;
      }
      if (renamed()) return true;
      await this.ensureParentFolders(relPath);
      await this.writeBinaryByPathSuppressed(relPath, remote.data, true);
      this.track(relPath, binaryState(state.itemId, remote.eTag, remoteHash, remote.lastModifiedBy));
    } else {
      const remote = await this.graph.downloadFileText(this.target.driveId, state.itemId);
      if (remote.text === state.baseText) {
        const second = await this.graph.deleteItemWithETag(
          this.target.driveId,
          state.itemId,
          remote.eTag || undefined
        );
        if (!second.conflict) return false;
      }
      if (renamed()) return true;
      await this.ensureParentFolders(relPath);
      await this.writeTextByPathSuppressed(relPath, remote.text, true);
      this.track(relPath, textState(state.itemId, remote.eTag, remote.text, remote.lastModifiedBy));
    }
    this.logger.warn(`'${relPath}' was deleted here but changed remotely: remote version restored`);
    return true;
  }

  // ---------------------------------------------------------------------------
  // Local renames and moves
  // ---------------------------------------------------------------------------

  /**
   * Handle a local file or folder rename/move in Obsidian. The remote item is moved, not
   * deleted and uploaded again, so it keeps its version history.
   */
  async renameLocalPath(oldPath: string, newAbstract: TFile | TFolder): Promise<void> {
    const isFolder = newAbstract instanceof TFolder;
    const newPath = newAbstract.path;
    if (this.isIgnored(newPath)) {
      if (!this.isIgnored(oldPath)) {
        await this.exclusive(() => this.deleteLocalPathUnlocked(oldPath, isFolder));
      }
      return;
    }
    // Before any waiting: a sync in progress must not take the old path for a deletion.
    if (!this.isIgnored(oldPath)) this.trackLocalRename(oldPath, newPath, isFolder);

    await this.exclusive(async () => {
      await this.flushMoves();
      const prefix = `${newPath}/`;
      const paths = isFolder
        ? this.getSyncableVaultFiles().map((f) => f.path).filter((p) => p.startsWith(prefix))
        : [newPath];
      for (const path of paths) await this.pushQuietly(path);
      await this.saveStore();
    });
  }

  private trackLocalRename(oldPath: string, newPath: string, isFolder: boolean): void {
    const creating = this.creating;
    if (creating && creating.path === oldPath) {
      creating.path = newPath;
      creating.renamed = true;
    } else if (creating && isFolder && creating.path.startsWith(`${oldPath}/`)) {
      creating.path = newPath + creating.path.slice(oldPath.length);
      creating.renamed = true;
    }
    const pending = this.store.pendingMoves!;
    if (!isFolder) {
      const state = this.store.files[oldPath];
      if (!state) return;
      delete this.store.files[oldPath];
      this.noteReplaced(newPath);
      this.store.files[newPath] = state;
      pending[state.itemId] = true;
      return;
    }
    const folderId = this.store.folders![oldPath];
    if (this.store.folders![newPath]) this.listAgain = true;
    for (const path of Object.keys(this.store.files)) {
      if (path.startsWith(`${oldPath}/`)) this.noteReplaced(newPath + path.slice(oldPath.length));
    }
    const moved = this.rekeyFolder(oldPath, newPath);
    if (folderId) {
      pending[folderId] = true;
    } else {
      for (const path of moved) pending[this.store.files[path].itemId] = true;
    }
  }

  /** A tracked note at this path must have been deleted here before another one could take its name. */
  private noteReplaced(path: string): void {
    const state = this.store.files[path];
    if (!state) return;
    this.store.replaced![state.itemId] = state.eTag;
    delete this.store.pendingMoves![state.itemId];
    delete this.store.files[path];
  }

  /** Tracks a note at a path. Should another note have been there, the next sync reads the whole list to find it again. */
  private track(path: string, state: SyncFileState): void {
    const other = this.store.files[path];
    if (other && other.itemId !== state.itemId) {
      delete this.store.pendingMoves![other.itemId];
      this.listAgain = true;
    }
    this.store.files[path] = state;
  }

  /** A note was moved here by the person while a remote change was prepared: start over with the next sync. */
  private ensureUnchanged(path: string, state: SyncFileState | undefined): void {
    if (this.store.files[path] !== state) throw new LocalFileGone(path);
  }

  /** Stops tracking a deleted note, unless its path was given to another note in the meantime. */
  private forget(path: string, state: SyncFileState): void {
    if (this.store.files[path] === state) delete this.store.files[path];
  }

  /** Changes the tracked paths below a folder. Returns the new paths of its files. */
  private rekeyFolder(oldPath: string, newPath: string): string[] {
    const prefix = `${oldPath}/`;
    const moved: string[] = [];
    for (const [path, state] of Object.entries({ ...this.store.files })) {
      if (!path.startsWith(prefix)) continue;
      const target = `${newPath}/${path.slice(prefix.length)}`;
      delete this.store.files[path];
      this.store.files[target] = state;
      moved.push(target);
    }
    const folders = this.store.folders!;
    for (const [path, id] of Object.entries({ ...folders })) {
      if (path !== oldPath && !path.startsWith(prefix)) continue;
      delete folders[path];
      folders[path === oldPath ? newPath : `${newPath}/${path.slice(prefix.length)}`] = id;
    }
    return moved;
  }

  private async flushMoves(): Promise<void> {
    for (const [id, eTag] of Object.entries({ ...this.store.replaced })) {
      await this.isolated(id, async () => {
        const res = await this.graph.deleteItemWithETag(this.target.driveId, id, eTag || undefined);
        if (res.conflict) this.listAgain = true; // changed by a colleague: it comes back
        delete this.store.replaced![id];
      });
    }
    const pending = this.store.pendingMoves!;
    const work = Object.keys(pending);
    if (work.length === 0) return;
    const emptied: string[] = [];

    while (work.length > 0) {
      const id = work.shift()!;
      const filePath = this.findTrackedFilePathByItemId(id);
      const folderPath = filePath ? undefined : this.findTrackedFolderPathByItemId(id);
      const path = filePath ?? folderPath;
      if (!path) {
        delete pending[id];
        continue;
      }
      // Taken off the list first: a further rename during the request puts it back.
      delete pending[id];
      const done = await this.isolated(path, async () => {
        const parentId = await this.ensureRemoteFolder(parentOf(path));
        const name = path.slice(path.lastIndexOf("/") + 1);
        const state = filePath ? this.store.files[filePath] : undefined;
        let res = await this.graph.moveItem(this.target.driveId, id, parentId, name, state?.eTag);
        if (res.status === 412) {
          // Changed remotely as well. Move it, but keep the old eTag so that the change is still noticed.
          res = await this.graph.moveItem(this.target.driveId, id, parentId, name);
        } else if (state && res.item?.eTag) {
          state.eTag = res.item.eTag;
        }

        const filePathNow = this.findTrackedFilePathByItemId(id);
        const folderPathNow = this.findTrackedFolderPathByItemId(id);
        if (res.status === 409) {
          // The new name is taken remotely.
          if (filePathNow && state) {
            delete this.store.files[filePathNow]; // is merged with the existing note on the next push
            const removed = await this.graph.deleteItemWithETag(this.target.driveId, id, state.eTag || undefined);
            if (removed.conflict) this.listAgain = true;
          } else if (folderPathNow) {
            const split = this.splitPendingFolder(folderPathNow);
            work.push(...split.fileIds);
            emptied.push(...split.folderIds);
          }
        } else if (res.status === 404) {
          if (filePathNow) delete this.store.files[filePathNow];
          else if (folderPathNow) delete this.store.folders![folderPathNow];
        }
        return true;
      }).catch((err) => {
        pending[id] = true;
        throw err;
      });
      if (!done) pending[id] = true;
    }

    for (const id of emptied.reverse()) {
      await this.isolated(id, async () => {
        if (!(await this.deleteRemoteFolderIfEmpty(id))) this.listAgain = true;
      });
    }
    await this.saveStore();
  }

  /** The new name of a renamed folder is taken remotely: its files are moved there one by one instead. */
  private splitPendingFolder(folderPath: string): { fileIds: string[]; folderIds: string[] } {
    this.listAgain = true; // the folders keep their remote place, so read again what is in them
    const prefix = `${folderPath}/`;
    const fileIds: string[] = [];
    const folderIds: string[] = [];
    for (const [path, state] of Object.entries(this.store.files)) {
      if (!path.startsWith(prefix)) continue;
      this.store.pendingMoves![state.itemId] = true;
      fileIds.push(state.itemId);
    }
    for (const [path, id] of Object.entries({ ...this.store.folders })) {
      if (path !== folderPath && !path.startsWith(prefix)) continue;
      folderIds.push(id);
      delete this.store.folders![path];
      delete this.store.pendingMoves![id];
    }
    return { fileIds, folderIds };
  }

  /** Returns the item id of a remote folder and creates the folder if necessary. */
  private async ensureRemoteFolder(path: string): Promise<string> {
    if (!path) {
      if (this.target.rootItemId !== "root") return this.target.rootItemId;
      if (!this.realRootId) {
        // Microsoft does not accept the alias "root" as a parent.
        const root = await this.graph.getItemById(this.target.driveId, "root");
        this.realRootId = root?.id ?? "root";
      }
      return this.realRootId;
    }
    const known = this.store.folders![path];
    if (known) return known;
    const parentId = await this.ensureRemoteFolder(parentOf(path));
    const name = path.slice(path.lastIndexOf("/") + 1);
    const find = () => this.graph.getItemByPath({ ...this.target, rootItemId: parentId }, name);
    const folder =
      (await find()) ??
      (await this.graph.createFolder(this.target.driveId, parentId, name).catch(async (err) => {
        // Somebody may have created it at the same moment.
        const now = err instanceof GraphHttpError && err.status === 409 ? await find() : null;
        if (!now) throw err;
        return now;
      }));
    const elsewhere = this.findTrackedFolderPathByItemId(folder.id);
    if (elsewhere && elsewhere !== path) throw new LocalFileGone(elsewhere);
    const parent = parentOf(path);
    if (parent && this.store.folders![parent] !== parentId) throw new LocalFileGone(path);
    this.store.folders![path] = folder.id;
    return folder.id;
  }

  /**
   * Creates a remote file and records it, or returns the one that already has this name.
   * The parent folder is addressed by id: it may have been renamed remotely without our knowledge.
   */
  private async createRemoteFile(
    relPath: string,
    checkFirst: boolean,
    toState: (item: DeltaDriveItem) => SyncFileState,
    upload: (folder: RemoteVaultTarget, name: string) => Promise<{ status: number; item?: DeltaDriveItem }>
  ): Promise<DeltaDriveItem | undefined> {
    const creating = (this.creating = { path: relPath, renamed: false });
    try {
      const { created, existing } = await this.createOrFind(relPath, checkFirst, upload);
      if (created) {
        this.noteReplaced(creating.path);
        this.store.files[creating.path] = toState(created);
        if (creating.renamed) this.store.pendingMoves![created.id] = true;
        await this.saveStore();
        return undefined;
      }
      if (creating.renamed) throw new LocalFileGone(relPath);
      return existing;
    } finally {
      this.creating = undefined;
    }
  }

  private async createOrFind(
    relPath: string,
    checkFirst: boolean,
    upload: (folder: RemoteVaultTarget, name: string) => Promise<{ status: number; item?: DeltaDriveItem }>
  ): Promise<{ created?: DeltaDriveItem; existing?: DeltaDriveItem }> {
    const name = relPath.slice(relPath.lastIndexOf("/") + 1);
    for (let attempt = 1; ; attempt++) {
      try {
        const parentId = await this.ensureRemoteFolder(parentOf(relPath));
        const folder = { ...this.target, rootItemId: parentId };
        let existing = checkFirst ? await this.graph.getItemByPath(folder, name) : null;
        if (!existing) {
          const res = await upload(folder, name);
          if (res.item) return { created: res.item };
          if (res.status === 404) throw new GraphHttpError(404, `Folder of '${relPath}' is gone`);
          existing = await this.graph.getItemByPath(folder, name);
          if (!existing) throw new LocalFileGone(relPath); // the other file has just been moved away
        }
        if (existing && !existing.folder) return { existing };
        throw new GraphHttpError(409, `Upload of '${relPath}' was refused: the name is in use`);
      } catch (err) {
        const gone = err instanceof GraphHttpError && err.status === 404;
        if (!gone || attempt > 4) throw err;
        await this.forgetMissingFolders(parentOf(relPath));
      }
    }
  }

  private async forgetMissingFolders(path: string): Promise<void> {
    for (let folder = path; folder; folder = parentOf(folder)) {
      const id = this.store.folders![folder];
      if (id && !(await this.graph.getItemById(this.target.driveId, id))) {
        delete this.store.folders![folder];
      }
    }
  }

  private async hasUnsyncedLocalChanges(relPath: string): Promise<boolean> {
    if (!(await this.localPathExists(relPath))) return false;
    const state = this.store.files[relPath];
    if (!state) return true;
    await this.flushEditors?.(relPath);
    if (state.isBinary || !isTextPath(relPath)) {
      return hashBinaryBuffer(await this.readBinaryByPath(relPath)) !== state.binaryHash;
    }
    return (await this.readTextByPath(relPath)) !== state.baseText;
  }

  /** Where a tracked file is now. It may have been renamed here while we waited for the server. */
  private currentPath(itemId: string, otherwise: string): string {
    return this.findTrackedFilePathByItemId(itemId) ?? otherwise;
  }

  /** The same for an item that may be new here: its folder may have been renamed while it was downloaded. */
  private placeNow(item: DeltaDriveItem, path: string): string {
    const tracked = this.findTrackedFilePathByItemId(item.id);
    if (tracked) return tracked;
    this.checkFolder(item, path);
    return path;
  }

  /** Stops if the item's folder was renamed here after `path` had been worked out. */
  private checkFolder(item: DeltaDriveItem, path: string): void {
    const parentId = item.parentReference?.id;
    if (!parentId || parentId === this.target.rootItemId) return;
    const folder = this.findTrackedFolderPathByItemId(parentId);
    if (folder !== undefined && folder !== parentOf(path)) throw new LocalFileGone(path);
  }

  private findTrackedFilePathByItemId(itemId: string): string | undefined {
    for (const [path, state] of Object.entries(this.store.files)) {
      if (state.itemId === itemId) return path;
    }
    return undefined;
  }

  private findTrackedFolderPathByItemId(itemId: string): string | undefined {
    for (const [path, id] of Object.entries(this.store.folders || {})) {
      if (id === itemId) return path;
    }
    return undefined;
  }

  // ---------------------------------------------------------------------------
  // Pull
  // ---------------------------------------------------------------------------

  /**
   * Pull incremental changes from SharePoint / OneDrive via Microsoft Graph /delta.
   * Items are identified by id, as Microsoft requires, so renames and moves are recognised.
   */
  async pullRemoteChanges(): Promise<PullStats> {
    return this.exclusive(() => this.pullUnlocked());
  }

  private async pullUnlocked(): Promise<PullStats> {
    const stats: PullStats = { pulled: 0, merged: 0, conflicts: 0 };
    const folders = this.store.folders!;
    if (this.listAgain) this.store.deltaLink = undefined;
    this.listAgain = false;
    const { items: received, nextDeltaLink, isFull } = await this.graph.fetchDelta(
      this.target,
      this.store.deltaLink
    );

    // The last occurrence of an item counts. Items that failed earlier are tried again.
    const batch = new Map<string, DeltaDriveItem>();
    const retry = this.store.retry!;
    for (const item of [...Object.values(retry), ...received]) {
      batch.delete(item.id);
      batch.set(item.id, item);
    }
    if (isFull) this.addMissingAsDeleted(batch);

    const items = [...batch.values()].filter((item) => !this.isRootItem(item));
    if (items.length === 0) {
      // Nothing changed. The previous link stays valid, so nothing has to be written to disk.
      if (nextDeltaLink && !this.store.deltaLink) {
        this.store.deltaLink = nextDeltaLink;
        await this.saveStore();
      }
      return stats;
    }

    const attempt = async (item: DeltaDriveItem, label: string, fn: () => Promise<void>) => {
      const ok = await this.isolated(label, async () => {
        await fn();
        return true;
      });
      if (ok) delete retry[item.id];
      else retry[item.id] = item;
    };

    const deletions = items.filter((item) => item.deleted);
    this.inferParentFolders(deletions);
    for (const item of deletions) {
      await attempt(item, this.retryLabel(item), () => this.applyRemoteDeletion(item, stats));
    }

    const located: { item: DeltaDriveItem; path: string }[] = [];
    for (const item of items) {
      if (item.deleted) continue;
      await attempt(item, this.retryLabel(item), async () => {
        const path = await this.resolveItemPath(item, batch);
        if (path === undefined) {
          this.logger.warn(`Item '${item.name}' is outside this vault and is skipped`);
          return;
        }
        if (this.isIgnored(path)) return;
        located.push({ item, path });
      });
    }

    const remoteFolders = located
      .filter((entry) => entry.item.folder)
      .sort((a, b) => depth(a.path) - depth(b.path));
    for (const { item, path } of remoteFolders) {
      await attempt(item, path, async () => {
        if (this.store.pendingMoves![item.id]) return; // renamed here, not sent yet
        this.checkFolder(item, path);
        const occupantId = folders[path];
        if (occupantId && occupantId !== item.id) {
          if (this.store.pendingMoves![occupantId]) {
            this.splitPendingFolder(path);
          } else {
            // Another folder had this name here. It has a new place remotely and gets there next.
            const aside = this.buildConflictPath(path);
            if (await this.localPathExists(path)) await this.renameSuppressed(path, aside);
            this.rekeyFolder(path, aside);
            this.listAgain = true;
          }
        }
        const known = this.findTrackedFolderPathByItemId(item.id);
        if (known && known !== path) await this.moveLocalFolder(known, path);
        const now = this.findTrackedFolderPathByItemId(item.id);
        if (now && now !== path) throw new LocalFileGone(now); // renamed here at this moment
        folders[path] = item.id;
        await this.ensureFolderExists(path);
      });
    }

    for (const { item, path } of located) {
      if (item.folder) continue;
      await attempt(item, path, async () => {
        let localPath = path;
        const known = this.findTrackedFilePathByItemId(item.id);
        if (known && known !== path) {
          if (this.store.pendingMoves![item.id]) localPath = known;
          else {
            this.checkFolder(item, path);
            await this.moveLocalFile(known, path);
            stats.pulled++;
          }
        }
        const occupant = this.store.files[localPath];
        if (occupant && occupant.itemId !== item.id) await this.makeRoom(localPath, "");
        const state = this.store.files[localPath];
        if (state && item.eTag && state.eTag === item.eTag) return;
        if (isTextPath(localPath)) await this.applyRemoteText(localPath, item, stats);
        else await this.applyRemoteBinary(localPath, item, stats);
      });
    }

    if (nextDeltaLink) this.store.deltaLink = nextDeltaLink;
    if (this.listAgain) this.store.deltaLink = undefined;
    this.listAgain = false;
    await this.saveStore();
    return stats;
  }

  private retryLabel(item: DeltaDriveItem): string {
    return (
      this.findTrackedFilePathByItemId(item.id) ??
      this.findTrackedFolderPathByItemId(item.id) ??
      item.name ??
      item.id
    );
  }

  /** After a complete listing, files that are no longer in it were deleted while we were not told. */
  private addMissingAsDeleted(batch: Map<string, DeltaDriveItem>): void {
    const tracked = Object.values(this.store.files);
    const gone = tracked.filter((s) => s.itemId && !batch.has(s.itemId));
    if (gone.length === 0) return;
    if (isMassDeletion(gone.length, tracked.length)) {
      this.logger.warn(
        `${gone.length} of ${tracked.length} files are missing in the complete remote listing; they are kept locally`
      );
      return;
    }
    for (const state of gone) {
      batch.set(state.itemId, { id: state.itemId, deleted: { state: "deleted" } });
    }
  }

  private isRootItem(item: DeltaDriveItem): boolean {
    if (item.id === this.target.rootItemId) return true;
    return (
      this.target.rootItemId === "root" &&
      (item.root !== undefined || (item.name === "root" && !item.parentReference?.id))
    );
  }

  /**
   * Deletion notices carry only ids. Derive the paths of folders we did not track from known
   * children, regardless of the order of the notices.
   */
  private inferParentFolders(deletions: DeltaDriveItem[]): void {
    const folders = this.store.folders!;
    let inferred = true;
    while (inferred) {
      inferred = false;
      for (const item of deletions) {
        const parentId = item.parentReference?.id;
        if (!parentId || parentId === this.target.rootItemId) continue;
        if (this.findTrackedFolderPathByItemId(parentId)) continue;
        const known =
          this.findTrackedFilePathByItemId(item.id) ||
          this.findTrackedFolderPathByItemId(item.id);
        const parent = known ? parentOf(known) : "";
        if (parent && !folders[parent]) {
          folders[parent] = parentId;
          inferred = true;
        }
      }
    }
  }

  /**
   * Path of a remote item inside the vault, derived from the ids of its parents.
   * Returns undefined for items that are not inside the vault folder.
   */
  private async resolveItemPath(
    item: DeltaDriveItem,
    batch: Map<string, DeltaDriveItem>
  ): Promise<string | undefined> {
    const names: string[] = [];
    let current: DeltaDriveItem | null = item;
    for (let level = 0; current && level < 100; level++) {
      if (!current.name) return undefined;
      names.unshift(current.name);
      const parentId: string | undefined = current.parentReference?.id;
      if (!parentId) return undefined;
      if (parentId === this.target.rootItemId) return names.join("/");
      if (
        this.target.rootItemId === "root" &&
        /root:\/?$/.test(current.parentReference?.path ?? "")
      ) {
        return names.join("/");
      }
      const inBatch = batch.get(parentId);
      const known = this.findTrackedFolderPathByItemId(parentId);
      if (known && (!inBatch || inBatch.deleted || this.store.pendingMoves![parentId])) {
        // Go on upwards from here: a folder further up may be renamed in this batch.
        const above = parentOf(known);
        const aboveId: string | undefined = above ? this.store.folders![above] : this.target.rootItemId;
        if (!aboveId) return `${known}/${names.join("/")}`;
        current = {
          id: parentId,
          name: known.slice(known.lastIndexOf("/") + 1),
          parentReference: { id: aboveId },
        };
        continue;
      }
      const parent: DeltaDriveItem | null =
        inBatch && !inBatch.deleted
          ? inBatch
          : await this.graph.getItemById(this.target.driveId, parentId);
      if (parent && this.isRootItem(parent)) return names.join("/");
      current = parent;
    }
    return undefined;
  }

  private async applyRemoteDeletion(item: DeltaDriveItem, stats: PullStats): Promise<void> {
    const folderPath = this.findTrackedFolderPathByItemId(item.id);
    if (folderPath) {
      const prefix = `${folderPath}/`;
      for (const path of Object.keys({ ...this.store.files })) {
        if (!path.startsWith(prefix)) continue;
        this.listAgain = true; // it may have been moved out of here before
        await this.removeUnlessChanged(path, stats);
      }
      for (const path of Object.keys({ ...this.store.folders })) {
        if (path.startsWith(prefix)) this.listAgain = true; // it may have been moved out of here before
        if (path === folderPath || path.startsWith(prefix)) delete this.store.folders![path];
      }
      if (!this.getSyncableVaultFiles().some((f) => f.path.startsWith(prefix))) {
        await this.removePathSuppressed(folderPath, true);
        stats.pulled++;
      }
      return;
    }
    const filePath = this.findTrackedFilePathByItemId(item.id);
    if (filePath) await this.removeUnlessChanged(filePath, stats);
  }

  private async removeUnlessChanged(path: string, stats: PullStats): Promise<void> {
    const state = this.store.files[path];
    if (await this.hasUnsyncedLocalChanges(path)) {
      // It is no longer tracked and is therefore uploaded again as a new file.
      this.logger.warn(`'${path}' was deleted remotely but has local changes: kept`);
      stats.conflicts++;
    } else {
      await this.removePathSuppressed(path, false);
      stats.pulled++;
    }
    if (!state) return;
    delete this.store.pendingMoves![state.itemId];
    this.forget(path, state);
  }

  private async moveLocalFile(from: string, to: string): Promise<void> {
    const state = this.store.files[from];
    await this.makeRoom(to, from);
    if (await this.localPathExists(from)) {
      await this.ensureParentFolders(to);
      if (this.store.files[from] !== state || this.store.files[to]) throw new LocalFileGone(from);
      await this.renameSuppressed(from, to);
    }
    if (!state || this.store.files[from] !== state || this.store.files[to]) throw new LocalFileGone(from);
    this.store.files[to] = state;
    delete this.store.files[from];
  }

  private async moveLocalFolder(from: string, to: string): Promise<void> {
    if (await this.localPathExists(from)) {
      if (!(await this.localPathExists(to)) || sameIgnoringCase(from, to)) {
        await this.ensureParentFolders(to);
        await this.renameSuppressed(from, to);
      } else {
        const prefix = `${from}/`;
        for (const { path } of this.getSyncableVaultFiles()) {
          if (!path.startsWith(prefix)) continue;
          const target = `${to}/${path.slice(prefix.length)}`;
          await this.makeRoom(target, path);
          await this.ensureParentFolders(target);
          await this.renameSuppressed(path, target);
        }
        if (!this.getSyncableVaultFiles().some((f) => f.path.startsWith(prefix))) {
          await this.removePathSuppressed(from, true);
        }
      }
    }
    this.rekeyFolder(from, to);
  }

  /** If another local file has the wanted name, it gets a conflict name. Nothing is overwritten. */
  private async makeRoom(path: string, exceptFor: string): Promise<void> {
    if (sameIgnoringCase(path, exceptFor) || !(await this.localPathExists(path))) return;
    const aside = this.buildConflictPath(path);
    await this.renameSuppressed(path, aside);
    if (this.store.files[path]) {
      this.store.files[aside] = this.store.files[path];
      delete this.store.files[path];
      this.listAgain = true;
    }
  }

  private async applyRemoteText(
    relPath: string,
    item: DeltaDriveItem,
    stats: PullStats
  ): Promise<void> {
    const remote = await this.graph.downloadFileText(this.target.driveId, item.id);
    if (!remote.eTag) remote.eTag = item.eTag ?? "";
    relPath = this.placeNow(item, relPath);
    const state = this.store.files[relPath];

    if (!(await this.localPathExists(relPath))) {
      if (state) {
        this.logger.warn(`'${relPath}' was deleted here but changed remotely: remote version restored`);
        stats.conflicts++;
      }
      await this.ensureParentFolders(relPath);
      this.ensureUnchanged(relPath, state);
      await this.writeTextByPathSuppressed(relPath, remote.text, true);
      this.track(relPath, textState(item.id, remote.eTag, remote.text, remote.lastModifiedBy));
      stats.pulled++;
      return;
    }

    await this.flushEditors?.(relPath);
    const localText = await this.readTextByPath(relPath);
    this.ensureUnchanged(relPath, state);
    if (localText === remote.text || (state && localText === state.baseText)) {
      if (localText !== remote.text) await this.replaceText(relPath, localText, remote.text);
      this.track(relPath, textState(item.id, remote.eTag, remote.text, remote.lastModifiedBy));
      stats.pulled++;
      return;
    }

    const hadConflict = await this.mergeAndUpload(relPath, state?.baseText ?? "", localText, item.id, remote);
    stats.merged++;
    if (hadConflict) stats.conflicts++;
  }

  private async applyRemoteBinary(
    relPath: string,
    item: DeltaDriveItem,
    stats: PullStats
  ): Promise<void> {
    const remote = await this.graph.downloadFileBinary(this.target.driveId, item.id);
    const remoteHash = hashBinaryBuffer(remote.data);
    relPath = this.placeNow(item, relPath);
    const state = this.store.files[relPath];

    if (await this.localPathExists(relPath)) {
      const localBuf = await this.readBinaryByPath(relPath);
      const localHash = hashBinaryBuffer(localBuf);
      this.ensureUnchanged(relPath, state);
      if (localHash !== remoteHash) {
        if (localHash !== state?.binaryHash) {
          await this.writeBinaryByPathSuppressed(this.buildConflictPath(relPath), localBuf, true);
          stats.conflicts++;
        }
        await this.writeBinaryByPathSuppressed(relPath, remote.data);
      }
    } else {
      if (state) stats.conflicts++; // deleted here, changed remotely: restored
      await this.ensureParentFolders(relPath);
      this.ensureUnchanged(relPath, state);
      await this.writeBinaryByPathSuppressed(relPath, remote.data, true);
    }
    this.track(relPath, binaryState(
      item.id,
      remote.eTag || item.eTag || "",
      remoteHash,
      remote.lastModifiedBy
    ));
    stats.pulled++;
  }

  /**
   * Merges a remote version into the local text and uploads the result.
   * The remote version is recorded as synced state first: if the upload is refused because the
   * note changed again, our text still counts as changed and is sent on the next attempt.
   */
  private async mergeAndUpload(
    relPath: string,
    base: string,
    localText: string,
    itemId: string,
    remote: { text: string; eTag: string; lastModifiedBy?: string }
  ): Promise<boolean> {
    relPath = this.currentPath(itemId, relPath);
    const { text: merged, hadConflict } = this.threeWayMerge(base, localText, remote.text);
    await this.replaceText(relPath, localText, merged);
    this.track(relPath, textState(itemId, remote.eTag, remote.text, remote.lastModifiedBy));
    if (merged !== remote.text) {
      const res = await this.graph.uploadTextById(this.target.driveId, itemId, merged, remote.eTag);
      if (res.item) {
        this.track(this.currentPath(itemId, relPath), textState(itemId, res.item.eTag ?? "", merged, remote.lastModifiedBy));
      }
    }
    await this.saveStore();
    return hadConflict;
  }

  // ---------------------------------------------------------------------------
  // Push
  // ---------------------------------------------------------------------------

  /** Push a locally modified file (Markdown/text or binary attachment) to SharePoint/OneDrive. */
  async pushFile(file: TFile): Promise<PushStats> {
    return this.pushPath(file.path);
  }

  /** Push a file by relative path (supports both vault files and `.obsidian/` config files). */
  async pushPath(relPath: string): Promise<PushStats> {
    return this.exclusive(async () => {
      await this.flushMoves();
      // It may have been renamed or deleted while this call was waiting.
      if (!(await this.localPathExists(relPath))) return { ...NOTHING_PUSHED };
      return this.pushQuietly(relPath);
    });
  }

  private async pushQuietly(relPath: string): Promise<PushStats> {
    try {
      return await this.pushPathUnlocked(relPath);
    } catch (err) {
      if (err instanceof LocalFileGone) return { ...NOTHING_PUSHED };
      throw err;
    }
  }

  /** Alias for pushFile(). */
  async pushMarkdownFile(file: TFile): Promise<PushStats> {
    return this.pushPath(file.path);
  }

  private async pushPathUnlocked(relPath: string): Promise<PushStats> {
    if (this.suppressModifyForPaths.has(relPath) || this.isIgnored(relPath)) {
      return { ...NOTHING_PUSHED };
    }
    return isTextPath(relPath) ? this.pushTextPath(relPath) : this.pushBinaryPath(relPath);
  }

  private async pushTextPath(relPath: string, recreated = false): Promise<PushStats> {
    const localText = await this.readTextByPath(relPath);
    const state = this.store.files[relPath];
    if (state && !state.isBinary && localText === state.baseText) return { ...NOTHING_PUSHED };

    if (state) {
      // By id: a rename by a colleague that we have not seen yet does not matter.
      const res = await this.graph.uploadTextById(
        this.target.driveId,
        state.itemId,
        localText,
        state.eTag || undefined
      );
      if (res.item) {
        this.track(this.currentPath(state.itemId, relPath), textState(state.itemId, res.item.eTag ?? "", localText));
        await this.saveStore();
        return { pushed: 1, merged: 0, conflicts: 0 };
      }
      const remote = res.status === 404
        ? null
        : await this.orNullIfGone(() => this.graph.downloadFileText(this.target.driveId, state.itemId));
      if (!remote) {
        this.logger.warn(`'${relPath}' was deleted remotely but changed here: created again`);
        relPath = this.currentPath(state.itemId, relPath);
        delete this.store.files[relPath];
        return { ...(await this.pushTextPath(relPath, true)), conflicts: 1 };
      }
      const hadConflict = await this.mergeAndUpload(relPath, state.baseText, localText, state.itemId, remote);
      return { pushed: 1, merged: 1, conflicts: hadConflict ? 1 : 0 };
    }

    // New here. A note with this name may already exist remotely without our knowledge.
    const existing = await this.createRemoteFile(
      relPath,
      !recreated && !this.justPulled,
      (item) => textState(item.id, item.eTag ?? "", localText),
      (folder, name) => this.graph.uploadFileText(folder, name, localText, undefined, true)
    );
    if (!existing) return { pushed: 1, merged: 0, conflicts: 0 };
    // That item was renamed remotely and we have not seen it yet: the next pull sorts it out.
    if (this.findTrackedFilePathByItemId(existing.id)) return { ...NOTHING_PUSHED };
    const remote = await this.orNullIfGone(() => this.graph.downloadFileText(this.target.driveId, existing.id));
    if (!remote) throw new LocalFileGone(relPath); // deleted at this moment: created with the next sync
    if (!remote.eTag) remote.eTag = existing.eTag ?? "";
    if (localText === remote.text) {
      this.track(relPath, textState(existing.id, remote.eTag, localText, remote.lastModifiedBy));
      await this.saveStore();
      return { ...NOTHING_PUSHED };
    }
    const hadConflict = await this.mergeAndUpload(relPath, "", localText, existing.id, remote);
    return { pushed: 1, merged: 1, conflicts: hadConflict ? 1 : 0 };
  }

  private async pushBinaryPath(relPath: string, recreated = false): Promise<PushStats> {
    const localBuf = await this.readBinaryByPath(relPath);
    const localHash = hashBinaryBuffer(localBuf);
    const state = this.store.files[relPath];
    if (state?.isBinary && state.binaryHash === localHash) return { ...NOTHING_PUSHED };

    let itemId: string;
    if (state) {
      const res = await this.graph.uploadBinaryById(
        this.target.driveId,
        state.itemId,
        localBuf,
        state.eTag || undefined
      );
      if (res.item) {
        this.track(this.currentPath(state.itemId, relPath), binaryState(state.itemId, res.item.eTag ?? "", localHash));
        await this.saveStore();
        return { pushed: 1, merged: 0, conflicts: 0 };
      }
      itemId = state.itemId;
      if (res.status === 404) {
        relPath = this.currentPath(itemId, relPath);
        delete this.store.files[relPath];
        return { ...(await this.pushBinaryPath(relPath, true)), conflicts: 1 };
      }
    } else {
      const existing = await this.createRemoteFile(
        relPath,
        !recreated && !this.justPulled,
        (item) => binaryState(item.id, item.eTag ?? "", localHash),
        (folder, name) => this.graph.uploadFileBinary(folder, name, localBuf, undefined, true)
      );
      if (!existing) return { pushed: 1, merged: 0, conflicts: 0 };
      if (this.findTrackedFilePathByItemId(existing.id)) return { ...NOTHING_PUSHED };
      itemId = existing.id;
    }

    // Changed on both sides: keep the local file as a conflict copy.
    const remote = await this.orNullIfGone(() =>
      this.graph.downloadFileBinary(this.target.driveId, itemId)
    );
    if (!remote) {
      relPath = this.currentPath(itemId, relPath);
      delete this.store.files[relPath];
      return { ...(await this.pushBinaryPath(relPath, true)), conflicts: 1 };
    }
    const remoteHash = hashBinaryBuffer(remote.data);
    relPath = this.currentPath(itemId, relPath);
    this.track(relPath, binaryState(itemId, remote.eTag, remoteHash, remote.lastModifiedBy));
    if (remoteHash === localHash) {
      await this.saveStore();
      return { ...NOTHING_PUSHED };
    }
    const conflictPath = this.buildConflictPath(relPath);
    await this.writeBinaryByPathSuppressed(conflictPath, localBuf, true);
    await this.writeBinaryByPathSuppressed(relPath, remote.data);
    await this.pushBinaryPath(conflictPath);
    await this.saveStore();
    return { pushed: 1, merged: 0, conflicts: 1 };
  }

  private async orNullIfGone<T>(fn: () => Promise<T>): Promise<T | null> {
    try {
      return await fn();
    } catch (err) {
      if (err instanceof GraphHttpError && err.status === 404) return null;
      throw err;
    }
  }

  private buildConflictPath(relPath: string): string {
    const slash = relPath.lastIndexOf("/");
    const dotIdx = relPath.lastIndexOf(".");
    const stamp = `${new Date().toISOString().replace(/[:.]/g, "-")}-${++this.conflictCounter}`;
    if (dotIdx <= slash) return `${relPath} (Conflict ${stamp})`;
    return `${relPath.slice(0, dotIdx)} (Conflict ${stamp})${relPath.slice(dotIdx)}`;
  }

  /**
   * Replaces a note's text that we read as `expected`. If it was edited in the meantime,
   * the new edits are merged in instead of being overwritten.
   */
  private async replaceText(relPath: string, expected: string, next: string): Promise<void> {
    await this.flushEditors?.(relPath);
    const combine = (current: string): string =>
      current === expected ? next : this.threeWayMerge(expected, current, next).text;
    const file = this.vault.getAbstractFileByPath(relPath);
    if (file instanceof TFile && typeof this.vault.process === "function") {
      this.suppressModifyForPaths.add(relPath);
      try {
        await this.vault.process(file, combine);
      } finally {
        this.suppressModifyForPaths.delete(relPath);
      }
      return;
    }
    await this.writeTextByPathSuppressed(relPath, combine(await this.readTextByPath(relPath)));
  }

  isRenameSuppressed(newPath: string): boolean {
    return this.suppressRenameForPaths.has(newPath);
  }

  private async renameSuppressed(from: string, to: string): Promise<void> {
    this.suppressRenameForPaths.add(to);
    try {
      const file = this.vault.getAbstractFileByPath(from);
      if (file) await this.vault.rename(file, to);
      else await this.vault.adapter.rename(from, to);
    } finally {
      this.suppressRenameForPaths.delete(to);
    }
  }

  private getAdapter(): {
    exists?: (p: string) => Promise<boolean>;
    read?: (p: string) => Promise<string>;
    readBinary?: (p: string) => Promise<ArrayBuffer>;
    write?: (p: string, d: string) => Promise<void>;
    writeBinary?: (p: string, d: ArrayBuffer) => Promise<void>;
    mkdir?: (p: string) => Promise<void>;
    remove?: (p: string) => Promise<void>;
    rmdir?: (p: string, recursive: boolean) => Promise<void>;
  } | undefined {
    return this.vault.adapter;
  }

  private async readTextByPath(relPath: string): Promise<string> {
    const abstract = this.vault.getAbstractFileByPath(relPath);
    if (abstract instanceof TFile) {
      return await this.vault.read(abstract);
    }
    const adapter = this.getAdapter();
    if (adapter && typeof adapter.read === "function") {
      if (typeof adapter.exists === "function" && !(await adapter.exists(relPath))) {
        throw new LocalFileGone(relPath);
      }
      return await adapter.read(relPath);
    }
    throw new LocalFileGone(relPath);
  }

  private async readBinaryByPath(relPath: string): Promise<ArrayBuffer> {
    const abstract = this.vault.getAbstractFileByPath(relPath);
    if (abstract instanceof TFile) {
      const v = this.vault as unknown as {
        readBinary?: (f: TFile) => Promise<ArrayBuffer>;
      };
      if (typeof v.readBinary === "function") {
        return await v.readBinary(abstract);
      }
      const text = await this.vault.read(abstract);
      return new TextEncoder().encode(text).buffer;
    }
    const adapter = this.getAdapter();
    if (typeof adapter?.exists === "function" && !(await adapter.exists(relPath))) {
      throw new LocalFileGone(relPath);
    }
    if (adapter && typeof adapter.readBinary === "function") {
      return await adapter.readBinary(relPath);
    }
    if (adapter && typeof adapter.read === "function") {
      const text = await adapter.read(relPath);
      return new TextEncoder().encode(text).buffer;
    }
    return new ArrayBuffer(0);
  }

  private async writeTextByPathSuppressed(
    relPath: string,
    content: string,
    mustBeNew = false
  ): Promise<void> {
    this.suppressModifyForPaths.add(relPath);
    try {
      const abstract = this.vault.getAbstractFileByPath(relPath);
      if (abstract && mustBeNew) throw new LocalFileGone(relPath); // created by the person at this moment
      if (abstract instanceof TFile) {
        await this.vault.modify(abstract, content);
        return;
      }
      const adapter = this.getAdapter();
      if (this.isConfigDirPath(relPath) && adapter && typeof adapter.write === "function") {
        await adapter.write(relPath, content);
        return;
      }
      await this.vault.create(relPath, content);
    } finally {
      this.suppressModifyForPaths.delete(relPath);
    }
  }

  private async writeBinaryByPathSuppressed(
    relPath: string,
    data: ArrayBuffer,
    mustBeNew = false
  ): Promise<void> {
    this.suppressModifyForPaths.add(relPath);
    try {
      const abstract = this.vault.getAbstractFileByPath(relPath);
      const v = this.vault as unknown as {
        modifyBinary?: (f: TFile, d: ArrayBuffer) => Promise<void>;
        createBinary?: (p: string, d: ArrayBuffer) => Promise<TFile>;
      };
      if (abstract && mustBeNew) throw new LocalFileGone(relPath); // created by the person at this moment
      if (abstract instanceof TFile) {
        if (typeof v.modifyBinary === "function") {
          await v.modifyBinary(abstract, data);
        } else {
          await this.vault.modify(abstract, new TextDecoder().decode(data));
        }
        return;
      }
      const adapter = this.getAdapter();
      if (
        this.isConfigDirPath(relPath) &&
        adapter &&
        typeof adapter.writeBinary === "function"
      ) {
        await adapter.writeBinary(relPath, data);
        return;
      }
      if (typeof v.createBinary === "function") {
        await v.createBinary(relPath, data);
      } else {
        await this.vault.create(relPath, new TextDecoder().decode(data));
      }
    } finally {
      this.suppressModifyForPaths.delete(relPath);
    }
  }

  private async removePathSuppressed(
    relPath: string,
    isFolder: boolean
  ): Promise<void> {
    this.suppressDeleteForPaths.add(relPath);
    try {
      const abstract = this.vault.getAbstractFileByPath(relPath);
      if (abstract) {
        // Into the vault's .trash folder, so that it can be recovered on this device too.
        await this.vault.trash(abstract, false);
        return;
      }
      const adapter = this.getAdapter();
      if (!adapter) return;
      if (typeof adapter.exists === "function" && !(await adapter.exists(relPath))) {
        return;
      }
      if (isFolder && typeof adapter.rmdir === "function") {
        await adapter.rmdir(relPath, true);
      } else if (typeof adapter.remove === "function") {
        await adapter.remove(relPath);
      }
    } finally {
      this.suppressDeleteForPaths.delete(relPath);
    }
  }

  private async ensureFolderExists(folderPath: string): Promise<void> {
    const parts = folderPath.split("/").filter(Boolean);
    let current = "";
    const adapter = this.getAdapter();
    for (const part of parts) {
      current = current ? `${current}/${part}` : part;
      const existing = this.vault.getAbstractFileByPath(current);
      if (existing instanceof TFolder) {
        continue;
      }
      if (existing) {
        throw new Error(`Cannot create folder '${current}': a local file already exists there.`);
      }
      if (
        adapter &&
        typeof adapter.exists === "function" &&
        await adapter.exists(current)
      ) {
        continue;
      }
      try {
        await this.vault.createFolder(current);
      } catch (err) {
        if (
          adapter &&
          typeof adapter.exists === "function" &&
          await adapter.exists(current)
        ) {
          continue;
        }
        throw err;
      }
    }
  }

  private async ensureParentFolders(relPath: string): Promise<void> {
    const parts = relPath.split("/");
    parts.pop();
    if (parts.length > 0) {
      await this.ensureFolderExists(parts.join("/"));
    }
  }

  /**
   * Line-based 3-way merge. Non-overlapping edits merge silently;
   * overlapping same-line edits insert standard conflict markers without duplicating files.
   */
  threeWayMerge(
    base: string,
    local: string,
    remote: string
  ): { text: string; hadConflict: boolean } {
    const result = diff3Merge(
      local.split("\n"),
      base.split("\n"),
      remote.split("\n")
    );

    const out: string[] = [];
    let hadConflict = false;
    for (const chunk of result) {
      if (chunk.ok) {
        out.push(...chunk.ok);
      } else if (chunk.conflict) {
        hadConflict = true;
        out.push(
          "<<<<<<< Local",
          ...chunk.conflict.a,
          "=======",
          ...chunk.conflict.b,
          ">>>>>>> Remote (SharePoint)"
        );
      }
    }
    return { text: out.join("\n"), hadConflict };
  }
}
