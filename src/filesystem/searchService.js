import { promises as fs } from 'fs';
import path from 'path';

const MAX_FILE_SIZE_BYTES = 2 * 1024 * 1024; // skip anything bigger - not worth scanning, and keeps per-file reads fast
const MAX_RESULTS_DEFAULT = 200;
const MAX_RESULTS_CAP = 500;
const MAX_FILES_SCANNED = 20000;
const MAX_TIME_MS = 10000;
const BINARY_SNIFF_BYTES = 512;
const MAX_LINE_LENGTH = 300;

// Directory names pruned *before* descending into them - this is what keeps a
// search bounded against a root like "E:/": a node_modules or .git tree is
// skipped in one readdir() call rather than walked file by file.
const SKIP_DIR_NAMES = new Set([
  'node_modules', '.git', '.svn', '.hg', 'bin', 'obj', 'dist', 'build',
  '.next', '.nuxt', 'vendor', 'venv', '.venv', '__pycache__', '.cache',
  'coverage', '.vs', 'target', '.turbo', '.parcel-cache',
  '$recycle.bin', 'system volume information',
]);

/**
 * Bounded recursive text search across the filesystem server's allowed
 * roots (or a specific file/folder within them). Not .gitignore-aware -
 * just a fixed list of build/dependency/OS folder names to prune - and not
 * a replacement for a real indexer: it exists to find things across a
 * personal project tree quickly, not to be exhaustive over huge trees.
 */
export class SearchService {
  /** @param {import('./fsService.js').FilesystemService} filesystem */
  constructor(filesystem) {
    this._filesystem = filesystem;
  }

  /**
   * @param {string} query Literal substring, or a regular expression if `regex` is true.
   * @param {{ path?: string, regex?: boolean, caseSensitive?: boolean, maxResults?: number }} [options]
   * @returns {Promise<{ matches: Array<{file: string, line: number, text: string}>, filesScanned: number, truncated: boolean }>}
   */
  async search(query, { path: scopePath, regex = false, caseSensitive = false, maxResults = MAX_RESULTS_DEFAULT } = {}) {
    if (!query) throw new Error('query is required.');
    const cappedMaxResults = Math.min(Math.max(maxResults, 1), MAX_RESULTS_CAP);

    let matcher;
    if (regex) {
      try {
        matcher = new RegExp(query, caseSensitive ? '' : 'i');
      } catch (err) {
        throw new Error(`Invalid regular expression: ${err.message}`);
      }
    } else {
      const needle = caseSensitive ? query : query.toLowerCase();
      matcher = { test: line => (caseSensitive ? line : line.toLowerCase()).includes(needle) };
    }

    const roots = scopePath
      ? [await this._filesystem.resolvePath(scopePath)]
      : this._filesystem.listAllowedRoots();

    const matches = [];
    const startedAt = Date.now();
    let filesScanned = 0;
    let truncated = false;

    outer:
    for (const root of roots) {
      for await (const filePath of this._iterFiles(root)) {
        if (Date.now() - startedAt > MAX_TIME_MS || filesScanned >= MAX_FILES_SCANNED) {
          truncated = true;
          break outer;
        }
        filesScanned++;

        const content = await this._readIfSearchableText(filePath);
        if (content === null) continue;

        const lines = content.split(/\r?\n/);
        for (let i = 0; i < lines.length; i++) {
          if (matcher.test(lines[i])) {
            matches.push({
              file: filePath,
              line: i + 1,
              text: lines[i].length > MAX_LINE_LENGTH ? lines[i].slice(0, MAX_LINE_LENGTH) + '…' : lines[i],
            });
            if (matches.length >= cappedMaxResults) {
              truncated = true;
              break outer;
            }
          }
        }
      }
    }

    return { matches, filesScanned, truncated };
  }

  /** Yields every file under `rootPath` (or just `rootPath` itself if it's a file), pruning skip-listed directories. */
  async *_iterFiles(rootPath) {
    const stat = await fs.stat(rootPath).catch(() => null);
    if (!stat) return;
    if (stat.isFile()) {
      yield rootPath;
      return;
    }
    if (stat.isDirectory()) {
      yield* this._walk(rootPath);
    }
  }

  async *_walk(dir) {
    let entries;
    try {
      entries = await fs.readdir(dir, { withFileTypes: true });
    } catch {
      return; // permission errors etc. - skip silently, same spirit as listDirectory's per-item tolerance
    }
    for (const entry of entries) {
      const full = path.join(dir, entry.name);
      if (entry.isSymbolicLink()) continue; // avoids loops and escapes beyond the already-validated root
      if (entry.isDirectory()) {
        if (SKIP_DIR_NAMES.has(entry.name.toLowerCase())) continue;
        yield* this._walk(full);
      } else if (entry.isFile()) {
        yield full;
      }
    }
  }

  /** Returns file contents as utf-8 text, or null if it's binary, empty, too large, or unreadable. */
  async _readIfSearchableText(filePath) {
    const stat = await fs.stat(filePath).catch(() => null);
    if (!stat || stat.size === 0 || stat.size > MAX_FILE_SIZE_BYTES) return null;

    try {
      const fd = await fs.open(filePath, 'r');
      const sample = Buffer.alloc(Math.min(BINARY_SNIFF_BYTES, stat.size));
      const { bytesRead } = await fd.read(sample, 0, sample.length, 0);
      await fd.close();
      if (sample.subarray(0, bytesRead).includes(0)) return null; // null byte - treat as binary
    } catch {
      return null;
    }

    return fs.readFile(filePath, 'utf-8').catch(() => null);
  }
}
