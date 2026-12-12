import { promises as fs, realpathSync } from 'fs';
import path from 'path';

/** True on Windows, where paths are case-insensitive. */
const CASE_INSENSITIVE = process.platform === 'win32';

/**
 * Grants CRUD access to files/folders, strictly confined to a configured
 * allowlist of root paths. Every operation resolves its target path and
 * verifies it falls inside one of `allowedRoots` *before* touching the
 * filesystem - this is the entire security boundary for the filesystem MCP
 * server (the bearer token controls who can call these tools at all; this
 * controls what they can reach once they're in).
 */
export class FilesystemService {
  /** @param {string[]} allowedRoots Absolute paths; access is confined to these trees. */
  constructor(allowedRoots) {
    if (!Array.isArray(allowedRoots) || allowedRoots.length === 0) {
      throw new Error(
        'No allowed roots configured. Set "filesystem": { "allowedRoots": ["C:/path/to/folder"] } in .config.json.'
      );
    }
    this._roots = allowedRoots.map(r => path.resolve(r));
  }

  /** @returns {string[]} The configured allowed root paths. */
  listAllowedRoots() {
    return [...this._roots];
  }

  /**
   * Resolves and bounds-checks a path without performing any filesystem
   * operation - for callers (e.g. the zip-download tool) that need a
   * validated absolute path before doing their own I/O.
   * @param {string} requestedPath
   * @returns {Promise<string>}
   */
  async resolvePath(requestedPath) {
    return this._resolveInBounds(requestedPath);
  }

  /** True if `resolvedPath` (already bounds-checked) is exactly one of the configured allowed roots. */
  isAllowedRoot(resolvedPath) {
    const candidate = CASE_INSENSITIVE ? resolvedPath.toLowerCase() : resolvedPath;
    return this._roots.some(root => (CASE_INSENSITIVE ? root.toLowerCase() : root) === candidate);
  }

  /**
   * Resolves `requestedPath` to an absolute path and verifies it is inside
   * one of the allowed roots, following symlinks on the deepest existing
   * ancestor so a symlink planted inside an allowed root can't point outside
   * it. Throws if the path escapes every allowed root.
   * @param {string} requestedPath
   * @returns {Promise<string>} The verified, resolved absolute path.
   */
  async _resolveInBounds(requestedPath) {
    if (typeof requestedPath !== 'string' || requestedPath.length === 0) {
      throw new Error('Path is required.');
    }
    if (requestedPath.includes('\0')) {
      throw new Error('Invalid path.');
    }

    const resolved = path.resolve(requestedPath);
    const realResolved = await this._realpathOfDeepestExistingAncestor(resolved);

    const inBounds = this._roots.some(root => this._isInside(root, realResolved));
    if (!inBounds) {
      throw new Error(`Path "${requestedPath}" is outside the allowed folders.`);
    }
    return resolved;
  }

  /**
   * Walks up from `targetPath` until it finds a segment that exists on disk,
   * resolves that ancestor's real path (following symlinks), then re-appends
   * the non-existent tail. This lets bounds-checking work for paths that
   * don't exist yet (e.g. a file about to be created) while still catching a
   * symlink escape anywhere along the existing part of the path.
   */
  async _realpathOfDeepestExistingAncestor(targetPath) {
    let current = targetPath;
    const tail = [];
    while (true) {
      try {
        const real = realpathSync(current);
        return tail.length ? path.join(real, ...tail.reverse()) : real;
      } catch {
        const parent = path.dirname(current);
        if (parent === current) return targetPath; // reached filesystem root without finding anything real
        tail.push(path.basename(current));
        current = parent;
      }
    }
  }

  _isInside(root, candidate) {
    const a = CASE_INSENSITIVE ? root.toLowerCase() : root;
    const b = CASE_INSENSITIVE ? candidate.toLowerCase() : candidate;
    if (a === b) return true;
    const rel = path.relative(a, b);
    return rel !== '' && !rel.startsWith('..') && !path.isAbsolute(rel);
  }

  /**
   * Lists a directory's immediate contents.
   * @param {string} dirPath
   * @returns {Promise<Array<{ name: string, type: 'file'|'directory', size: number, modified: string }>>}
   */
  async listDirectory(dirPath) {
    const resolved = await this._resolveInBounds(dirPath);
    const entries = await fs.readdir(resolved, { withFileTypes: true });
    const results = [];
    for (const entry of entries) {
      const stat = await fs.stat(path.join(resolved, entry.name)).catch(() => null);
      results.push({
        name: entry.name,
        type: entry.isDirectory() ? 'directory' : 'file',
        size: stat?.size ?? null,
        modified: stat?.mtime?.toISOString() ?? null,
      });
    }
    return results;
  }

  /**
   * Reads a file's contents.
   * @param {string} filePath
   * @param {'utf-8'|'base64'} [encoding] Use 'base64' for binary files.
   * @returns {Promise<string>}
   */
  async readFile(filePath, encoding = 'utf-8') {
    const resolved = await this._resolveInBounds(filePath);
    return fs.readFile(resolved, encoding);
  }

  /**
   * Creates or overwrites a file, creating any missing parent directories.
   * @param {string} filePath
   * @param {string} content
   * @param {'utf-8'|'base64'} [encoding] Use 'base64' to write binary content.
   * @returns {Promise<{ path: string, bytesWritten: number }>}
   */
  async writeFile(filePath, content, encoding = 'utf-8') {
    const resolved = await this._resolveInBounds(filePath);
    await fs.mkdir(path.dirname(resolved), { recursive: true });
    const buffer = Buffer.from(content, encoding);
    await fs.writeFile(resolved, buffer);
    return { path: resolved, bytesWritten: buffer.length };
  }

  /**
   * Creates a directory (and any missing parents).
   * @param {string} dirPath
   * @returns {Promise<{ path: string, created: true }>}
   */
  async createDirectory(dirPath) {
    const resolved = await this._resolveInBounds(dirPath);
    await fs.mkdir(resolved, { recursive: true });
    return { path: resolved, created: true };
  }

  /**
   * Deletes a single file. Refuses to delete a directory - use deleteDirectory for that.
   * @param {string} filePath
   * @returns {Promise<{ path: string, deleted: true }>}
   */
  async deleteFile(filePath) {
    const resolved = await this._resolveInBounds(filePath);
    const stat = await fs.stat(resolved);
    if (stat.isDirectory()) {
      throw new Error(`"${filePath}" is a directory - use delete_directory instead.`);
    }
    await fs.unlink(resolved);
    return { path: resolved, deleted: true };
  }

  /**
   * Deletes a directory. Non-empty directories require `recursive: true` -
   * an explicit opt-in against accidentally wiping an entire tree.
   * @param {string} dirPath
   * @param {boolean} [recursive]
   * @returns {Promise<{ path: string, deleted: true }>}
   */
  async deleteDirectory(dirPath, recursive = false) {
    const resolved = await this._resolveInBounds(dirPath);
    if (this._roots.some(root => this._isInside(resolved, root) || root === resolved)) {
      // Guards both deleting an allowed root itself and deleting an ancestor
      // of one (which this._isInside(resolved, root) catches since it checks
      // containment in the other direction too).
      throw new Error(`"${dirPath}" is (or contains) a configured allowed root and cannot be deleted.`);
    }
    if (!recursive) {
      const entries = await fs.readdir(resolved);
      if (entries.length > 0) {
        throw new Error(`"${dirPath}" is not empty. Pass recursive: true to delete it and its contents.`);
      }
    }
    await fs.rm(resolved, { recursive: true, force: false });
    return { path: resolved, deleted: true };
  }

  /**
   * Moves or renames a file/directory. Both source and destination must
   * resolve inside the allowed roots.
   * @param {string} sourcePath
   * @param {string} destinationPath
   * @returns {Promise<{ from: string, to: string }>}
   */
  async movePath(sourcePath, destinationPath) {
    const resolvedSource = await this._resolveInBounds(sourcePath);
    const resolvedDest = await this._resolveInBounds(destinationPath);
    await fs.mkdir(path.dirname(resolvedDest), { recursive: true });
    await fs.rename(resolvedSource, resolvedDest);
    return { from: resolvedSource, to: resolvedDest };
  }
}
