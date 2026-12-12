import { createWriteStream, promises as fs } from 'fs';
import path from 'path';
import { randomBytes } from 'crypto';
import { fileURLToPath } from 'url';
import { ZipArchive } from 'archiver';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
// Deliberately not dot-prefixed: Express's `send` denies any path containing
// a dotfile-style segment by default, which would 404 every download here.
const DOWNLOADS_DIR = path.join(__dirname, '..', '..', 'downloads');

const DEFAULT_EXPIRY_MINUTES = 15;
const MIN_EXPIRY_MINUTES = 1;
const MAX_EXPIRY_MINUTES = 120;

/**
 * Creates time-limited, unguessable download links for zip archives of a
 * file or folder confined to the filesystem server's allowedRoots. Every
 * link is a random 256-bit id - that id *is* the credential (there's no
 * bearer-token check on the download route, since a browser following a
 * clicked link can't attach custom headers), so treat an issued link like
 * any shareable link: anyone who gets it before it expires can download
 * that one archive, nothing else, and it's gone once it expires.
 */
export class DownloadService {
  /**
   * @param {import('./fsService.js').FilesystemService} filesystem
   * @param {string | null} publicBaseUrl
   */
  constructor(filesystem, publicBaseUrl) {
    this._filesystem = filesystem;
    this._publicBaseUrl = publicBaseUrl;
    this._downloads = new Map(); // id -> { filePath, filename, expiresAt, timer }
  }

  /**
   * Wipes any zips left over from a previous process instance before
   * accepting new requests - their ids died with that instance's in-memory
   * map, so the files are unreachable regardless of whether they're deleted.
   */
  async resetOnStartup() {
    await fs.rm(DOWNLOADS_DIR, { recursive: true, force: true });
    await fs.mkdir(DOWNLOADS_DIR, { recursive: true });
  }

  /**
   * Zips `targetPath` (file or directory) and registers a time-limited
   * download link for it.
   * @param {string} targetPath
   * @param {number} [expiryMinutes] Clamped to [1, 120]; defaults to 15.
   * @returns {Promise<{ url: string, expiresAt: string, filename: string, sizeBytes: number }>}
   */
  async createZipDownload(targetPath, expiryMinutes = DEFAULT_EXPIRY_MINUTES) {
    if (!this._publicBaseUrl) {
      throw new Error(
        'filesystem.publicBaseUrl is not set in .config.json - cannot build a working download URL. ' +
          'Add e.g. "filesystem": { "publicBaseUrl": "https://cal.simonrundell.com" }.'
      );
    }

    const clampedExpiry = Math.min(Math.max(expiryMinutes, MIN_EXPIRY_MINUTES), MAX_EXPIRY_MINUTES);

    const resolved = await this._filesystem.resolvePath(targetPath);
    if (this._filesystem.isAllowedRoot(resolved)) {
      throw new Error(`"${targetPath}" is a configured allowed root - zip a specific subfolder instead of the whole root.`);
    }

    const stat = await fs.stat(resolved);
    const id = randomBytes(32).toString('hex');
    const baseName = path.basename(resolved) || 'download';
    const filename = `${baseName}.zip`;
    const zipPath = path.join(DOWNLOADS_DIR, `${id}.zip`);

    await this._writeZip(resolved, stat.isDirectory(), zipPath);
    const { size: sizeBytes } = await fs.stat(zipPath);

    const expiresAt = new Date(Date.now() + clampedExpiry * 60 * 1000);
    const timer = setTimeout(() => this._expire(id), clampedExpiry * 60 * 1000);
    timer.unref();
    this._downloads.set(id, { filePath: zipPath, filename, expiresAt, timer });

    return {
      url: `${this._publicBaseUrl.replace(/\/$/, '')}/fs-dl/${id}`,
      expiresAt: expiresAt.toISOString(),
      filename,
      sizeBytes,
    };
  }

  _writeZip(sourcePath, isDirectory, zipPath) {
    return new Promise((resolve, reject) => {
      const output = createWriteStream(zipPath);
      const archive = new ZipArchive({ zlib: { level: 9 } });

      output.on('close', resolve);
      archive.on('error', reject);
      output.on('error', reject);

      archive.pipe(output);
      if (isDirectory) {
        // Nests contents under a folder named after the source directory,
        // rather than dumping them at the zip root - friendlier on extract.
        archive.directory(sourcePath, path.basename(sourcePath));
      } else {
        archive.file(sourcePath, { name: path.basename(sourcePath) });
      }
      archive.finalize();
    });
  }

  /**
   * Looks up a download id. Returns null for both an unknown and an expired
   * id - the HTTP route treats them identically (plain 404) so an outside
   * observer can't distinguish "never existed" from "expired".
   * @param {string} id
   * @returns {{ filePath: string, filename: string } | null}
   */
  get(id) {
    const entry = this._downloads.get(id);
    if (!entry) return null;
    if (entry.expiresAt.getTime() <= Date.now()) {
      this._expire(id);
      return null;
    }
    return entry;
  }

  async _expire(id) {
    const entry = this._downloads.get(id);
    if (!entry) return;
    this._downloads.delete(id);
    clearTimeout(entry.timer);
    await fs.rm(entry.filePath, { force: true }).catch(() => {});
  }
}
