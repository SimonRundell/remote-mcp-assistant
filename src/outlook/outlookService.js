import { execFile } from 'child_process';
import { promisify } from 'util';
import { fileURLToPath } from 'url';
import path from 'path';

const execFileAsync = promisify(execFile);

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const HELPER_PATH = path.join(
  __dirname, '..', '..', 'helper', 'bin', 'Release', 'net8.0-windows10.0.19041.0', 'OutlookCalendarHelper.exe'
);

/**
 * Reads and writes the signed-in Outlook desktop profile's default calendar
 * (and drafts emails) via a compiled C# COM automation helper. Reads are
 * cached for a configurable TTL so repeated tool calls don't re-launch the
 * helper/Outlook each time; writes invalidate that cache so the next read
 * reflects the change immediately.
 */
export class OutlookCalendarService {
  /**
   * @param {number} cacheTtlMinutes How long to reuse a fetched window before re-querying Outlook.
   * @param {{ windowDaysBack?: number, windowDaysForward?: number }} [options]
   *   Width of the single wide window fetched from Outlook and cached; individual
   *   listEvents() calls filter this cached set down to their own requested range.
   */
  constructor(cacheTtlMinutes, { windowDaysBack = 7, windowDaysForward = 180 } = {}) {
    this._cacheTtlMs = cacheTtlMinutes * 60 * 1000;
    this._windowDaysBack = windowDaysBack;
    this._windowDaysForward = windowDaysForward;
    this._cache = null;
    this._cachedAt = 0;
  }

  /**
   * Invokes the compiled COM helper with the given verb/args and parses its
   * JSON stdout.
   * @param {string} verb
   * @param {string[]} args
   * @returns {Promise<any>}
   */
  async _runHelper(verb, args) {
    let stdout;
    try {
      const result = await execFileAsync(
        HELPER_PATH,
        [verb, ...args],
        { windowsHide: true, maxBuffer: 20 * 1024 * 1024, timeout: 30000 }
      );
      stdout = result.stdout;
    } catch (err) {
      const detail = err.stderr?.trim() || err.message;
      throw new Error(`Outlook COM automation failed (${verb}): ${detail}`);
    }
    return JSON.parse(stdout || 'null');
  }

  /**
   * Returns the cached wide-window event list, re-querying Outlook if the
   * cache is missing or stale.
   * @returns {Promise<Array<object>>}
   */
  async _getRawEvents() {
    const isStale = !this._cache || Date.now() - this._cachedAt > this._cacheTtlMs;
    if (isStale) {
      const rangeStart = new Date(Date.now() - this._windowDaysBack * 24 * 60 * 60 * 1000);
      const rangeEnd = new Date(Date.now() + this._windowDaysForward * 24 * 60 * 60 * 1000);
      const parsed = await this._runHelper('list-events', [
        '--start', rangeStart.toISOString(), '--end', rangeEnd.toISOString(),
      ]);
      this._cache = Array.isArray(parsed) ? parsed : [parsed];
      this._cachedAt = Date.now();
    }
    return this._cache;
  }

  /** Forces the next read to re-query Outlook instead of using the cached window. */
  _invalidateCache() {
    this._cache = null;
  }

  /**
   * Lists cached events overlapping the given date range.
   * @param {Date} rangeStart
   * @param {Date} rangeEnd
   * @returns {Promise<Array<object>>}
   */
  async listEvents(rangeStart, rangeEnd) {
    const raw = await this._getRawEvents();
    return raw
      .filter(e => new Date(e.start) <= rangeEnd && new Date(e.end) >= rangeStart)
      .sort((a, b) => new Date(a.start) - new Date(b.start));
  }

  /**
   * Creates a new calendar appointment.
   * @param {{ subject: string, start: Date, end?: Date, location?: string, body?: string, allDay?: boolean }} event
   * @returns {Promise<object>} The created event.
   */
  async createEvent({ subject, start, end, location, body, allDay }) {
    const args = ['--subject', subject, '--start', start.toISOString()];
    if (end) args.push('--end', end.toISOString());
    if (location) args.push('--location', location);
    if (body) args.push('--body', body);
    if (allDay) args.push('--all-day');

    const created = await this._runHelper('create-event', args);
    this._invalidateCache();
    return created;
  }

  /**
   * Updates fields on an existing calendar appointment. Only provided fields are changed.
   * @param {{ id: string, subject?: string, start?: Date, end?: Date, location?: string, body?: string }} patch
   * @returns {Promise<object>} The updated event.
   */
  async updateEvent({ id, subject, start, end, location, body }) {
    const args = ['--id', id];
    if (subject) args.push('--subject', subject);
    if (start) args.push('--start', start.toISOString());
    if (end) args.push('--end', end.toISOString());
    if (location) args.push('--location', location);
    if (body) args.push('--body', body);

    const updated = await this._runHelper('update-event', args);
    this._invalidateCache();
    return updated;
  }

  /**
   * Deletes a calendar appointment.
   * @param {string} id
   * @returns {Promise<object>} `{ deleted: true, id }`.
   */
  async deleteEvent(id) {
    const result = await this._runHelper('delete-event', ['--id', id]);
    this._invalidateCache();
    return result;
  }

  /**
   * Creates a draft email in Outlook's Drafts folder. Never sends - the
   * human reviews and sends it themselves from Outlook.
   * @param {{ to: string, subject: string, body: string }} draft
   * @returns {Promise<object>} `{ saved: true, to, subject }`.
   */
  async composeEmailDraft({ to, subject, body }) {
    return this._runHelper('compose-email', ['--to', to, '--subject', subject, '--body', body]);
  }
}
