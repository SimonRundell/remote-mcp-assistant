import { readFileSync, writeFileSync } from 'fs';
import { randomBytes } from 'crypto';
import { fileURLToPath } from 'url';
import path from 'path';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const CONFIG_PATH = path.join(__dirname, '..', '.config.json');

function readConfigFile() {
  try {
    return JSON.parse(readFileSync(CONFIG_PATH, 'utf-8'));
  } catch {
    return {};
  }
}

/**
 * Loads shared server configuration from .config.json.
 * @returns {{ cacheTtlMinutes: number, allowedRoots: string[] }}
 */
export function loadConfig() {
  const fileConfig = readConfigFile();
  return {
    cacheTtlMinutes: fileConfig.cacheTtlMinutes ?? 5,
    allowedRoots: fileConfig.filesystem?.allowedRoots ?? [],
  };
}

/**
 * Returns a capability's bearer auth token from .config.json, generating and
 * persisting a new random one on first run. Each capability (outlook,
 * filesystem) gets its own token under `<capability>AuthToken` so one can be
 * rotated/revoked without affecting the other. Only used by the HTTP entry
 * points - the stdio servers (Claude Code/Desktop) never need network auth,
 * so this doesn't run (or write to the config file) for those.
 * @param {'outlook' | 'filesystem'} capability
 * @returns {string}
 */
export function loadOrCreateAuthToken(capability) {
  const key = `${capability}AuthToken`;
  const fileConfig = readConfigFile();
  if (fileConfig[key]) return fileConfig[key];

  const authToken = randomBytes(32).toString('hex');
  writeFileSync(CONFIG_PATH, JSON.stringify({ ...fileConfig, [key]: authToken }, null, 2));
  return authToken;
}
