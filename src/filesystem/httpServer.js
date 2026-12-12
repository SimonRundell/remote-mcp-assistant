import { timingSafeEqual } from 'crypto';
import express from 'express';
import { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js';
import { StreamableHTTPServerTransport } from '@modelcontextprotocol/sdk/server/streamableHttp.js';
import { loadConfig, loadOrCreateAuthToken } from '../config.js';
import { FilesystemService } from './fsService.js';
import { SearchService } from './searchService.js';
import { DownloadService } from './downloadService.js';
import { registerTools } from './tools.js';

// Remote entry point for clients that can't spawn a local stdio process
// (e.g. claude.ai in a browser), reached via an Apache reverse proxy on the
// LAN in front of this. Deliberately does NOT use the SDK's
// createMcpExpressApp() helper: that applies DNS-rebinding protection which
// only allows Host: localhost/127.0.0.1, and would reject every proxied
// request (whose Host header is the public hostname, not localhost).
// The bearer token below is the real auth boundary here instead - plus the
// allowedRoots confinement in fsService.js, since this token (unlike the
// Outlook one) grants filesystem read/write/delete.

const { allowedRoots, publicBaseUrl } = loadConfig();
const authToken = loadOrCreateAuthToken('filesystem');
const filesystem = new FilesystemService(allowedRoots);
const search = new SearchService(filesystem);
const downloads = new DownloadService(filesystem, publicBaseUrl);
await downloads.resetOnStartup();
const PORT = process.env.PORT ?? 8788;

console.log(`Auth token (paste into claude.ai's custom connector as "Authorization: Bearer ${authToken}"):`);
console.log(authToken);
console.log(`Allowed roots: ${allowedRoots.join(', ') || '(none configured)'}`);

/** Rejects requests without a valid `Authorization: Bearer <token>` header. */
function requireAuth(req, res, next) {
  const expected = `Bearer ${authToken}`;
  const provided = req.headers['authorization'] ?? '';
  const expectedBuf = Buffer.from(expected);
  const providedBuf = Buffer.from(provided);
  const ok = expectedBuf.length === providedBuf.length && timingSafeEqual(expectedBuf, providedBuf);
  if (!ok) {
    res.status(401).json({ jsonrpc: '2.0', error: { code: -32001, message: 'Unauthorized' }, id: null });
    return;
  }
  next();
}

const app = express();

// Registered *before* requireAuth deliberately: this route is reached by a
// browser following a plain link, which can't attach a custom Authorization
// header. Its security instead comes from the id itself being an unguessable
// 256-bit value handed out only via create_zip_download, time-limited, and
// never logged anywhere (see DownloadService).
app.get('/fs-dl/:id', (req, res) => {
  const entry = downloads.get(req.params.id);
  if (!entry) {
    res.status(404).type('text/plain').send('This download link has expired or does not exist.');
    return;
  }
  res.download(entry.filePath, entry.filename, err => {
    if (err) {
      console.error('Error serving download:', err);
      if (!res.headersSent) {
        res.status(500).type('text/plain').send('Could not read the archive.');
      }
    }
  });
});

app.use(requireAuth);
app.use(express.json());

app.post('/mcp', async (req, res) => {
  const server = new McpServer({ name: 'filesystem-mcp', version: '1.0.0' });
  registerTools(server, filesystem, search, downloads);

  try {
    // Stateless mode (sessionIdGenerator: undefined): a fresh server+transport
    // per request - there's no multi-turn session state to preserve.
    const transport = new StreamableHTTPServerTransport({ sessionIdGenerator: undefined });
    await server.connect(transport);
    await transport.handleRequest(req, res, req.body);
    res.on('close', () => {
      transport.close();
      server.close();
    });
  } catch (err) {
    console.error('Error handling MCP request:', err);
    if (!res.headersSent) {
      res.status(500).json({ jsonrpc: '2.0', error: { code: -32603, message: 'Internal server error' }, id: null });
    }
  }
});

for (const method of ['get', 'delete']) {
  app[method]('/mcp', (req, res) => {
    res.status(405).json({ jsonrpc: '2.0', error: { code: -32000, message: 'Method not allowed.' }, id: null });
  });
}

app.listen(PORT, () => {
  console.log(`filesystem-mcp HTTP server listening on http://127.0.0.1:${PORT}/mcp`);
});
