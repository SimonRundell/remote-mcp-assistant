import { z } from 'zod';

/** Wraps a JSON-serializable result as MCP tool content. */
function asToolResult(value) {
  return { content: [{ type: 'text', text: JSON.stringify(value, null, 2) }] };
}

/** Wraps a thrown Error as an MCP tool error result instead of letting it bubble as a transport-level failure. */
function asToolError(err) {
  return { content: [{ type: 'text', text: err.message }], isError: true };
}

/**
 * Registers the filesystem tools on an MCP server instance. Shared between
 * the stdio entry point (src/filesystem/index.js, for Claude Code/Desktop)
 * and the HTTP entry point (src/filesystem/httpServer.js, for remote/browser
 * clients) so both expose identical tool behaviour. Every tool is confined
 * to the folders configured in `filesystem.allowedRoots` - see fsService.js.
 * @param {import('@modelcontextprotocol/sdk/server/mcp.js').McpServer} server
 * @param {import('./fsService.js').FilesystemService} filesystem
 * @param {import('./searchService.js').SearchService} search
 * @param {import('./downloadService.js').DownloadService} [downloads] Only available over HTTP - the stdio
 *   entry point has no public URL to hand back, so create_zip_download isn't registered there.
 */
export function registerTools(server, filesystem, search, downloads) {
  server.tool(
    'list_allowed_roots',
    'Lists the folder(s) this server is configured to access. Call this first if unsure what is reachable.',
    {},
    async () => asToolResult({ allowedRoots: filesystem.listAllowedRoots() })
  );

  server.tool(
    'search_files',
    'Searches file contents for text across the allowed folders (or a specific file/subfolder if path is given). ' +
      'Case-insensitive substring match by default; set regex: true for a regular expression. Understands Office Open ' +
      'XML documents (.docx/.xlsx/.pptx and macro-enabled/template variants) by extracting their text - NOT legacy ' +
      'pre-2007 binary .doc/.xls/.ppt, which are reported back as unreadable. Skips other binary files and common ' +
      'build/dependency folders (node_modules, .git, dist, bin, obj, etc). Set invert: true to instead list files that ' +
      'do NOT contain the query - e.g. "which worksheets are missing this link" - narrowed with extensions (e.g. ' +
      '["docx"]) so it only considers the file types you actually mean. Not a full indexer, so results can be ' +
      'truncated on very large trees (e.g. searching an entire drive without narrowing path).',
    {
      query: z.string().describe('Text to search for, or a regular expression if regex is true.'),
      path: z.string().optional().describe('Absolute path to scope the search to a file or folder. Defaults to every allowed root.'),
      regex: z.boolean().optional(),
      caseSensitive: z.boolean().optional(),
      extensions: z.array(z.string()).optional().describe('Restrict to these file extensions, e.g. ["docx", "xlsx"]. Defaults to every file type.'),
      invert: z.boolean().optional().describe('List files that do NOT contain query, instead of per-line matches. Strongly recommend pairing with extensions.'),
      maxResults: z.number().int().min(1).max(500).optional().describe('Defaults to 200.'),
    },
    async ({ query, path, regex, caseSensitive, extensions, invert, maxResults }) => {
      try {
        return asToolResult(await search.search(query, { path, regex, caseSensitive, extensions, invert, maxResults }));
      } catch (err) {
        return asToolError(err);
      }
    }
  );

  server.tool(
    'list_directory',
    'Lists the immediate contents (files and subfolders) of a directory.',
    { path: z.string().describe('Absolute path to the directory, inside one of the allowed roots.') },
    async ({ path }) => {
      try {
        return asToolResult(await filesystem.listDirectory(path));
      } catch (err) {
        return asToolError(err);
      }
    }
  );

  server.tool(
    'read_file',
    'Reads a file\'s contents. Use encoding "base64" for binary files (images, etc); defaults to "utf-8" text.',
    {
      path: z.string().describe('Absolute path to the file, inside one of the allowed roots.'),
      encoding: z.enum(['utf-8', 'base64']).optional(),
    },
    async ({ path, encoding }) => {
      try {
        return asToolResult({ path, content: await filesystem.readFile(path, encoding) });
      } catch (err) {
        return asToolError(err);
      }
    }
  );

  server.tool(
    'write_file',
    'Creates a new file or overwrites an existing one, creating any missing parent folders. ' +
      'Use encoding "base64" to write binary content; defaults to "utf-8" text.',
    {
      path: z.string().describe('Absolute path to the file, inside one of the allowed roots.'),
      content: z.string().describe('File content (plain text, or base64 if encoding is "base64").'),
      encoding: z.enum(['utf-8', 'base64']).optional(),
    },
    async ({ path, content, encoding }) => {
      try {
        return asToolResult(await filesystem.writeFile(path, content, encoding));
      } catch (err) {
        return asToolError(err);
      }
    }
  );

  server.tool(
    'create_directory',
    'Creates a directory, including any missing parent folders.',
    { path: z.string().describe('Absolute path to the directory, inside one of the allowed roots.') },
    async ({ path }) => {
      try {
        return asToolResult(await filesystem.createDirectory(path));
      } catch (err) {
        return asToolError(err);
      }
    }
  );

  server.tool(
    'delete_file',
    'Permanently deletes a single file. Cannot be undone through this tool. Refuses to delete directories - use delete_directory for that.',
    { path: z.string().describe('Absolute path to the file, inside one of the allowed roots.') },
    async ({ path }) => {
      try {
        return asToolResult(await filesystem.deleteFile(path));
      } catch (err) {
        return asToolError(err);
      }
    }
  );

  server.tool(
    'delete_directory',
    'Permanently deletes a directory. Cannot be undone through this tool. Non-empty directories require recursive: true.',
    {
      path: z.string().describe('Absolute path to the directory, inside one of the allowed roots.'),
      recursive: z.boolean().optional().describe('Required to delete a non-empty directory and everything inside it.'),
    },
    async ({ path, recursive }) => {
      try {
        return asToolResult(await filesystem.deleteDirectory(path, recursive));
      } catch (err) {
        return asToolError(err);
      }
    }
  );

  server.tool(
    'move_path',
    'Moves or renames a file or directory. Both the source and destination must be inside the allowed roots.',
    {
      sourcePath: z.string().describe('Current absolute path.'),
      destinationPath: z.string().describe('New absolute path.'),
    },
    async ({ sourcePath, destinationPath }) => {
      try {
        return asToolResult(await filesystem.movePath(sourcePath, destinationPath));
      } catch (err) {
        return asToolError(err);
      }
    }
  );

  if (downloads) {
    server.tool(
      'create_zip_download',
      'Zips a file or folder and returns a time-limited download link (default 15 minutes, max 120) that works in any ' +
        'browser - no login or token needed, just the link itself, so treat it like any shareable link. The zip is deleted ' +
        'once the link expires.',
      {
        path: z.string().describe('Absolute path to the file or folder to zip, inside one of the allowed roots.'),
        expiryMinutes: z.number().int().min(1).max(120).optional().describe('How long the link stays valid. Defaults to 15.'),
      },
      async ({ path, expiryMinutes }) => {
        try {
          return asToolResult(await downloads.createZipDownload(path, expiryMinutes));
        } catch (err) {
          return asToolError(err);
        }
      }
    );
  }
}
