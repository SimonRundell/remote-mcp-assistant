#!/usr/bin/env node
import { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js';
import { StdioServerTransport } from '@modelcontextprotocol/sdk/server/stdio.js';
import { loadConfig } from '../config.js';
import { FilesystemService } from './fsService.js';
import { SearchService } from './searchService.js';
import { registerTools } from './tools.js';

const { allowedRoots } = loadConfig();
const filesystem = new FilesystemService(allowedRoots);
const search = new SearchService(filesystem);

const server = new McpServer({ name: 'filesystem-mcp', version: '1.0.0' });
registerTools(server, filesystem, search);

const transport = new StdioServerTransport();
await server.connect(transport);
