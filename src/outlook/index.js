#!/usr/bin/env node
import { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js';
import { StdioServerTransport } from '@modelcontextprotocol/sdk/server/stdio.js';
import { loadConfig } from '../config.js';
import { OutlookCalendarService } from './outlookService.js';
import { registerTools } from './tools.js';

const { cacheTtlMinutes } = loadConfig();
const calendar = new OutlookCalendarService(cacheTtlMinutes);

const server = new McpServer({ name: 'outlook-calendar-mcp', version: '1.0.0' });
registerTools(server, calendar);

const transport = new StdioServerTransport();
await server.connect(transport);
