#!/usr/bin/env node
/**
 * M365 Assistant MCP Server - Main entry point
 *
 * A Model Context Protocol server that provides access to
 * Microsoft 365 services (Outlook, OneDrive, To Do, Power Automate)
 * through the Microsoft Graph API and Flow API.
 */
const crypto = require('crypto');
const http = require('http');
const path = require('path');
// Load MS_CLIENT_ID / MS_CLIENT_SECRET etc. from the .env next to this file.
// quiet: dotenv must never write to stdout, which carries the MCP protocol.
require('dotenv').config({ path: path.join(__dirname, '.env'), quiet: true });

const { Server } = require("@modelcontextprotocol/sdk/server/index.js");
const { StdioServerTransport } = require("@modelcontextprotocol/sdk/server/stdio.js");
const { StreamableHTTPServerTransport } = require("@modelcontextprotocol/sdk/server/streamableHttp.js");
const config = require('./config');

// Import module tools
const { authTools } = require('./auth');
const { calendarTools } = require('./calendar');
const { emailTools } = require('./email');
const { folderTools } = require('./folder');
const { rulesTools } = require('./rules');
const { onedriveTools } = require('./onedrive');
const { powerAutomateTools } = require('./power-automate');
const { todoTools } = require('./todo');

// Combine all tools
const TOOLS = [
  ...authTools,
  ...calendarTools,
  ...emailTools,
  ...folderTools,
  ...rulesTools,
  ...onedriveTools,
  ...todoTools,
  ...powerAutomateTools
];

// Largest JSON-RPC body accepted over HTTP
const MAX_HTTP_BODY_BYTES = 10 * 1024 * 1024;

/**
 * Create an MCP server with all tools registered. Shared by the stdio and
 * HTTP transports (HTTP builds a fresh one per request).
 */
function createServer() {
  const server = new Server(
    { name: config.SERVER_NAME, version: config.SERVER_VERSION },
    {
      capabilities: {
        tools: {}
      }
    }
  );

  server.fallbackRequestHandler = handleRequest;
  return server;
}

// Handle all requests
// Handle all requests
async function handleRequest(request) {
  try {
    const { method, params, id } = request;
    console.error(`REQUEST: ${method} [${id}]`);
    
    // Initialize handler
    if (method === "initialize") {
      console.error(`INITIALIZE REQUEST: ID [${id}]`);
      return {
        protocolVersion: "2025-11-25",
        capabilities: {
          tools: {}
        },
        serverInfo: { name: config.SERVER_NAME, version: config.SERVER_VERSION }
      };
    }
    
    // Tools list handler
    if (method === "tools/list") {
      console.error(`TOOLS LIST REQUEST: ID [${id}]`);
      console.error(`TOOLS COUNT: ${TOOLS.length}`);
      console.error(`TOOLS NAMES: ${TOOLS.map(t => t.name).join(', ')}`);
      
      return {
        tools: TOOLS.map(tool => ({
          name: tool.name,
          description: tool.description,
          inputSchema: tool.inputSchema
        }))
      };
    }
    
    // Required empty responses for other capabilities
    if (method === "resources/list") return { resources: [] };
    if (method === "prompts/list") return { prompts: [] };
    
    // Tool call handler
    if (method === "tools/call") {
      try {
        const { name, arguments: args = {} } = params || {};
        
        console.error(`TOOL CALL: ${name}`);
        
        // Find the tool handler
        const tool = TOOLS.find(t => t.name === name);
        
        if (tool && tool.handler) {
          return await tool.handler(args);
        }
        
        // Tool not found
        return {
          error: {
            code: -32601,
            message: `Tool not found: ${name}`
          }
        };
      } catch (error) {
        console.error(`Error in tools/call:`, error);
        return {
          error: {
            code: -32603,
            message: `Error processing tool call: ${error.message}`
          }
        };
      }
    }
    
    // For any other method, return method not found
    return {
      error: {
        code: -32601,
        message: `Method not found: ${method}`
      }
    };
  } catch (error) {
    console.error(`Error in fallbackRequestHandler:`, error);
    return {
      error: {
        code: -32603,
        message: `Error processing request: ${error.message}`
      }
    };
  }
}

/**
 * Read and JSON-parse a request body, up to MAX_HTTP_BODY_BYTES.
 */
function readJsonBody(req) {
  return new Promise((resolve, reject) => {
    const chunks = [];
    let size = 0;
    req.on('data', chunk => {
      size += chunk.length;
      if (size > MAX_HTTP_BODY_BYTES) {
        reject(Object.assign(new Error('Request body too large'), { status: 413 }));
        req.destroy();
        return;
      }
      chunks.push(chunk);
    });
    req.on('end', () => {
      try {
        resolve(JSON.parse(Buffer.concat(chunks).toString('utf8')));
      } catch (error) {
        reject(Object.assign(new Error('Parse error: invalid JSON'), { status: 400, rpcCode: -32700 }));
      }
    });
    req.on('error', reject);
  });
}

function sendJson(res, status, body, headers = {}) {
  res.writeHead(status, { 'Content-Type': 'application/json', ...headers });
  res.end(JSON.stringify(body));
}

function sendRpcError(res, status, code, message, headers) {
  sendJson(res, status, { jsonrpc: '2.0', error: { code, message }, id: null }, headers);
}

// Constant-time comparison of a presented bearer token with the expected one
function tokenMatches(presented, expected) {
  const hash = value => crypto.createHash('sha256').update(value).digest();
  return crypto.timingSafeEqual(hash(presented), hash(expected));
}

/**
 * Build the HTTP request listener for the Streamable HTTP transport.
 * Stateless: every POST /mcp gets a fresh Server + transport.
 *
 * @param {object} [options]
 * @param {string} [options.token] - if set, require "Authorization: Bearer <token>" on /mcp
 */
function createHttpHandler({ token } = {}) {
  return async (req, res) => {
    const { pathname } = new URL(req.url, 'http://localhost');

    if (pathname === '/healthz') {
      if (req.method !== 'GET' && req.method !== 'HEAD') {
        return sendJson(res, 405, { error: 'Method not allowed' }, { Allow: 'GET, HEAD' });
      }
      return sendJson(res, 200, { status: 'ok' });
    }

    if (pathname !== '/mcp') {
      return sendJson(res, 404, { error: 'Not found' });
    }

    if (token) {
      const match = /^Bearer\s+(.+)$/i.exec(req.headers.authorization || '');
      if (!match || !tokenMatches(match[1].trim(), token)) {
        return sendRpcError(res, 401, -32001, 'Unauthorized', { 'WWW-Authenticate': 'Bearer' });
      }
    }

    // Stateless: no SSE stream to open (GET) and no session to end (DELETE)
    if (req.method !== 'POST') {
      return sendRpcError(res, 405, -32000, 'Method not allowed', { Allow: 'POST' });
    }

    let body;
    try {
      body = await readJsonBody(req);
    } catch (error) {
      return sendRpcError(res, error.status || 400, error.rpcCode || -32600, error.message);
    }

    const server = createServer();
    const transport = new StreamableHTTPServerTransport({
      sessionIdGenerator: undefined,
      enableJsonResponse: true
    });
    res.on('close', () => {
      transport.close().catch(() => {});
      server.close().catch(() => {});
    });

    try {
      await server.connect(transport);
      await transport.handleRequest(req, res, body);
    } catch (error) {
      console.error(`Error handling HTTP request:`, error);
      if (!res.headersSent) {
        sendRpcError(res, 500, -32603, 'Internal server error');
      }
    }
  };
}

function startStdio() {
  // stdin closing means the client went away; only meaningful in stdio mode
  // (in a container stdin is closed from the start).
  process.stdin.on('end', () => shutdown('stdin end'));

  const transport = new StdioServerTransport();
  createServer().connect(transport)
    .then(() => console.error(`${config.SERVER_NAME} connected and listening`))
    .catch(error => {
      console.error(`Connection error: ${error.message}`);
      process.exit(1);
    });
}

function startHttp() {
  const host = process.env.MCP_HTTP_HOST || '127.0.0.1';
  const port = parseInt(process.env.MCP_HTTP_PORT || '3000', 10);
  const token = process.env.MCP_HTTP_TOKEN || undefined;

  if (!token) {
    console.error('WARNING: MCP_HTTP_TOKEN is not set; /mcp accepts unauthenticated requests');
  }

  const httpServer = http.createServer(createHttpHandler({ token }));
  httpServer.on('error', error => {
    console.error(`HTTP server error: ${error.message}`);
    process.exit(1);
  });
  httpServer.listen(port, host, () => {
    console.error(`${config.SERVER_NAME} listening on http://${host}:${port}/mcp`);
  });
}

// Shut down cleanly when the client stops us or closes stdin, so no
// orphaned server processes pile up.
function shutdown(reason) {
  console.error(`${reason} received, shutting down`);
  process.exit(0);
}

if (require.main === module) {
  const mode = (process.env.MCP_TRANSPORT || 'stdio').toLowerCase();
  if (mode !== 'stdio' && mode !== 'http') {
    console.error(`Unknown MCP_TRANSPORT "${process.env.MCP_TRANSPORT}" (expected stdio or http)`);
    process.exit(1);
  }

  console.error(`STARTING ${config.SERVER_NAME.toUpperCase()} MCP SERVER (${mode})`);
  console.error(`Test mode is ${config.USE_TEST_MODE ? 'enabled' : 'disabled'}`);

  process.on('SIGTERM', () => shutdown('SIGTERM'));
  process.on('SIGINT', () => shutdown('SIGINT'));

  if (mode === 'http') {
    startHttp();
  } else {
    startStdio();
  }
}

module.exports = { createServer, createHttpHandler, TOOLS };
