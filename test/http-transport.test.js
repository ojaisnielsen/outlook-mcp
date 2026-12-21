const http = require('http');
const request = require('supertest');
const { createHttpHandler, TOOLS } = require('../index');

const MCP_HEADERS = {
  Accept: 'application/json, text/event-stream',
  'Content-Type': 'application/json'
};

const initialize = {
  jsonrpc: '2.0',
  id: 1,
  method: 'initialize',
  params: {
    protocolVersion: '2025-06-18',
    capabilities: {},
    clientInfo: { name: 'jest', version: '1.0.0' }
  }
};

const toolsList = { jsonrpc: '2.0', id: 2, method: 'tools/list', params: {} };

function app(options) {
  return http.createServer(createHttpHandler(options));
}

beforeEach(() => jest.spyOn(console, 'error').mockImplementation(() => {}));
afterEach(() => console.error.mockRestore());

describe('HTTP transport', () => {
  it('answers initialize', async () => {
    const res = await request(app()).post('/mcp').set(MCP_HEADERS).send(initialize);
    expect(res.status).toBe(200);
    expect(res.body.id).toBe(1);
    expect(res.body.result.serverInfo.name).toBeTruthy();
    expect(res.body.result.capabilities.tools).toBeDefined();
    // stateless: no session is handed out
    expect(res.headers['mcp-session-id']).toBeUndefined();
  });

  it('lists tools without a prior initialize on the same server', async () => {
    const res = await request(app()).post('/mcp').set(MCP_HEADERS).send(toolsList);
    expect(res.status).toBe(200);
    const names = res.body.result.tools.map(t => t.name);
    expect(names).toEqual(TOOLS.map(t => t.name));
    expect(names).toContain('list-emails');
  });

  it('serves consecutive requests with fresh transports', async () => {
    const server = app();
    await request(server).post('/mcp').set(MCP_HEADERS).send(initialize).expect(200);
    await request(server).post('/mcp').set(MCP_HEADERS).send(toolsList).expect(200);
  });

  it('rejects GET and DELETE on /mcp with 405', async () => {
    await request(app()).get('/mcp').expect(405);
    await request(app()).delete('/mcp').expect(405);
  });

  it('rejects invalid JSON with a parse error', async () => {
    const res = await request(app()).post('/mcp').set(MCP_HEADERS).send('{not json');
    expect(res.status).toBe(400);
    expect(res.body.error.code).toBe(-32700);
  });

  it('returns 404 for unknown paths', async () => {
    await request(app()).get('/nope').expect(404);
  });

  it('reports health on /healthz', async () => {
    const res = await request(app({ token: 'secret' })).get('/healthz');
    expect(res.status).toBe(200);
    expect(res.body).toEqual({ status: 'ok' });
  });

  describe('with MCP_HTTP_TOKEN', () => {
    const server = () => app({ token: 'secret' });

    it('rejects a missing Authorization header', async () => {
      const res = await request(server()).post('/mcp').set(MCP_HEADERS).send(initialize);
      expect(res.status).toBe(401);
      expect(res.headers['www-authenticate']).toBe('Bearer');
    });

    it('rejects a wrong token', async () => {
      await request(server()).post('/mcp').set(MCP_HEADERS)
        .set('Authorization', 'Bearer wrong').send(initialize).expect(401);
    });

    it('rejects a non-bearer scheme', async () => {
      await request(server()).post('/mcp').set(MCP_HEADERS)
        .set('Authorization', 'Basic secret').send(initialize).expect(401);
    });

    it('accepts the right token', async () => {
      const res = await request(server()).post('/mcp').set(MCP_HEADERS)
        .set('Authorization', 'Bearer secret').send(toolsList);
      expect(res.status).toBe(200);
      expect(res.body.result.tools.length).toBe(TOOLS.length);
    });
  });
});
