# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Development Commands

- `npm install` - **ALWAYS run first** to install dependencies
- `npm start` - Start the MCP server
- `npm run auth-server` - Start the OAuth authentication server on port 3333 (**required for authentication**)
- `npm run test-mode` - Start the server in test mode with mock data
- `npm run inspect` - Use MCP Inspector to test the server interactively
- `npm test` - Run Jest tests
- `npx kill-port 3333` - Kill process using port 3333 if auth server won't start
- `MCP_TRANSPORT=http npm start` - Serve over Streamable HTTP instead of stdio (see Docker below)
- `docker compose up -d --build` - Run in Docker (HTTP transport, `mcp` network, data in `./data`)

## Architecture Overview

This is a modular MCP (Model Context Protocol) server that provides Claude with access to Microsoft 365 services:
- **Outlook** - Email, calendar, folders, rules
- **OneDrive** - Files, folders, sharing
- **To Do** - Lists, tasks, checklist items
- **Power Automate** - Flows, environments, runs

### Core Structure
- `index.js` - Main entry point that combines all module tools and handles MCP protocol; `createServer()` is shared by the stdio and HTTP transports (HTTP is stateless: fresh Server + transport per POST /mcp)
- `config.js` - Centralized configuration (API endpoints, scopes, field selections)
- `outlook-auth-server.js` - Standalone OAuth server for authentication flow

### Modules
Each module exports tools and handlers:
- `auth/` - OAuth 2.0 authentication with token management (Graph + Flow)
- `calendar/` - Calendar operations (list, create, accept, decline, delete events)
- `email/` - Email management (list, search, read, send, mark as read, drafts: create, reply, update, attach, send)
- `folder/` - Folder operations (list, create, move)
- `rules/` - Email rules management
- `onedrive/` - OneDrive operations (list, search, download, upload, share, folder ops)
- `todo/` - Microsoft To Do (list/create lists; list, get, create, update, complete, delete tasks; checklist items)
- `power-automate/` - Flow operations (list environments, list/run/toggle flows, run history)
- `utils/` - Shared utilities including Graph API client and OData helpers

### Key Components
- **Token Management**: Tokens stored in `~/.outlook-mcp-tokens.json` (both Graph and Flow tokens)
- **Graph API Client**: `utils/graph-api.js` handles Microsoft Graph API calls (Outlook, OneDrive)
- **Flow API Client**: `power-automate/flow-api.js` handles Power Automate API calls
- **Test Mode**: Mock data responses when `USE_TEST_MODE=true`
- **Modular Tools**: Each module exports tools array that gets combined in main server

## Authentication

### Graph API (Outlook + OneDrive)
1. Azure app registration required with permissions:
   - `Mail.Read`, `Mail.ReadWrite`, `Mail.Send`
   - `Calendars.Read`, `Calendars.ReadWrite`
   - `Contacts.Read`, `Files.Read`, `Files.ReadWrite`, `Tasks.ReadWrite`
   - `User.Read`, `offline_access`
   - The same list is requested at login and on refresh (`DEFAULT_GRAPH_SCOPES` in `config.js`, override with `MS_SCOPES`); keep them in one place
2. Start auth server: `npm run auth-server`
3. Use authenticate tool to get OAuth URL
4. Complete browser authentication
5. Tokens automatically stored and refreshed

### Power Automate (Optional)
- Requires separate Flow API scope: `https://service.flow.microsoft.com//.default`
- Flow tokens stored alongside Graph tokens in same token file
- Only solution-aware flows accessible via API
- Only manual trigger flows can be triggered

## Configuration

### Environment Variables
- **For .env file**: Use `MS_CLIENT_ID` and `MS_CLIENT_SECRET`
- **For Claude Desktop config**: Use `OUTLOOK_CLIENT_ID` and `OUTLOOK_CLIENT_SECRET`
- **Important**: Always use the client secret VALUE from Azure, not the Secret ID

- `OUTLOOK_MCP_DEBUG=true` - log full Graph URLs (search terms included) to stderr
- `OUTLOOK_MCP_ATTACHMENT_DIRS` - optional `:`-separated folders `add-attachment` may read local files from (hidden files/folders always refused)
- `MCP_TRANSPORT` - `stdio` (default) or `http`; HTTP uses `MCP_HTTP_HOST` (default 127.0.0.1), `MCP_HTTP_PORT` (default 3000) and optional `MCP_HTTP_TOKEN` (bearer token required on /mcp)
- Docker: `Dockerfile` + `compose.yaml`; `HOME=/data` so tokens live in the mounted `data/`. `.dockerignore` must keep excluding `.env` and `data/`
- Docker: `add-attachment` only reads local files from `/outbox`, a host folder shared with the client container and mounted read-only here
- Never write to stdout from code loaded by `index.js` (use `console.error`): stdout carries the MCP protocol

### Config Constants
- `GRAPH_API_ENDPOINT`: `https://graph.microsoft.com/v1.0/`
- `FLOW_API_ENDPOINT`: `https://api.flow.microsoft.com`
- `ONEDRIVE_UPLOAD_THRESHOLD`: 4MB (files larger need chunked upload)
- Default page size: 25, max results: 50 (list/search page up to `MAX_LIST_COUNT` = 500)

### Common Setup Issues
1. **Missing dependencies**: Always run `npm install` first
2. **Wrong secret**: Use Azure secret VALUE, not ID (AADSTS7000215 error)
3. **Auth server not running**: Start `npm run auth-server` before authenticating
4. **Port conflicts**: Use `npx kill-port 3333` if port is in use
5. **Sign-in page says "Don't navigate here directly"**: open `/auth`, not `/`, on the auth server
6. **OneDrive item has no download URL**: personal OneDrive drops `@microsoft.graph.downloadUrl` when it's listed in `$select`; fetch the item without `$select` to get it
7. **New scope not in effect** (e.g. after adding `Tasks.ReadWrite`): the stored token keeps its old scopes until you sign in again

## This fork and where it runs

- This is github.com/ojaisnielsen/outlook-mcp, a fork of ryaker/outlook-mcp. Push to the fork, never upstream (in a clone where `origin` is upstream, the fork's remote is `fork`). Work on a feature branch and open a PR on the fork; `main` is what gets deployed.
- Keep the extra tools (To Do, drafts, attachments, flags, list/search filters): they're used beyond email triage. Don't remove features.
- Personal Microsoft account: `MS_TENANT_ID=consumers`. The Azure client secret was created 2026-11-21 with a ~24-month lifetime; renew it in Azure and in `.env` before it expires.
- Production: a container on the owner's Synology NAS (`/volume1/docker/outlook-mcp`), HTTP transport on the private Docker network `mcp`, bearer token required, no published ports. Clients:
  - Claude Code in the `claude-rc` container: `http://outlook-mcp:3000/mcp`, tools `mcp__outlook__*`.
  - Claude Desktop in the `claude-desktop` container, through `mcp-stdio-bridge` (server key `outlook`), so cloud scheduled tasks see `mcp__remote-devices__outlook__*`. The email-triage skill depends on these names.
- Re-login on the NAS: see "Docker on a Synology NAS" in README.md (auth server in the container, SSH tunnel, sign in at `/auth`, restart the container).

## Test Mode

Set `USE_TEST_MODE=true` to use mock data instead of real API calls. Mock responses defined in:
- `utils/mock-data.js` - Graph API mocks
- `power-automate/flow-api.js` - Flow API mocks (inline)

## Error Handling

- Graph API auth failures: "UNAUTHORIZED" error
- Flow API auth failures: "FLOW_UNAUTHORIZED" error
- API errors include status codes and response details
- Token expiration triggers re-authentication flow
- Empty API responses handled gracefully
