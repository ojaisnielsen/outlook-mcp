FROM node:22-bookworm-slim

# Match the NAS user that owns the data/ folder (Synology: first admin 1026, group users 100)
ARG PUID=1026
ARG PGID=100

WORKDIR /app

COPY package.json package-lock.json ./
RUN npm ci --omit=dev && npm cache clean --force

COPY . .

# Tokens live in $HOME/.outlook-mcp-tokens.json, so HOME is the mounted volume
RUN (getent group "${PGID}" || groupadd -g "${PGID}" mcp) \
    && useradd -u "${PUID}" -g "${PGID}" -d /data -M -s /usr/sbin/nologin mcp \
    && mkdir -p /data && chown "${PUID}:${PGID}" /data

ENV NODE_ENV=production \
    HOME=/data \
    MCP_TRANSPORT=http \
    MCP_HTTP_HOST=0.0.0.0 \
    MCP_HTTP_PORT=3000

USER ${PUID}:${PGID}
VOLUME /data
EXPOSE 3000

CMD ["node", "index.js"]
