FROM node:24-alpine AS builder

WORKDIR /app

COPY package*.json ./
RUN npm ci

COPY . .
RUN npm run generate
RUN npm run build

FROM node:24-alpine AS release

WORKDIR /app

COPY --from=builder /app/package*.json ./

ENV NODE_ENV=production
RUN npm ci --ignore-scripts --omit=dev

COPY --from=builder /app/dist /app/dist

# The process holds tenant-scoped Graph credentials, so it runs as the unprivileged
# `node` user. /app is handed to it because the server may write runtime state
# (the token cache, the selected account) to the working directory.
RUN chown -R node:node /app
USER node

ENTRYPOINT ["node", "dist/index.js"]

# Askii runs one copy of this image for all its Microsoft 365 products; the
# tools grow with each product (test/gateway-tool-list.test.ts holds the list).
# --org-mode registers the SharePoint site tools, which carry work-account
# scopes only; it adds nothing to onedrive now that the sensitivity-labels tool
# (Files.Read.All, admin consent) is out of that preset. The mail preset is
# whole: Askii's Outlook connector reads and sends mail. Teams is the
# teams-chat preset (work-account scopes, so --org-mode registers it too):
# chats and channels, read and send, not upstream's 69-tool teams preset.
# Never --allowed-scopes: /authorize must pass on the scope each AskiiMall
# service asks for. --enable-dynamic-registration: mcpo registers each service
# through /register, and upstream turns Dynamic Client Registration off by
# default since v0.185.0.
CMD ["--http", "0.0.0.0:3000", "-v", "--preset", "onedrive,sharepoint,mail,teams-chat", "--org-mode", "--enable-dynamic-registration"]
