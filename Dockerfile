# syntax=docker/dockerfile:1

# ---- Build stage ------------------------------------------------------
# Produces the static production bundle (dist/) — the same artifact
# `npm run build` produces for any other HTTPS static host (docs/deployment.md).
FROM node:22-alpine AS builder
WORKDIR /app

COPY package.json package-lock.json ./
# --ignore-scripts: none of the packages needed to run webpack require a
# postinstall step, and this skips native-module builds (e.g. keytar, pulled
# in transitively by office-addin-debugging/dev-settings — dev-only CLI
# tools never invoked by `npm run build`) that would otherwise need extra
# system libraries in the image. Also hardens the build against malicious
# postinstall scripts in the dependency tree (A5).
RUN npm ci --ignore-scripts

COPY . .
RUN npm run build

# ---- Runtime stage ------------------------------------------------------
# Office.js is loaded from the Microsoft CDN at runtime (CLAUDE.md B6) —
# never bundled. This image serves only the built static assets; there is
# no server-side process, secret, or dependency in this stage.
FROM nginxinc/nginx-unprivileged:1.27-alpine AS runtime

COPY --from=builder /app/dist /usr/share/nginx/html
COPY docker/nginx.conf.template /etc/nginx/templates/default.conf.template

ENV PORT=8080
EXPOSE 8080

HEALTHCHECK --interval=30s --timeout=3s --start-period=5s \
  CMD wget -qO- "http://127.0.0.1:${PORT}/health/live" || exit 1
