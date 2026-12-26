# ==============================================================================
# LocalOffice — Pure Static Multi-Stage Production Dockerfile
# Builds:
#   1. ONLYOFFICE 9.3 static frontend assets (web-apps / sdkjs / fonts / plugins)
#   2. cryptpad/onlyoffice-x2t-wasm WebAssembly converter (zero backend server)
#   3. LocalOffice React 19 + Material 3 Expressive PWA shell
#   4. Lean Nginx static server (zero server-side document processing)
# ==============================================================================

ARG DS_VERSION=9.3.1
ARG X2T_RELEASE=v9.3.2%2B4

# ------------------------------------------------------------------------------
# Stage 1: Extract static frontend assets from ONLYOFFICE DocumentServer image
# ------------------------------------------------------------------------------
FROM onlyoffice/documentserver:${DS_VERSION} AS onlyoffice-assets

# Generate AllFonts.js & themes.js cleanly without starting DocumentServer
RUN documentserver-generate-allfonts.sh false

# Inject Material 3 Expressive custom interface themes
COPY onlyoffice-skin/themes/*.json /var/www/onlyoffice/documentserver/web-apps/apps/common/main/resources/themes/

# Materialize api.js from template for pure-static serving
RUN cp /var/www/onlyoffice/documentserver/web-apps/apps/api/documents/api.js.tpl \
       /var/www/onlyoffice/documentserver/web-apps/apps/api/documents/api.js

# ------------------------------------------------------------------------------
# Stage 2: Fetch prebuilt x2t-wasm converter from CryptPad releases
# ------------------------------------------------------------------------------
FROM alpine:3.21 AS x2t-assets
ARG X2T_RELEASE
RUN apk add --no-cache curl unzip gzip \
 && mkdir -p /x2t \
 && curl -fSL "https://github.com/cryptpad/onlyoffice-x2t-wasm/releases/download/${X2T_RELEASE}/x2t.zip" -o /tmp/x2t.zip \
 && unzip -q /tmp/x2t.zip -d /x2t \
 && rm -f /tmp/x2t.zip \
 && find /x2t -type f \( -name "*.wasm" -o -name "*.js" \) -exec gzip -k -9 {} \;

# ------------------------------------------------------------------------------
# Stage 3: Build LocalOffice M3 Expressive PWA frontend
# ------------------------------------------------------------------------------
FROM node:22-alpine AS web-builder
WORKDIR /app

RUN corepack enable && corepack prepare pnpm@latest --activate
COPY package.json pnpm-workspace.yaml ./
RUN pnpm install
COPY . .
RUN pnpm build

# ------------------------------------------------------------------------------
# Stage 4: Pure Static Nginx Server (1 vCPU / 512MB RAM capable)
# ------------------------------------------------------------------------------
FROM nginx:1.27-alpine AS final

COPY deploy/nginx.conf /etc/nginx/conf.d/default.conf
COPY --from=web-builder /app/dist /usr/share/nginx/html

# Mount ONLYOFFICE static runtime under /vendor/onlyoffice
COPY --from=onlyoffice-assets /var/www/onlyoffice/documentserver/fonts         /usr/share/nginx/html/vendor/onlyoffice/fonts
COPY --from=onlyoffice-assets /var/www/onlyoffice/documentserver/sdkjs         /usr/share/nginx/html/vendor/onlyoffice/sdkjs
COPY --from=onlyoffice-assets /var/www/onlyoffice/documentserver/web-apps      /usr/share/nginx/html/vendor/onlyoffice/web-apps
COPY --from=onlyoffice-assets /var/www/onlyoffice/documentserver/sdkjs-plugins /usr/share/nginx/html/vendor/onlyoffice/sdkjs-plugins

# Mount x2t-wasm converter under /vendor/x2t
COPY --from=x2t-assets /x2t /usr/share/nginx/html/vendor/x2t

EXPOSE 80
CMD ["nginx", "-g", "daemon off;"]
