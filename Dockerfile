# Greek Office — multi-stage, multi-arch (amd64 / arm64).
# The editors are the Euro-Office ones (AGPL-3.0), taken from their official image at a fixed
# digest and run entirely in the browser. Only static files end up in the final image.
#
# 64-bit only: the upstream image has no 32-bit ARM build.

ARG EDITORS_IMAGE=ghcr.io/euro-office/documentserver@sha256:cf72abbbd8a1b2ab0516eb5f5a486c826debe763e1b73cf287d332443d03e486
ARG NODE_IMAGE=node:22-alpine
ARG NGINX_IMAGE=nginxinc/nginx-unprivileged:1.29-alpine

# ---------- 1. the editors as published upstream (Document Server 9.3.10) ----------
FROM --platform=$BUILDPLATFORM ${EDITORS_IMAGE} AS upstream
# Writes the font list and previews the editors need. "true": there are no services to restart.
RUN documentserver-generate-allfonts.sh true

# ---------- 2. npm packages ----------
FROM --platform=$BUILDPLATFORM ${NODE_IMAGE} AS packages
WORKDIR /src
ENV NODE_OPTIONS=--max-old-space-size=3072 \
    npm_config_fund=false \
    npm_config_audit=false \
    npm_config_update_notifier=false
# --ignore-scripts: no package may run install hooks.
COPY frontend/package.json frontend/package-lock.json ./
RUN npm ci --ignore-scripts --include=dev

# ---------- 3. prepare the editor files for this app ----------
FROM packages AS prepare
COPY --from=upstream /var/www/euro-office/documentserver/web-apps           /upstream/web-apps
COPY --from=upstream /var/www/euro-office/documentserver/sdkjs              /upstream/sdkjs
COPY --from=upstream /var/www/euro-office/documentserver/fonts              /upstream/fonts
COPY --from=upstream /var/www/euro-office/documentserver/dictionaries       /upstream/dictionaries
COPY --from=upstream /var/www/euro-office/documentserver/document-templates /upstream/document-templates
COPY --from=upstream /var/www/euro-office/documentserver/license            /upstream/license
COPY --from=upstream /var/www/euro-office/documentserver/LICENSE            /upstream/LICENSE
COPY --from=upstream /var/www/euro-office/documentserver/LICENSE-CC.txt     /upstream/LICENSE-CC.txt
COPY --from=upstream /var/www/euro-office/documentserver/NOTICE             /upstream/NOTICE
COPY --from=upstream /var/www/euro-office/documentserver/3rd-Party.txt      /upstream/3rd-Party.txt
COPY frontend/office ./office
RUN node office/prepare.mjs --from /upstream --out /editors

# The prepared files alone, for `npm run dev` (frontend/office/fetch.sh).
FROM scratch AS editors
COPY --from=prepare /editors /

# ---------- 4. build the app ----------
FROM packages AS build
COPY frontend/ ./
COPY --from=prepare /editors /editors
# The editors go in a folder named after their contents (see office/prepare.mjs).
# Text, WebAssembly and font files are stored compressed only: nginx serves the .gz as it is
# (and unpacks it for the rare client that cannot), which keeps the image small and the CPU idle.
RUN dir="$(node -p "require('/editors/version.json').dir")" \
 && VITE_OFFICE_DIR="$dir" npm run build \
 && mv /editors "dist/$dir" \
 && find dist -type f -size +1k \
        ! -name '*.png' ! -name '*.jpg' ! -name '*.gif' ! -name '*.webp' ! -name '*.woff' ! -name '*.woff2' \
        ! -name '*.docx' ! -name '*.xlsx' ! -name '*.pptx' ! -name 'index.html' \
        -path "dist/$dir/*" -exec gzip -9 -n {} + \
 && find dist/assets -type f \( -name '*.js' -o -name '*.css' -o -name '*.svg' -o -name '*.wasm' \
        -o -name '*.ttf' -o -name '*.otf' \) -size +1k -exec gzip -9 -k -n {} + \
 && chmod -R a=rX,u+w dist

# ---------- 5. runtime ----------
FROM ${NGINX_IMAGE}

LABEL org.opencontainers.image.title="Greek Office" \
      org.opencontainers.image.description="Word, Excel and PowerPoint editors that run in the browser; documents never leave it." \
      org.opencontainers.image.source="https://github.com/GeorgeAndreouGA/agora-office" \
      org.opencontainers.image.licenses="AGPL-3.0-only"

USER root

RUN rm -rf /etc/nginx/conf.d/* /docker-entrypoint.d/* /usr/share/nginx/html/* \
 && mkdir -p /etc/nginx/snippets \
 && (apk del --no-cache apk-tools >/dev/null 2>&1 || true)

COPY docker/nginx.conf             /etc/nginx/nginx.conf
COPY docker/security-headers.conf  /etc/nginx/snippets/security-headers.conf
COPY docker/editor-headers.conf    /etc/nginx/snippets/editor-headers.conf
COPY docker/entrypoint.sh          /usr/local/bin/greek-entrypoint.sh
# Root-owned and read-only for the nginx user, as set in the build stage.
COPY --chown=0:0 --from=build /src/dist /usr/share/nginx/html
COPY LICENSE NOTICE                /usr/share/nginx/html/

# (No recursive chmod of the content: it would store the editor files a second time.)
RUN chown -R root:root /etc/nginx /usr/local/bin/greek-entrypoint.sh \
 && chmod -R a=rX,u+w /etc/nginx \
 && chmod 644 /usr/share/nginx/html/LICENSE /usr/share/nginx/html/NOTICE \
 && chmod 755 /usr/local/bin/greek-entrypoint.sh

USER 101:101
EXPOSE 8080
STOPSIGNAL SIGQUIT
HEALTHCHECK --interval=30s --timeout=3s --start-period=10s --retries=3 \
  CMD wget -q -O /dev/null http://127.0.0.1:8080/healthz || exit 1


ENTRYPOINT ["/usr/local/bin/greek-entrypoint.sh"]
CMD ["nginx", "-g", "daemon off;"]
