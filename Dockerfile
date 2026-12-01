# syntax=docker/dockerfile:1
# The shim: a Node server plus the pinned WordCraft web editor. Listens on 9980 (internal, for
# Nextcloud: richdocuments' wopi_url) and 9990 (public, for browsers: public_wopi_url).

# The build stage runs on the builder's own platform: what it produces (JavaScript, the editor's static
# files, production node_modules with no native addons) is the same for every target. The last step
# fails the build if a dependency ever brings a native addon, which would be built for the wrong platform.
FROM --platform=$BUILDPLATFORM docker.io/library/node:24.22.3-bookworm@sha256:49f7adaf9f1574bc45c20ea317139b39a59d7e758d0e93745e112fd85cb42623 AS build
WORKDIR /src
RUN corepack enable
COPY package.json pnpm-lock.yaml ./
RUN pnpm install --frozen-lockfile
COPY editor.lock.json ./
COPY scripts ./scripts
RUN pnpm fetch-editor
COPY tsconfig.json tsconfig.build.json ./
COPY src ./src
COPY host ./host
RUN pnpm build && pnpm prune --prod \
 && if find node_modules -name '*.node' | grep .; then echo 'native addon in node_modules' >&2; exit 1; fi

# Upstream WordCraft's command line, for /cool/convert-to (thumbnails, PDF). Checksum-pinned.
FROM docker.io/library/node:24.22.3-bookworm@sha256:49f7adaf9f1574bc45c20ea317139b39a59d7e758d0e93745e112fd85cb42623 AS cli
ARG TARGETARCH
WORKDIR /cli
COPY cli.lock.json ./
RUN url=$(node -p "require('./cli.lock.json').assets['${TARGETARCH}'].url") \
 && sum=$(node -p "require('./cli.lock.json').assets['${TARGETARCH}'].sha256") \
 && curl -fsSL "$url" -o wordcraft.tar.gz \
 && echo "$sum  wordcraft.tar.gz" | sha256sum -c - \
 && tar -xzf wordcraft.tar.gz --wildcards --strip-components=2 '*/bin/wordcraft-cli' \
 && ./wordcraft-cli --version

FROM docker.io/library/node:24.22.3-bookworm-slim@sha256:873f586f3794f52281bd039bf02c048a0be08fde619338f9941bad1eb6b34530
ENV NODE_ENV=production DATA_DIR=/data WORDCRAFT_CLI=/opt/wordcraft/wordcraft-cli
WORKDIR /app
COPY --from=build /src/package.json ./
COPY --from=build /src/node_modules ./node_modules
COPY --from=build /src/dist ./dist
COPY --from=build /src/editor ./editor
COPY --from=cli /cli/wordcraft-cli /opt/wordcraft/wordcraft-cli
COPY LICENSE NOTICE ./
RUN mkdir -p /data && chown node:node /data
USER node
VOLUME /data
EXPOSE 9980 9990
CMD ["node", "dist/server.js"]
