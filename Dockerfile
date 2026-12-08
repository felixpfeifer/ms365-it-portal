FROM node:24-bookworm-slim AS build
WORKDIR /app
COPY package.json package-lock.json ./
RUN npm ci
COPY index.html redirect.html tsconfig.json vite.config.ts playwright.config.ts ./
COPY src ./src
COPY server ./server
COPY defaults ./defaults
COPY tests/e2e ./tests/e2e
RUN VITE_HOSTED_BUILD=1 npm run build

FROM node:24-bookworm-slim
WORKDIR /app
ENV NODE_ENV=production
COPY package.json ./
COPY --from=build /app/dist ./dist
COPY --from=build /app/server ./server
COPY --from=build /app/src/config/chart.ts /app/src/config/rankingRules.ts ./src/config/
COPY --from=build /app/defaults ./defaults
RUN mkdir user_data && chown node:node user_data
USER node
EXPOSE 8080
CMD ["node", "server/index.ts"]
