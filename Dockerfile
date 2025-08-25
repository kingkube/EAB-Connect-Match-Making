FROM node:20-alpine

# Install build deps for better-sqlite3
RUN apk add --no-cache python3 make g++

WORKDIR /app

COPY package*.json ./
RUN npm install --production

COPY . .

# Create volume mount for SQLite data
VOLUME ["/data"]

# Ensure db path exists
RUN mkdir -p /data && touch /data/data.db

ENV NODE_ENV=production

EXPOSE 3000

CMD ["node", "server.js"]
