# Keeper Teams App Dockerfile
FROM node:24-slim

# Set working directory
WORKDIR /app

# Set environment variables
ENV NODE_ENV=production

# Install curl for health checks
RUN apt-get update && apt-get install -y --no-install-recommends \
    curl \
    && rm -rf /var/lib/apt/lists/*

# Copy package files first (for better caching)
COPY package*.json ./

# Install dependencies (production only)
RUN npm ci --omit=dev && npm cache clean --force

# Copy application code
COPY . .

# Create data directory for persistence (conversation references, etc.)
# and make it writable by the non-root runtime user (node, uid/gid 1000)
RUN mkdir -p /app/data && \
    chown -R 1000:1000 /app/data

# Expose ports (3978 for app, 3979 for health check)
EXPOSE 3978 3979

# Health check (uses dedicated health check port)
HEALTHCHECK --interval=30s --timeout=10s --start-period=15s --retries=3 \
  CMD curl -f http://localhost:3979/api/health || exit 1

# Run the application as a numeric non-root user
USER 1000:1000
CMD ["npm", "start"]
