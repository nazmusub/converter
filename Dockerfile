FROM node:22-slim

# Install required system dependencies: Java + LibreOffice
USER root
RUN apt-get update && \
    apt-get install -y --no-install-recommends \
    # Java for Tabula
    openjdk-17-jre-headless \
    # LibreOffice and fonts
    libreoffice \
    libreoffice-writer \
    libreoffice-common \
    fonts-opensymbol \
    hyphen-fr \
    hyphen-de \
    hyphen-en-us \
    hyphen-it \
    hyphen-ru \
    fonts-dejavu \
    fonts-dejavu-core \
    fonts-dejavu-extra \
    fonts-noto \
    fonts-freefont-ttf \
    fonts-liberation \
    fonts-liberation2 \
    fonts-lmodern \
    && apt-get clean && rm -rf /var/lib/apt/lists/*

# Set working directory
WORKDIR /app

# Copy package files and install dependencies
COPY package*.json ./
RUN npm install --production

# Copy all project files including tabula.jar
COPY . .

# Create directories and set correct permissions
RUN mkdir -p /app/uploads /app/temp_conversions && \
    chown -R node:node /app

# Switch to non-root user for safety
USER node

# Expose app port
EXPOSE 3000

# Start the Node.js server
CMD ["node", "index.js"]
