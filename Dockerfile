# Use an official Node.js runtime as a parent image
FROM node:18-alpine

# Install Caddy
RUN apk add --no-cache caddy

# Set the working directory to /app
WORKDIR /app

# Copy package.json and package-lock.json to the working directory
COPY server/package*.json ./

# Install any needed packages
RUN npm install

# Copy the rest of the application code to the working directory
COPY server/ ./

# Copy the Caddyfile
COPY server/Caddyfile /etc/caddy/Caddyfile

# Make port 3000 available to the world outside this container
EXPOSE 3000

# Run Caddy and the Node.js server
CMD ["sh", "-c", "caddy run & npm start"]
