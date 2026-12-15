# Use a Node.js base image to run the npm commands
FROM node:24-alpine AS build_stage

# Set the working directory inside the container
WORKDIR /app

# Copy package manifests and install dependencies
COPY package*.json ./
RUN npm install --omit=optional

# Copy the rest of the application source code
COPY . .

# Build the production distribution into 'dist'
RUN npm run clean && npm run dist

# -----------------------------------------------------------------------------

# Use the official Tomcat image for the final production environment
FROM tomcat:11.0.30-jre17-temurin AS final_stage

# Copy the built files from the 'dist/public' directory of the build stage
# into the correct location in the Tomcat webapps directory.
COPY --from=build_stage /app/dist/public /usr/local/tomcat/webapps/ROOT/
COPY --from=build_stage /app/dist/server.xml /usr/local/tomcat/conf/server.xml

# Clean up any default Tomcat files if they are not needed
RUN rm -rf /usr/local/tomcat/webapps/ROOT/WEB-INF/ \
    /usr/local/tomcat/webapps/ROOT/*.jsp

# Expose the Tomcat ports
EXPOSE 8080 3000

ARG KEYSTORE_PASS=""
RUN if [ -n "$KEYSTORE_PASS" ]; then \
      echo "Generating SSL certificates..."; \
      keytool -genkey -alias tomcat -keyalg RSA -keystore /usr/local/tomcat/conf/localhost-rsa.jks \
        -storetype JKS -storepass "${KEYSTORE_PASS}" -keypass "${KEYSTORE_PASS}" -validity 365 \
        -dname "CN=localhost, OU=IT, O=MyCompany, L=MyCity, ST=MyState, C=US"; \
      chmod a+r /usr/local/tomcat/conf/localhost-rsa.jks; \
    fi

ARG account=tomcat
RUN addgroup --system ${account} && adduser ${account} --system && \
    adduser ${account} ${account}

USER ${account}
