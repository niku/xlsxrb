FROM ruby:4.1

ARG USERNAME=vscode
ARG USER_UID=1000
ARG USER_GID=$USER_UID

# Create a non-root user (vscode) with passwordless sudo privileges
# following Microsoft's Dev Container guidelines to prevent file permission conflicts.
RUN apt-get update && apt-get install -y sudo ca-certificates \
    # Check if GID already exists, otherwise create it
    && if [ "$(getent group ${USER_GID})" ]; then \
    echo "GID ${USER_GID} already exists."; \
    else \
    groupadd --gid ${USER_GID} ${USERNAME}; \
    fi \
    # Check if UID already exists, otherwise create user
    && if [ "$(getent passwd ${USER_UID})" ]; then \
    echo "UID ${USER_UID} already exists."; \
    else \
    useradd --uid ${USER_UID} --gid ${USER_GID} -m ${USERNAME} -s /bin/bash; \
    fi \
    # Grant passwordless sudo permissions
    && echo "${USERNAME} ALL=(root) NOPASSWD:ALL" > /etc/sudoers.d/${USERNAME} \
    && chmod 0440 /etc/sudoers.d/${USERNAME} \
    && apt-get clean && rm -rf /var/lib/apt/lists/*

# Install .NET SDK for E2E testing with Open-XML-SDK.
# Use dotnet-install so the container works on both arm64 and amd64 hosts.
RUN apt-get update && apt-get install -y curl ca-certificates && \
    curl -sSL https://dot.net/v1/dotnet-install.sh -o /tmp/dotnet-install.sh && \
    bash /tmp/dotnet-install.sh --channel 10.0 --quality ga --install-dir /usr/share/dotnet && \
    ln -s /usr/share/dotnet/dotnet /usr/bin/dotnet && \
    rm -f /tmp/dotnet-install.sh && \
    apt-get clean && rm -rf /var/lib/apt/lists/*

# Install LibreOffice, python3-uno, poppler-utils, ImageMagick, and fonts for Visual Examples/VRT
RUN apt-get update && apt-get install -y \
    libreoffice-calc \
    python3-uno \
    poppler-utils \
    imagemagick \
    fonts-liberation \
    fonts-noto-cjk \
    brotli \
    && apt-get clean && rm -rf /var/lib/apt/lists/*

# Install Node.js, Playwright, and Chromium for Live Playground E2E smoke tests (`rake doc:e2e`)
ENV PLAYWRIGHT_BROWSERS_PATH=/ms-playwright
RUN apt-get update && apt-get install -y nodejs npm \
    && mkdir -p /workspaces /ms-playwright \
    && npm install --prefix /workspaces --no-save playwright \
    && /workspaces/node_modules/.bin/playwright install-deps chromium \
    && /workspaces/node_modules/.bin/playwright install chromium \
    && chmod -R a+rX /workspaces/node_modules /ms-playwright \
    && apt-get clean && rm -rf /var/lib/apt/lists/*

# Pre-create the workspace folder and the mount point of the history volume, and assign ownership to
# the vscode user. A new volume takes the owner of the folder that it is mounted on.
RUN mkdir -p /workspaces/xlsxrb /commandhistory && chown -R ${USERNAME}:${USERNAME} /workspaces /commandhistory
ENV HISTFILE=/commandhistory/.bash_history PROMPT_COMMAND="history -a"

# Set up the workspace
USER ${USERNAME}
WORKDIR /workspaces/xlsxrb

# Pre-download NuGet packages for the Open XML SDK runner to the NuGet cache
COPY --chown=vscode:vscode vendor/sdk_runner/sdk_runner.csproj ./vendor/sdk_runner/
RUN dotnet restore vendor/sdk_runner/sdk_runner.csproj

# Install gems (Respect Gemfile.lock, maintain correct user ownership)
COPY --chown=vscode:vscode Gemfile xlsxrb.gemspec ./
COPY --chown=vscode:vscode lib/xlsxrb/version.rb ./lib/xlsxrb/
RUN bundle install

# Copy the remaining project application files
COPY --chown=vscode:vscode . .
