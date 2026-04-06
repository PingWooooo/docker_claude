FROM node:20-slim

RUN apt-get update && apt-get install -y \
    git curl python3 python3-pip \
    --no-install-recommends \
    && rm -rf /var/lib/apt/lists/*

RUN useradd -m -u 1001 -s /bin/bash claude

RUN npm install -g @anthropic-ai/claude-code

RUN mkdir -p /workspace && chown claude:claude /workspace
RUN mkdir -p /home/claude/.claude/skills && chown -R claude:claude /home/claude/.claude

USER claude
WORKDIR /workspace
CMD ["claude"]