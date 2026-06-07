# World Bank Pink Sheet MCP connector — for public hosting. No API key needed.
FROM python:3.12-slim
WORKDIR /app
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt
COPY server.py .
ENV MCP_TRANSPORT=http HOST=0.0.0.0
# Free + keyless. The Pink Sheet download URL drifts occasionally; if it 404s,
# set WORLDBANK_PINK_URL to the current xlsx link from
#   worldbank.org/en/research/commodity-markets
# Optional: WORLDBANK_CACHE_TTL (seconds, default 43200), WORLDBANK_RANGE_YEARS.
# PORT is injected by the host; the server binds to it automatically.
CMD ["python", "server.py"]
