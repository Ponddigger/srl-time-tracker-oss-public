# SRL Time Tracker — the app has zero dependencies, so this image stays tiny.
# There is deliberately no `pip install` step: everything uses Python's stdlib.
FROM python:3.12-slim

WORKDIR /app

# The whole app is these two files.
COPY app.py index.html ./

# Where srl.db and the Excel export live. docker-compose mounts the host's
# ./data over this folder, so the real data survives rebuilds.
RUN mkdir -p /app/data

EXPOSE 8765

# -u = unbuffered output, so the startup banner and any print() show up
# immediately in `docker compose logs` instead of sitting in a buffer.
CMD ["python3", "-u", "app.py"]
