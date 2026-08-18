FROM python:3.11-slim

RUN apt-get update && apt-get install -y --no-install-recommends \
    build-essential \
    ca-certificates \
 && rm -rf /var/lib/apt/lists/*

WORKDIR /app

# Copy requirements file and install
COPY requirements-processor.txt /app/requirements-processor.txt
RUN pip install --no-cache-dir -r /app/requirements-processor.txt

# Copy processor code and runner
COPY . /app
RUN chmod +x /app/processor_runner.sh

# Default entry: run the runner
CMD ["/app/processor_runner.sh"]
