# 1. Start with a lightweight Python machine
FROM python:3.11-slim

# 2. Install LibreOffice and fonts (Essential for PDF conversion)
# We combine commands to keep the 'machine' smaller
RUN apt-get update && apt-get install -y \
    libreoffice \
    fonts-liberation \
    libxml2-dev \
    redis-server \
    && apt-get clean && rm -rf /var/lib/apt/lists/*

# 3. Set up your working directory
WORKDIR /app

# 4. Copy only requirements first (this speeds up future builds)
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

# 5. Copy the rest of your folders (python-excel, python-pdf, app.py, etc.)
COPY . .

# 6. Tell the machine which port to use (Render's default is 10000)
ENV PORT=10000
EXPOSE 10000

# 7. Start the app using Gunicorn (The professional way to run Flask)
CMD ["sh", "-c", "redis-server --daemonize yes && gunicorn --bind 0.0.0.0:10000 --timeout 120 --workers 2 app:app"]