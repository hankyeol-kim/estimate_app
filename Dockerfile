FROM python:3.11-slim

# LibreOffice + 한글 폰트 설치
RUN apt-get update && apt-get install -y \
    libreoffice \
    fonts-nanum \
    fonts-nanum-coding \
    fonts-nanum-extra \
    --no-install-recommends \
    && apt-get clean \
    && rm -rf /var/lib/apt/lists/* \
    && fc-cache -fv

WORKDIR /app

COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

COPY . .

EXPOSE 5000

CMD ["python", "app.py"]
