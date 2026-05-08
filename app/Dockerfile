FROM python:3.13
WORKDIR /app

RUN apt-get update && apt-get install -y nodejs npm && rm -rf /var/lib/apt/lists/*

COPY requirements.txt ./
RUN pip install --no-cache-dir -r requirements.txt

COPY . .

RUN npm install docx

EXPOSE 8080

RUN useradd -m -d /home/app app && chown -R app:app /app
USER app

CMD ["gunicorn", "app:app", "--bind", "0.0.0.0:8080"]