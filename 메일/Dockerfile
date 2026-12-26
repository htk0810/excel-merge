FROM python:3.12-slim
RUN pip install --no-cache-dir openpyxl==3.1.5
WORKDIR /app
COPY 취합.py ./
COPY 메일/서비스.py 메일/대시보드.py ./메일/
CMD ["python", "-u", "메일/서비스.py"]
