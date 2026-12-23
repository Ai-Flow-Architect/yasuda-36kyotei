# 竹の試し画面（受注前・本番とは別）を Cloud Run で動かす。本番（Streamlit Cloud・master）とは関係しない。
# 使い方は同じフォルダの deploy.sh。Streamlit Cloud の packages.txt と同じ部品を入れる。
FROM python:3.12-slim

RUN apt-get update \
 && apt-get install -y --no-install-recommends libreoffice-writer fonts-noto-cjk fonts-ipaexfont \
 && rm -rf /var/lib/apt/lists/*

WORKDIR /app
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt
COPY . .

# 状況管理の記録は入れ物の中（再起動で消える＝画面の「控え（CSV）」で保存・読み戻し）
ENV KYOTEI_STATUS_PATH=/tmp/kyotei_status.json
# パスワードが取れない時は画面を開かない（app.py check_password）
ENV KYOTEI_PRODUCTION=1
EXPOSE 8080
CMD ["sh", "-c", "python -m streamlit run app.py --server.port ${PORT:-8080} --server.address 0.0.0.0 --server.headless true --browser.gatherUsageStats false"]
