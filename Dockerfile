FROM python:3.12-slim
# PDF download is off by default. To turn it on, build with WITH_PDF=1 (installs
# LibreOffice, ~650 MB more) and set ENABLE_PDF: "1" in docker-compose.yml.
ARG WITH_PDF=0
COPY web/fonts.conf web/fix_font.py /tmp/pdf/
RUN if [ "$WITH_PDF" = "1" ]; then \
      apt-get update \
      && apt-get install -y --no-install-recommends libreoffice-writer-nogui fonts-adf-gillius fonts-dejavu-core \
      && rm -rf /var/lib/apt/lists/* \
      && cp /tmp/pdf/fonts.conf /etc/fonts/local.conf \
      && pip install --no-cache-dir fonttools && python3 /tmp/pdf/fix_font.py \
      && pip uninstall -y fonttools && fc-cache -f; \
    fi && rm -rf /tmp/pdf
WORKDIR /app
COPY cli/gameday.py cli/
COPY cli/templates/*.docx cli/templates/
COPY web/server.py web/wouwolves_logo.svg web/
# HOME=/tmp: LibreOffice needs somewhere writable for its settings
ENV HOST=0.0.0.0 PORT=8000 PYTHONUNBUFFERED=1 HOME=/tmp
USER nobody
EXPOSE 8000
CMD ["python3", "web/server.py"]
