# ProLon Log Viewer: one static page served by nginx, running as a non-root user.
# Log files are parsed in the browser; nginx only lists/serves the logs/ folder.
FROM nginxinc/nginx-unprivileged:1.27-alpine

COPY nginx.conf /etc/nginx/conf.d/default.conf
COPY prolon-log-viewer.html /usr/share/nginx/html/index.html

EXPOSE 8080
HEALTHCHECK --interval=30s --timeout=3s --retries=3 \
  CMD wget -qO- http://127.0.0.1:8080/healthz || exit 1
