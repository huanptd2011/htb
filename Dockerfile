FROM nginx:alpine

# Study content is provided by the read-only Modules volume in docker-compose.yml.
COPY *.html /usr/share/nginx/html/
COPY Library/assets/ /usr/share/nginx/html/Library/assets/
COPY Library/data/ /usr/share/nginx/html/Library/data/
COPY Library/nginx.conf /etc/nginx/conf.d/default.conf
RUN mkdir -p /usr/share/nginx/html/Modules

EXPOSE 80
