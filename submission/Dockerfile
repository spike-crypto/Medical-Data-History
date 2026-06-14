FROM mysql:8.0

ENV MYSQL_DATABASE=project_medical_data_history

# Auto-import on first container start
COPY medical_data_history_queries.sql /docker-entrypoint-initdb.d/

# Also keep a copy accessible for manual use
COPY medical_data_history_queries.sql /opt/project/medical_data_history_queries.sql

WORKDIR /opt/project

