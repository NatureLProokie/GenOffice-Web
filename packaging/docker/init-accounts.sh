#!/bin/sh
# The application owns just its schema. psql reads the generated key locally;
# it is never passed as a command-line option or printed by the entrypoint.
psql -X -v ON_ERROR_STOP=1 --username postgres --dbname genoffice <<'SQL'
\set office_password `cat /login/password`
CREATE ROLE office_app LOGIN PASSWORD :'office_password';
REVOKE ALL ON DATABASE genoffice FROM PUBLIC;
GRANT CONNECT ON DATABASE genoffice TO office_app;
CREATE SCHEMA office_app AUTHORIZATION office_app;
ALTER ROLE office_app SET search_path = office_app;
SQL
