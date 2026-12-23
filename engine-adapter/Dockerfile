# Versions figées des deux moteurs, avec le même adaptateur moteur. Seul le moteur choisi est téléchargé.
ARG ENGINE
FROM onlyoffice/documentserver:10.0.0.1@sha256:ca17889f10b11141cc6441836aebdd2835cf3e1b49681b2fd6e155c94b7850b3 AS engine-onlyoffice
FROM ghcr.io/euro-office/documentserver:v9.3.10@sha256:cf72abbbd8a1b2ab0516eb5f5a486c826debe763e1b73cf287d332443d03e486 AS engine-euro-office
# Échec sur cette ligne : COMUTATOR_ENGINE doit valoir onlyoffice ou euro-office.
FROM engine-${ENGINE} AS engine
# « All rights reserved », sans licence libre déclarée.
RUN rm /var/www/*/documentserver/core-fonts/ASC.ttf
# x2t.sh prend sa place dans l'image finale, et le lance sous ce nom.
RUN cd /var/www/*/documentserver/server/FileConverter/bin && mv x2t x2t.bin

# Seul docbuilder est repris, avec ses scripts, ses licences et ses polices libres. Le serveur web,
# la base de données et les polices Microsoft de l'image ONLYOFFICE n'entrent pas dans l'image finale.
FROM python:3.12-slim@sha256:d348349087e79cfc52b4a3eda389c62ff9cee8f71f01cafb9e0f4e3e7eb70c14
COPY --from=engine /var/www/*/documentserver/server/FileConverter/bin /opt/engine/server/FileConverter/bin
COPY --from=engine /var/www/*/documentserver/sdkjs /opt/engine/sdkjs
COPY --from=engine /var/www/*/documentserver/web-apps/vendor/xregexp /opt/engine/web-apps/vendor/xregexp
COPY --from=engine /var/www/*/documentserver/core-fonts /usr/share/fonts/engine
COPY --from=engine /var/www/*/documentserver/license /opt/engine/license
COPY --from=engine /var/www/*/documentserver/LICENSE* /var/www/*/documentserver/3rd-Party.txt \
  /var/www/*/documentserver/document-templates/new/default/new.docx /opt/engine/

# docbuilder écrit l'index des polices à côté de son programme. L'image est en lecture seule et le site
# peut ajouter des polices : l'index est donc écrit en mémoire, à chaque démarrage.
RUN cd /opt/engine/server/FileConverter/bin \
    && sed -i 's#\./AllFonts\.js#/run/fonts/AllFonts.js#' DoctRenderer.config \
    && grep -q '<allfonts>/run/fonts/AllFonts.js</allfonts>' DoctRenderer.config

COPY --chmod=755 x2t.sh /opt/engine/server/FileConverter/bin/x2t
COPY *.py document.js /opt/adapter/
USER 10001:10001
ENTRYPOINT ["python3", "-B", "/opt/adapter/engine_adapter.py"]
