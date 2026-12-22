# Même adaptateur pour ONLYOFFICE Docs Community et Euro-Office : seule l'image du moteur change.
ARG ENGINE_IMAGE
FROM ${ENGINE_IMAGE} AS engine
# « All rights reserved », sans licence libre déclarée.
RUN rm /var/www/*/documentserver/core-fonts/ASC.ttf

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

# Le premier lancement de docbuilder indexe les polices dans son propre dossier : le faire ici
# évite un premier document lent et permet la lecture seule. Il ouvre un modèle vierge, car
# CreateFile échoue avec Euro-Office (Euro-Office/DocumentServer#709).
RUN printf '%s\n' 'builder.OpenFile("/opt/engine/new.docx", "");' \
      'builder.SaveFile("docx", "/tmp/init.docx");' 'builder.CloseFile();' > /tmp/init.docbuilder \
    && /opt/engine/server/FileConverter/bin/docbuilder /tmp/init.docbuilder \
    && test -s /tmp/init.docx \
    && rm /tmp/init.*

COPY docbuilder_engine.py phase0.py /opt/adapter/
USER 10001:10001
ENTRYPOINT ["python3", "-B", "/opt/adapter/phase0.py"]
