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

# Symbol, Webdings et Wingdings du projet Wine (LGPL 2.1). docbuilder lit les dossiers dans l'ordre alphabétique et
# garde la première police d'un nom : « site » passe avant « wine », et une police ajoutée par le site l'emporte.
ARG WINE=https://raw.githubusercontent.com/wine-mirror/wine/wine-11.0
# « ADD --chmod=644 » créerait un dossier que personne ne peut parcourir.
RUN mkdir /usr/share/fonts/wine && echo "$WINE/fonts" > /usr/share/fonts/wine/ORIGIN
ADD --chmod=644 --checksum=sha256:d79da0fbd9a9f3cf806059bb1f2c9d7ce43dd9e3e4c7d4dcc5d9f2759b81196f \
  $WINE/fonts/symbol.ttf /usr/share/fonts/wine/
ADD --chmod=644 --checksum=sha256:bbaf4df7911928cbb196fc48f1c7237f68aba2aec3e53c01761b89fdd038ac7a \
  $WINE/fonts/webdings.ttf /usr/share/fonts/wine/
ADD --chmod=644 --checksum=sha256:cf5784b53e365ecfad1661b8b23d133effa1d3b54fb7a51137c8a9548f0db08e \
  $WINE/fonts/wingding.ttf /usr/share/fonts/wine/
ADD --chmod=644 --checksum=sha256:ae025f125a5d639f0f7abe5146efa1e3d7453cc10b744b2910806fa3f46626ef \
  $WINE/LICENSE /usr/share/fonts/wine/
ADD --chmod=644 --checksum=sha256:e237fa56668030e928551ddd60f05df5fe957f75eab874bbd017e085ed722e7c \
  $WINE/COPYING.LIB /usr/share/fonts/wine/

# docbuilder écrit l'index des polices à côté de son programme. L'image est en lecture seule et le site
# peut ajouter des polices : l'index est donc écrit en mémoire, à chaque démarrage.
RUN cd /opt/engine/server/FileConverter/bin \
    && sed -i 's#\./AllFonts\.js#/run/fonts/AllFonts.js#' DoctRenderer.config \
    && grep -q '<allfonts>/run/fonts/AllFonts.js</allfonts>' DoctRenderer.config

COPY --chmod=755 x2t.sh /opt/engine/server/FileConverter/bin/x2t
# Demandé par l'AGPL. Tout nouveau changement d'un fichier du moteur doit y être ajouté, avec sa date.
COPY MODIFICATIONS.txt /opt/engine/
COPY *.py document.js /opt/adapter/
USER 10001:10001
ENTRYPOINT ["python3", "-B", "/opt/adapter/engine_adapter.py"]
