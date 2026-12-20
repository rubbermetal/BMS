# Wine's VBScript engine, only for running test/run.vbs on Linux (see run.sh).
FROM debian:stable-slim
ENV WINEPREFIX=/wine WINEDEBUG=-all WINEDLLOVERRIDES="mscoree,mshtml=" WINEARCH=win64
RUN apt-get update \
 && apt-get install -y --no-install-recommends wine wine64 \
 && rm -rf /var/lib/apt/lists/* \
 && wineboot -i && wineserver -w
