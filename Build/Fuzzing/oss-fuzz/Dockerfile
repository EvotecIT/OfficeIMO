# OSS-Fuzz build image for OfficeIMO. Copy this folder to projects/officeimo in google/oss-fuzz.
FROM gcr.io/oss-fuzz-base/base-builder
RUN apt-get update && apt-get install -y --no-install-recommends libicu-dev zip && rm -rf /var/lib/apt/lists/*
RUN git clone --depth 1 https://github.com/EvotecIT/OfficeIMO officeimo
RUN git clone https://github.com/Metalnem/libfuzzer-dotnet \
    && git -C libfuzzer-dotnet checkout --quiet bd39d4e88d715ab460a929943645be2a186cde52
# The SDK named in the repository's global.json.
RUN curl -fsSL https://dot.net/v1/dotnet-install.sh -o dotnet-install.sh \
    && bash dotnet-install.sh --jsonfile officeimo/global.json --install-dir /usr/share/dotnet \
    && rm dotnet-install.sh
ENV PATH=/usr/share/dotnet:/root/.dotnet/tools:$PATH \
    DOTNET_CLI_TELEMETRY_OPTOUT=1 \
    DOTNET_NOLOGO=1
WORKDIR officeimo
COPY build.sh $SRC/
