# Builds OfficeIMO for an offline security audit. Build from the repository root:
#   docker build -f .oss-scanner/Dockerfile -t officeimo-audit .
# Restore and the SDK download need the network; everything after the build runs offline with --no-restore.
FROM ubuntu:24.04

ENV DEBIAN_FRONTEND=noninteractive \
    DOTNET_ROOT=/usr/share/dotnet \
    DOTNET_CLI_TELEMETRY_OPTOUT=1 \
    DOTNET_NOLOGO=1 \
    DOTNET_SKIP_FIRST_TIME_EXPERIENCE=1 \
    NUGET_PACKAGES=/root/.nuget/packages \
    PATH=/usr/share/dotnet:/root/.dotnet/tools:/opt/officeimo-fuzz/tools:$PATH

RUN apt-get update && apt-get install -y --no-install-recommends \
      ca-certificates curl git bash python3 libicu74 zlib1g libfontconfig1 fonts-dejavu-core \
      clang build-essential \
    && rm -rf /var/lib/apt/lists/*

COPY global.json /tmp/global.json
# Install exactly the SDK that global.json names.
RUN curl -fsSL https://dot.net/v1/dotnet-install.sh -o /tmp/dotnet-install.sh \
    && bash /tmp/dotnet-install.sh --jsonfile /tmp/global.json --install-dir /usr/share/dotnet \
    && rm /tmp/dotnet-install.sh \
    && dotnet --info

COPY . /src
WORKDIR /src

# Restore and build the whole solution; restored packages, build output and checked-in fixtures stay in the image.
RUN dotnet restore OfficeIMO.slnx \
    && dotnet build OfficeIMO.slnx --configuration Release --no-restore -m:2

# Parser fuzz targets: harness, SharpFuzz-instrumented engines and seed corpora under /opt/officeimo-fuzz,
# plus libfuzzer-dotnet built from a pinned revision.
RUN git clone https://github.com/Metalnem/libfuzzer-dotnet /tmp/libfuzzer-dotnet \
    && git -C /tmp/libfuzzer-dotnet checkout --quiet bd39d4e88d715ab460a929943645be2a186cde52 \
    && clang -fsanitize=fuzzer /tmp/libfuzzer-dotnet/libfuzzer-dotnet.cc -o /usr/local/bin/libfuzzer-dotnet \
    && rm -rf /tmp/libfuzzer-dotnet \
    && dotnet tool install SharpFuzz.CommandLine --version 2.3.0 --tool-path /opt/officeimo-fuzz/tools \
    && dotnet publish Sources/OfficeIMO.Fuzzing/OfficeIMO.Fuzzing.csproj -c Release -o /opt/officeimo-fuzz/bin \
    && for dll in /opt/officeimo-fuzz/bin/OfficeIMO.*.dll; do \
         case "$dll" in */OfficeIMO.Fuzzing.dll) ;; *) sharpfuzz "$dll" || exit 1 ;; esac; \
       done \
    && dotnet /opt/officeimo-fuzz/bin/OfficeIMO.Fuzzing.dll corpus all /src /opt/officeimo-fuzz/seeds

# Smoke check of the security suite on the built output.
RUN dotnet test Sources/OfficeIMO.Security.Tests/OfficeIMO.Security.Tests.csproj \
      --configuration Release --framework net10.0 --no-build --no-restore \
      --filter 'Category!=Performance' \
      --logger 'console;verbosity=minimal'
