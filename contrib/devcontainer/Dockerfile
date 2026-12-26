# A ready-made environment for building Excel DLLs with nimvba and for running nimvba's tests:
# Nim, Zig, Git, 64-bit Wine and Python, used by a non-root user. Nothing is copied from a
# checkout, so one image serves any project. x86-64 (amd64) only. It does not run Excel.
FROM ubuntu:noble-20261120.1

# The compiler, from nim-lang.org, and when that does not answer, or answers with another file, from
# the Nim project's build archive on GitHub. .github/workflows/ci.yml holds the same values, also
# those only one of the two uses: tests/tcontainer.nim compares them all.
# For the next version:
#   NIM_NIGHTLY: of github.com/nim-lang/nightlies/releases the one <date>-version-<x>-<y>-<commit>,
#     where <commit> is the one the Nim tag v<version> names. nim-lang.org serves the very files of
#     that release, so one checksum holds for both places. Use the release tagged for the
#     version so its checksums match the official downloads.
#   NIM_SHA256_*: the SHA-256 GitHub states beside nim-<version>-linux_x64.tar.xz,
#     -linux_arm64.tar.xz and -windows_x64.zip of that release.
ARG NIM_VERSION=2.4.4
ARG NIM_NIGHTLY=2026-12-14-version-2-4-fb70e19b9ad56e973408e95ddbf90eced9c41ce9
ARG NIM_SHA256_LINUX_X64=8b6b8f7c633d2dd90051dbf22ab3b7cbac24a59d33dcf9a6426dceac2ac4ecd2
ARG NIM_SHA256_LINUX_ARM64=b951de829180147c75f53cc253b0e10129a538d986de26d11096412612df879b
ARG NIM_SHA256_WINDOWS_X64=72e44ea4d7e8f93211aa5e4e3f339eda1404f0d557691cf1934aac89e99909ea
ARG ZIG_VERSION=0.17.1
ARG ZIG_SHA256=3581863e3cbcfd0fce0efc682ce7e9e93da96668a977791d356a26d2a7e9b17a
ARG NPH_VERSION=0.7.0
ARG NPH_SHA256=1a01337e704e18471cf5d584547ff82ce92cb54df1e44b25c5027c73cc67479f

# gcc and libc6-dev are the C compiler of Nim's native builds. Wine is in Ubuntu's universe.
# pip, curl and xz-utils only fetch and unpack, so they are removed again. The Python packages
# are the spreadsheet readers the tests use, with what those import.
RUN apt-get update \
 && DEBIAN_FRONTEND=noninteractive apt-get install -y --no-install-recommends \
      ca-certificates gcc git libc6-dev python3 wine wine64 \
 && DEBIAN_FRONTEND=noninteractive apt-get install -y --no-install-recommends \
      curl python3-pip xz-utils \
 && pip3 install --break-system-packages --no-cache-dir --no-deps \
      colorclass==2.2.2 et_xmlfile==2.0.0 olefile==0.47 oletools==0.60.2 openpyxl==3.1.5 \
      pyparsing==3.3.3 \
 && a=linux_x64 \
 && f=/tmp/nim.tar.xz \
 && get() { \
      for try in 1 2 3; do \
        if curl -fsSL --connect-timeout 20 --speed-limit 100000 --speed-time 30 --max-time 300 -o "$f" "$1"; then \
          echo "$NIM_SHA256_LINUX_X64  $f" | sha256sum --check --strict - && return 0; \
          echo "warning: wrong checksum: $1" >&2; \
          return 1; \
        fi; \
        sleep 5; \
      done; \
      return 1; \
    } \
 && { get "https://nim-lang.org/download/nim-${NIM_VERSION}-${a}.tar.xz" \
      || get "https://github.com/nim-lang/nightlies/releases/download/${NIM_NIGHTLY}/nim-${NIM_VERSION}-${a}.tar.xz"; } \
 && curl -fsSL -o /tmp/zig.tar.xz \
      "https://ziglang.org/download/${ZIG_VERSION}/zig-x86_64-linux-${ZIG_VERSION}.tar.xz" \
 && echo "${ZIG_SHA256}  /tmp/zig.tar.xz" | sha256sum -c - \
 && curl -fsSL -o /tmp/nph.tar.gz \
      "https://github.com/arnetheduck/nph/releases/download/v${NPH_VERSION}/nph-linux_x64.tar.gz" \
 && echo "${NPH_SHA256}  /tmp/nph.tar.gz" | sha256sum -c - \
 && mkdir /opt/nim /opt/zig \
 && tar -xJf /tmp/nim.tar.xz -C /opt/nim --strip-components=1 --no-same-owner \
 && tar -xJf /tmp/zig.tar.xz -C /opt/zig --strip-components=1 --no-same-owner \
 && tar -xzf /tmp/nph.tar.gz -C /usr/local/bin --no-same-owner nph \
 && ln -s /opt/nim/bin/nim /opt/nim/bin/nimble /opt/nim/bin/nimsuggest \
      /opt/zig/zig /usr/local/bin/ \
 && rm /tmp/nim.tar.xz /tmp/zig.tar.xz /tmp/nph.tar.gz \
 && DEBIAN_FRONTEND=noninteractive apt-get purge -y --auto-remove curl python3-pip xz-utils \
 && rm -r /var/lib/apt/lists/*

# /run/user is mode 1777 and root-owned, like /tmp, so a container start can create
# a private directory for whatever uid it runs as. The image user gets one now.
RUN install -d -m 1777 -o root -g root /run/user

# Give the base image's non-root user the private runtime directory Wine expects.
RUN install -d -m 0700 -o ubuntu -g "$(id -g ubuntu)" "/run/user/$(id -u ubuntu)"

# Git trusts Windows-mounted checkouts, which appear to be owned by root.
RUN git config --system --add safe.directory '*'
USER ubuntu
