# A ready-made environment for building Excel DLLs with nimvba and for running nimvba's tests:
# Nim, Zig, Git, 64-bit Wine and Python, used by a non-root user. Nothing is copied from a
# checkout, so one image serves any project. x86-64 (amd64) only. It does not run Excel.
FROM ubuntu:noble-20261120.1

ARG NIM_VERSION=2.4.2
ARG NIM_SHA256=0ee5b16e81852a956d4fddb4aa44b5958c645c992132fa43be45f489573ee325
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
 && curl -fsSL -o /tmp/nim.tar.xz \
      "https://nim-lang.org/download/nim-${NIM_VERSION}-linux_x64.tar.xz" \
 && echo "${NIM_SHA256}  /tmp/nim.tar.xz" | sha256sum -c - \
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

USER ubuntu
