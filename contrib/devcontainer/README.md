# A ready-made environment

For building an Excel DLL with nimvba, or running nimvba's tests, without installing Nim, Zig
and Wine yourself. You need Docker on an x86-64 machine; VS Code with the Dev Containers
extension is optional.

## What the image contains

- Ubuntu 24.04
- Nim 2.4.2, with Nimble, and GCC for native builds
- Zig 0.17.1, which cross-builds the 64-bit Windows DLL
- nph 0.7.0, the formatter `nim fmt` and the format test use
- Git
- Wine for 64-bit programs
- Python 3 with openpyxl and oletools, which some tests use to read spreadsheet files
- a non-root user, `ubuntu` (user id 1000)

The image makes `/run/user/1000` for `ubuntu` at build time, and the devcontainer's start
makes `/run/user/<uid>` for the current uid if it is missing (a plain `docker run --user
<other uid>` does not), so Wine can use it.

It cannot run Excel: take the DLL and its `.bas` file to a Windows machine with 64-bit Excel.

The image runs `nim test all`. The sanitizer run, `nim asan`, needs Clang with its
AddressSanitizer runtime, which the image leaves out.

## Try nimvba in your own project

With VS Code, copy this folder into your project as `.devcontainer/`, open the project and
choose "Reopen in Container".

Without VS Code, copy it the same way and, in your project's folder:

```sh
docker build -t nimvba-dev .devcontainer
docker run --rm -it --init -v "$PWD":/work -w /work nimvba-dev
```

Then, inside the container, run the [install line](../../README.md#install) with Nimble and
follow the [quick start](../../README.md#quick-start), taking its Linux build command:

```sh
nimble install https://github.com/xrfez/nimvba
```

The installed packages live in the container, not in your folder: after a new container, run
the install line again.

## Test nimvba itself

Clone the repository. With VS Code, copy `contrib/devcontainer/` to `.devcontainer/` in the
checkout (Git ignores that folder) and choose "Reopen in Container"; `nim depsSync` runs when
the container is created. Without VS Code, in the checkout:

```sh
docker build -t nimvba-dev contrib/devcontainer
docker run --rm -it --init -v "$PWD":/work -w /work nimvba-dev
```

Then, inside the container:

```sh
nim depsSync
nim test all
```

## If your user id is not 1000

On Linux, a container started with `docker run` as `ubuntu` cannot write a folder that
belongs to another user id. Work on a copy inside the container instead, as `ubuntu`:

```sh
docker run -d --init --name dev -w /work nimvba-dev sleep infinity
docker exec -u 0 dev mkdir -p /work
docker cp "$PWD/." dev:/work
docker exec -u 0 dev chown -R ubuntu:ubuntu /work
docker exec -it dev bash
```

Changes stay in the container; copy results out with `docker cp`.
