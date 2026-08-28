#!/usr/bin/env bash

set -Eeuo pipefail

PROJECT_ROOT="$(cd -- "$(dirname -- "${BASH_SOURCE[0]}")/.." && pwd)"
LOCK_DIR="${PROJECT_ROOT}/locks"
ENVIRONMENT_FILE="${PROJECT_ROOT}/environment.yml"
ARM64_ENVIRONMENT_FILE="${PROJECT_ROOT}/environment-linux-aarch64.yml"
VIRTUAL_PACKAGES_FILE="${LOCK_DIR}/virtual-packages.yml"
CONDA_LOCK_VERSION="${PDFTOPPT_CONDA_LOCK_VERSION:-4.0.2}"
PLATFORMS=(
    osx-arm64
    osx-64
    linux-64
    linux-aarch64
    win-64
)

command -v conda-lock >/dev/null 2>&1 \
    || { printf 'error: conda-lock %s is required; install it with conda install -n base -c conda-forge conda-lock=%s\n' "$CONDA_LOCK_VERSION" "$CONDA_LOCK_VERSION" >&2; exit 1; }
installed_conda_lock_version="$(conda-lock --version | awk '{print $NF}')"
[[ "$installed_conda_lock_version" == "$CONDA_LOCK_VERSION" ]] \
    || { printf 'error: conda-lock %s is required, found %s\n' "$CONDA_LOCK_VERSION" "$installed_conda_lock_version" >&2; exit 1; }
[[ -f "$VIRTUAL_PACKAGES_FILE" ]] \
    || { printf 'error: missing virtual package specification: %s\n' "$VIRTUAL_PACKAGES_FILE" >&2; exit 1; }

mkdir -p "$LOCK_DIR"
for platform in "${PLATFORMS[@]}"; do
    output="${LOCK_DIR}/pdftoppt-${platform}.lock.yml"
    source_file="$ENVIRONMENT_FILE"
    if [[ "$platform" == "linux-aarch64" ]]; then
        source_file="$ARM64_ENVIRONMENT_FILE"
    fi
    printf '[pdftoppt] locking %s -> %s\n' "$platform" "$output"
    conda-lock lock \
        --file "$source_file" \
        --platform "$platform" \
        --virtual-package-spec "$VIRTUAL_PACKAGES_FILE" \
        --lockfile "$output"
done

printf '[pdftoppt] generated locks in %s\n' "$LOCK_DIR"
