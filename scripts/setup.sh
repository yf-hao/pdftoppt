#!/usr/bin/env bash

set -Eeuo pipefail

PROJECT_ROOT="$(cd -- "$(dirname -- "${BASH_SOURCE[0]}")/.." && pwd)"
ENV_NAME="${PDFTOPPT_ENV_NAME:-pdftoppt}"
MINICONDA_DIR="${MINICONDA_DIR:-${HOME}/miniconda3}"
TESSDATA_SOURCE="${PDFTOPPT_TESSDATA_SOURCE:-${PROJECT_ROOT}/artifacts/tessdata/chi_sim.traineddata}"
TESSDATA_CHECKSUM_FILE="${PROJECT_ROOT}/locks/tessdata.sha256"
CONDA_LOCK_VERSION="${PDFTOPPT_CONDA_LOCK_VERSION:-4.0.2}"
installer=""

log() {
    printf '[pdftoppt] %s\n' "$*"
}

die() {
    printf '[pdftoppt] error: %s\n' "$*" >&2
    exit 1
}

download() {
    local url="$1"
    local destination="$2"
    if command -v curl >/dev/null 2>&1; then
        curl --fail --location --silent --show-error "$url" --output "$destination"
    elif command -v wget >/dev/null 2>&1; then
        wget --quiet --output-document="$destination" "$url"
    else
        die "curl or wget is required to install Miniconda"
    fi
}

conda_executable="${CONDA_EXE:-}"
if [[ -z "$conda_executable" ]]; then
    conda_executable="$(command -v conda || true)"
fi
if [[ -z "$conda_executable" && -x "${MINICONDA_DIR}/bin/conda" ]]; then
    conda_executable="${MINICONDA_DIR}/bin/conda"
fi

if [[ -z "$conda_executable" ]]; then
    platform="$(uname -s)"
    architecture="$(uname -m)"
    case "${platform}:${architecture}" in
        Darwin:arm64)
            miniconda_url="https://repo.anaconda.com/miniconda/Miniconda3-latest-MacOSX-arm64.sh"
            ;;
        Darwin:x86_64)
            miniconda_url="https://repo.anaconda.com/miniconda/Miniconda3-latest-MacOSX-x86_64.sh"
            ;;
        Linux:x86_64)
            miniconda_url="https://repo.anaconda.com/miniconda/Miniconda3-latest-Linux-x86_64.sh"
            ;;
        Linux:aarch64|Linux:arm64)
            miniconda_url="https://repo.anaconda.com/miniconda/Miniconda3-latest-Linux-aarch64.sh"
            ;;
        *)
            die "unsupported platform: ${platform} ${architecture}"
            ;;
    esac

    installer="$(mktemp "${TMPDIR:-/tmp}/pdftoppt-miniconda.XXXXXX")"
    log "Conda not found; downloading Miniconda for ${platform} ${architecture}"
    download "$miniconda_url" "$installer"
    bash "$installer" -b -p "$MINICONDA_DIR"
    conda_executable="${MINICONDA_DIR}/bin/conda"
fi

[[ -x "$conda_executable" ]] || die "Conda executable not found: $conda_executable"
eval "$("$conda_executable" shell.bash hook)"

case "$(uname -s):$(uname -m)" in
    Darwin:arm64)
        conda_platform="osx-arm64"
        ;;
    Darwin:x86_64)
        conda_platform="osx-64"
        ;;
    Linux:x86_64)
        conda_platform="linux-64"
        ;;
    Linux:aarch64|Linux:arm64)
        conda_platform="linux-aarch64"
        ;;
    *)
        die "unsupported platform: $(uname -s) $(uname -m)"
        ;;
esac

lock_file="${PROJECT_ROOT}/locks/pdftoppt-${conda_platform}.lock.yml"
[[ -f "$lock_file" ]] || die "missing platform lock file: $lock_file"

conda_lock_version="$(
    conda run --no-capture-output --name base conda-lock --version 2>/dev/null |
        awk '{print $NF}' || true
)"
if [[ "$conda_lock_version" != "$CONDA_LOCK_VERSION" ]]; then
    log "Installing conda-lock in the base environment"
    conda install --name base --channel conda-forge "conda-lock=${CONDA_LOCK_VERSION}" --yes
fi
conda_lock_version="$(
    conda run --no-capture-output --name base conda-lock --version 2>/dev/null |
        awk '{print $NF}' || true
)"
[[ "$conda_lock_version" == "$CONDA_LOCK_VERSION" ]] \
    || die "conda-lock ${CONDA_LOCK_VERSION} is not available in the base environment"

lock_render_dir="$(mktemp -d "${TMPDIR:-/tmp}/pdftoppt-lock.XXXXXX")"
cleanup() {
    if [[ -n "${installer:-}" ]]; then
        rm -f -- "$installer"
    fi
    if [[ -n "${lock_render_dir:-}" ]]; then
        rm -rf -- "$lock_render_dir"
    fi
}
trap cleanup EXIT
conda run --no-capture-output --name base conda-lock render "$lock_file" \
    --platform "$conda_platform" \
    --kind env \
    --filename-template "${lock_render_dir}/pdftoppt-{platform}.lock" >/dev/null
rendered_environment="${lock_render_dir}/pdftoppt-${conda_platform}.lock.yml"
[[ -f "$rendered_environment" ]] || die "failed to render platform lock file: $lock_file"

if conda env list | awk 'NF && $1 !~ /^#/ {print $1}' | grep -Fxq "$ENV_NAME"; then
    log "Updating Conda environment: ${ENV_NAME}"
    conda env update --name "$ENV_NAME" --file "$rendered_environment" --prune
else
    log "Creating Conda environment: ${ENV_NAME}"
    conda env create --name "$ENV_NAME" --file "$rendered_environment"
fi

conda activate "$ENV_NAME"
python -m pip install --no-deps --editable "$PROJECT_ROOT"

[[ -f "$TESSDATA_SOURCE" ]] || die "missing Tesseract model: $TESSDATA_SOURCE"
[[ -f "$TESSDATA_CHECKSUM_FILE" ]] || die "missing Tesseract checksum file: $TESSDATA_CHECKSUM_FILE"
expected_tessdata_hash="$(
    awk '$2 == "artifacts/tessdata/chi_sim.traineddata" {print tolower($1); exit}' "$TESSDATA_CHECKSUM_FILE"
)"
[[ "$expected_tessdata_hash" =~ ^[0-9a-f]{64}$ ]] \
    || die "invalid Tesseract checksum entry in $TESSDATA_CHECKSUM_FILE"
sha256() {
    if command -v sha256sum >/dev/null 2>&1; then
        sha256sum "$1" | awk '{print tolower($1)}'
    elif command -v shasum >/dev/null 2>&1; then
        shasum -a 256 "$1" | awk '{print tolower($1)}'
    else
        die "sha256sum or shasum is required to verify the Tesseract model"
    fi
}
actual_tessdata_hash="$(sha256 "$TESSDATA_SOURCE")"
[[ "$actual_tessdata_hash" == "$expected_tessdata_hash" ]] \
    || die "Tesseract model checksum mismatch for $TESSDATA_SOURCE"
tessdata_dir="${CONDA_PREFIX}/share/tessdata"
mkdir -p "$tessdata_dir"
cp -f "$TESSDATA_SOURCE" "$tessdata_dir/chi_sim.traineddata"

activate_dir="${CONDA_PREFIX}/etc/conda/activate.d"
deactivate_dir="${CONDA_PREFIX}/etc/conda/deactivate.d"
mkdir -p "$activate_dir" "$deactivate_dir"
cat > "$activate_dir/pdftoppt-tessdata.sh" <<'EOF'
if [[ -n "${CONDA_PREFIX:-}" ]]; then
    export TESSDATA_PREFIX="${CONDA_PREFIX}/share/tessdata"
fi
EOF
cat > "$deactivate_dir/pdftoppt-tessdata.sh" <<'EOF'
if [[ "${TESSDATA_PREFIX:-}" == "${CONDA_PREFIX:-}/share/tessdata" ]]; then
    unset TESSDATA_PREFIX
fi
EOF
export TESSDATA_PREFIX="$tessdata_dir"

command -v pdftoppt >/dev/null 2>&1 || die "pdftoppt command was not installed"
tesseract --list-langs 2>/dev/null | grep -Fxq "chi_sim" \
    || die "Tesseract cannot find chi_sim.traineddata"

log "Setup complete."
log "Activate the environment in a new shell with: conda activate ${ENV_NAME}"
log "Then convert a file with: pdftoppt new.pdf"
