#!/usr/bin/env bash
# Installs Anonymizit on a Mac or on Linux, or brings it up to date:
#
#   curl -fsSL https://raw.githubusercontent.com/npayette84/anonymizit/main/install.sh | bash
#
# ANONYMIZIT_YES=1 answers yes to the question about the models. ANONYMIZIT_SOURCE is a folder with the code, to install that instead.
# It is one function that is called at the end, so that half a download does nothing.

set -u

UV_VERSION=0.11.32
CODE=https://github.com/npayette84/anonymizit/archive/refs/heads/main.zip
VERSIONS=https://raw.githubusercontent.com/npayette84/anonymizit/main/tests/constraints.txt
LANGUAGES=https://github.com/explosion/spacy-models/releases/download
# These are never built here: that takes other programs, and an hour.
READY_MADE="av blis lxml numpy onnxruntime opencv-python-headless pikepdf pillow pyclipper pypdfium2 shapely spacy thinc tokenizers"

say() { printf '\n%s\n' "$*"; }
stop() { printf '\nAnonymizit is not installed. %s\n' "$*" >&2; exit 1; }

ask() {  # yes, unless somebody says no. Without anybody to ask it is no.
  [ "${ANONYMIZIT_YES:-}" = 1 ] && return 0
  { : </dev/tty; } 2>/dev/null || return 1
  local answer
  printf '\n%s [Y/n] ' "$1" >/dev/tty
  read -r answer </dev/tty || return 1
  case "$answer" in [nN]*) return 1 ;; esac
}

can_compile() {
  # On a Mac without the tools, c++ is only a stand-in that opens a window.
  [ "$(uname -s)" != Darwin ] || xcode-select -p >/dev/null 2>&1 || return 1
  command -v cc >/dev/null 2>&1 && printf '#include <cmath>\nint main() { return 0; }\n' | c++ -x c++ -fsyntax-only - >/dev/null 2>&1
}

get_compiler() {
  local root=""
  if [ "$(uname -s)" = Darwin ]; then
    { : </dev/tty; } 2>/dev/null || return 1  # nobody there to press the button
    xcode-select --install >/dev/null 2>&1 || return 1  # no window either
    say "Your Mac opens a window for Apple's command line tools. Choose Install there. This goes on by itself when they are ready."
    local turns=0
    until can_compile; do
      [ $turns -lt 240 ] || return 1  # an hour
      turns=$((turns + 1))
      [ $turns -gt 1 ] || printf 'To go on without them, press Enter. '
      read -r -t 15 _ </dev/tty && return 1
    done
    return 0
  fi
  if [ "$(id -u)" != 0 ]; then
    command -v sudo >/dev/null 2>&1 || return 1
    root=sudo
    echo "Your computer can ask for your password."
  fi
  if command -v apt-get >/dev/null 2>&1; then $root apt-get update -qq </dev/null; $root apt-get install -y -qq g++ </dev/null
  elif command -v dnf >/dev/null 2>&1; then $root dnf install -y -q gcc-c++ </dev/null
  elif command -v pacman >/dev/null 2>&1; then $root pacman -S --needed --noconfirm gcc </dev/null
  elif command -v zypper >/dev/null 2>&1; then $root zypper --non-interactive install gcc-c++ </dev/null
  fi
  can_compile
}

main() {
  local uv system code versions extras=names,titles,ocr,video python="" models="" with=() ready_made=() one bin
  system=$(uname -s)
  case "$system" in Darwin | Linux) ;; *) stop "This script is for a Mac or Linux. For Windows, see the README." ;; esac
  command -v curl >/dev/null 2>&1 || stop "It needs curl. Install that first, then run this again."
  code=${ANONYMIZIT_SOURCE:-$CODE}
  versions=$VERSIONS
  [ -z "${ANONYMIZIT_SOURCE:-}" ] || versions=$ANONYMIZIT_SOURCE/tests/constraints.txt

  # 1. uv, which brings Python and keeps Anonymizit apart from other programs
  uv=$(command -v uv || echo "$HOME/.local/bin/uv")
  if ! "$uv" tool install --managed-python --help >/dev/null 2>&1; then  # none, or one from before it knew this
    say "Getting uv, which installs Python programs"
    curl -fsSL "https://github.com/astral-sh/uv/releases/download/$UV_VERSION/uv-installer.sh" | env UV_NO_MODIFY_PATH=1 UV_INSTALL_DIR="$HOME/.local/bin" sh || stop "uv could not be fetched."
    uv=$HOME/.local/bin/uv
    [ -x "$uv" ] || stop "uv could not be installed."
  fi
  python="$("$uv" tool dir)/anonymizit/bin/python"

  # 2. The models: the question comes now, so that nobody has to wait for it later
  has_languages() { [ -x "$python" ] && "$python" -c "import en_core_web_md, fr_core_news_md" >/dev/null 2>&1; }
  has_gliner() { [ -x "$python" ] && "$python" -c "from anonymizit.download import ready; raise SystemExit(not ready())" >/dev/null 2>&1; }
  if has_languages && has_gliner; then
    models=there
  elif ask "The language models are not here yet. They find names and job titles that are not on your list. Download them now? It is about 670 MB, once."; then
    models=wanted
  fi
  if [ -n "$models" ] || has_languages; then
    for one in en_core_web_md-3.8.0 fr_core_news_md-3.8.0; do with+=(--with "${one%-*} @ $LANGUAGES/$one/$one-py3-none-any.whl"); done
  fi

  # 3. The compiler, for the one part that is built here
  if can_compile; then
    extras=$extras,voice
  else
    say "There is no C++ compiler here. Anonymizit needs one to change voices in videos, so it gets one now."
    if get_compiler; then
      extras=$extras,voice
    else
      say "There is still no C++ compiler. Everything is installed except the option that changes voices in videos."
    fi
  fi

  # 4. Anonymizit itself
  say "Installing Anonymizit. This takes a few minutes."
  install() { "$uv" tool install --force --managed-python --python 3.12 --refresh-package anonymizit --reinstall-package anonymizit "$@" ${with[@]+"${with[@]}"} "anonymizit[$extras] @ $code" </dev/null; }
  if ! install --constraints "$versions"; then
    # An older Mac cannot use the newest versions that were tested.
    say "The tested versions do not fit this computer. Trying others."
    for one in $READY_MADE; do ready_made+=(--no-build-package "$one"); done
    install "${ready_made[@]}" || stop "The lines above say why.$([ "$system" != Darwin ] || echo " It needs macOS 14 or later.")"
  fi
  bin=$("$uv" tool dir --bin)
  "$bin/anonymizit" --version >/dev/null || stop "It is there, but it does not start."
  if [ "$models" = wanted ]; then
    say "Getting the last model"
    "$python" -m anonymizit.download || say "To try again, run this script once more."
  fi

  say "Anonymizit $("$bin/anonymizit" --version) is installed."
  [ -n "$models" ] || echo "Without the language models it only finds the names on your list and fixed patterns, such as emails. To get them, run this script again."
  case ":$PATH:" in
    *":$bin:"*) echo "To start it, type:  anonymizit ui" ;;
    *)
      if "$uv" tool update-shell >/dev/null 2>&1; then echo "To start it, open a new terminal window and type:  anonymizit ui"
      else echo "To start it, type:  $bin/anonymizit ui"; fi ;;
  esac
}

main
