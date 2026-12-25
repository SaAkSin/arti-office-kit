#!/bin/sh
# Builds a window with the preview of HTML alone: build/PreviewCheck.app on a Mac, and
# build/PreviewCheck/PreviewCheck on Linux.
set -e
cd "$(dirname "$0")/.."
. scripts/studio.sh
. scripts/packages.sh
. scripts/cef.sh
HERE=$(pwd -P)
OFFICE_KIT=$HERE
FPCFLAGS="-Fu$HERE/src -Fu$CEF4DELPHI/src -Fi$CEF4DELPHI/src $FPCFLAGS"
export FPCFLAGS
if [ "$(uname -s)" = Darwin ]; then
  "$STUDIO/scripts/build-app.sh" "$HERE/tests/PreviewCheck.dpr"
  mkdir -p build
  rm -rf build/PreviewCheck.app
  mv "$STUDIO/build/PreviewCheck.app" build/
  add_cef build/PreviewCheck.app
else
  rm -rf build/PreviewCheck
  mkdir -p build/PreviewCheck build/units/PreviewCheck
  (
    cd "$STUDIO"
    . scripts/fpc.sh
    compile "-FU$HERE/build/units/PreviewCheck" "-o$HERE/build/PreviewCheck/PreviewCheck" \
      "$HERE/tests/PreviewCheck.dpr"
  )
  add_cef build/PreviewCheck
fi
