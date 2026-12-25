# Puts the Chromium Embedded Framework and the helper programs into a bundle, for the preview of
# HTML: ". cef.sh; add_cef <bundle>". A program with TOfficeHtml, TOfficeDesk or TOfficeAssistant
# needs it. Set before: STUDIO, CEF4DELPHI, and OFFICE_KIT, the folder of this package.
# On Linux it takes the folder of the program instead of a bundle.
# What it builds goes into build/ of the current folder. The framework is about 100 MB to download
# and is kept in build/cef. Set CEF_ARCHIVE to a file that is there already.
add_cef() {
  rm -rf build/helper
  mkdir -p build/helper
  (
    CEF_HERE=$(pwd -P)
    cd "$STUDIO"
    . scripts/fpc.sh
    set --
    [ "$(uname -s)" != Darwin ] || set -- -WM11.0
    compile "$@" -Xs -XX -CX "-Fu$OFFICE_KIT/src" "-Fu$CEF4DELPHI/src" "-Fi$CEF4DELPHI/src" \
      "-FU$CEF_HERE/build/helper" "-o$CEF_HERE/build/helper/Helper" \
      "$OFFICE_KIT/helper/ArtiOfficeHelper.dpr"
  )
  # It also signs all of this, with SIGN_IDENTITY when there is one.
  CEF_HELPER=$(pwd -P)/build/helper/Helper "$CEF4DELPHI/scripts/cef.sh" "$1"
}
