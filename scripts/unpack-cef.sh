# Copies the package arti-cef to build/packages of the current folder, as its scripts write into
# their own folder and arti expects its copy to stay as it is. Programs that use this package can
# source this file, too: ". unpack-cef.sh; unpack_cef <the arti.cfg that arti install wrote>".
# It sets CEF4DELPHI to the folder of the copy.
unpack_cef() {
  CEF_PACKAGE=$(sed -n 's/^-Fu\(.*\/arti-cef\/.*\)\/src$/\1/p' "$1")
  CEF4DELPHI=$(pwd -P)/build/packages/arti-cef/$(basename "$CEF_PACKAGE")
  if [ ! -d "$CEF4DELPHI/build" ]; then
    rm -rf "$CEF4DELPHI"
    mkdir -p "$(dirname "$CEF4DELPHI")" build/cef
    cp -R "$CEF_PACKAGE" "$CEF4DELPHI"
    chmod -R u+w "$CEF4DELPHI"
    chmod +x "$CEF4DELPHI"/scripts/*.sh
    # The next version of the package can have the same Chromium, which is large.
    mkdir "$CEF4DELPHI/build"
    ln -s "$(pwd -P)/build/cef" "$CEF4DELPHI/build/cef"
  fi
}
