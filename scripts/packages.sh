# Gets CEF4Delphi for Arti Studio (saaksin/arti-cef), which the preview of HTML needs, in the version
# of arti.lock. Used by the other scripts with ". scripts/packages.sh" in the folder of this
# repository, after studio.sh. It sets CEF4DELPHI to its folder.
# Set ARTI_CEF to a folder with its source to use that one instead.
if [ -n "$ARTI_CEF" ]; then
  CEF4DELPHI=$(cd "$ARTI_CEF" && pwd -P)
else
  [ -x "$STUDIO/build/arti" ] || "$STUDIO/scripts/build-arti.sh"
  "$STUDIO/build/arti" install --frozen
  . scripts/unpack-cef.sh
  unpack_cef arti.cfg
fi
