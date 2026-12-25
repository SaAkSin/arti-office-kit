# Finds the source of Arti Studio, whose VCL and scripts build the programs here.
# Used by the other scripts with ". scripts/studio.sh" in the folder of this repository.
# Set ARTI_STUDIO when it is not next to this repository.
STUDIO=${ARTI_STUDIO:-../arti-studio}
if [ ! -f "$STUDIO/scripts/build-app.sh" ]; then
  echo "Arti Studio is not in $STUDIO. Set ARTI_STUDIO to the folder of its source." >&2
  exit 1
fi
STUDIO=$(cd "$STUDIO" && pwd -P)
