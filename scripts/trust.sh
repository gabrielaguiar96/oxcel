#!/bin/sh
# Lets .github/workflows/publish.yml publish the packages of build/npm. Needed once for each package,
# which must be on npm already. In the browser, choose not to be asked again for 5 minutes.
cd "$(dirname "$0")/../build/npm" || exit 1
failed=
for folder in oxcel-*/; do
  name=$(node -p "require('./$folder/package.json').name")
  echo "== $name"
  npm trust github "$name" --file publish.yml --repo gabrielaguiar96/oxcel --allow-publish --yes || failed="$failed $name"
  sleep 2
done
[ -z "$failed" ] || { echo "Not done:$failed (it is fine if npm said that it exists already)"; exit 1; }
echo "All the packages can be published from GitHub."
