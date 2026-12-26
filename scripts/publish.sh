#!/bin/sh
# Publishes the packages of build/npm. npm asks for a confirmation in the browser.
# oxcel goes last, because it needs the others. It is safe to run it again: what is on npm is skipped.
set -e
cd "$(dirname "$0")/../build/npm"
version=$(node -p "require('./oxcel/package.json').version")
count=$(ls -d oxcel-*/ | wc -l | tr -d ' ')
[ "$count" = 7 ] || { echo "only $count of the 7 systems are here"; exit 1; }
case $version in *-*) tag=beta ;; *) tag=latest ;; esac
echo "npm user: $(npm whoami). Version $version, tag $tag."
for name in $(ls -d oxcel-*/ | tr -d /) oxcel; do
  if [ "$(npm view "$name@$version" version 2>/dev/null)" = "$version" ]; then
    echo "$name is there already"
  else
    npm publish "./$name-$version.tgz" --access public --tag "$tag"
  fi
done
