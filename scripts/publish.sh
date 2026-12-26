#!/bin/sh
# Publishes the packages of build/npm. npm asks for a confirmation in the browser.
# oxcel goes last, because it needs the others. It is safe to run it again: what is on npm is skipped, if it is the same file.
set -e
cd "$(dirname "$0")/../build/npm"
version=$(node -p "require('./oxcel/package.json').version")
count=$(ls -d oxcel-*/ | wc -l | tr -d ' ')
[ "$count" = 7 ] || { echo "only $count of the 7 systems are here"; exit 1; }
case $version in *-*) tag=beta ;; *) tag=latest ;; esac
echo "npm user: $(npm whoami). Version $version, tag $tag."
for name in $(ls -d oxcel-*/ | tr -d /) oxcel; do
  file="$name-$version.tgz"
  here="sha512-$(openssl dgst -sha512 -binary "$file" | openssl base64 -A)"
  there=$(npm view "$name@$version" dist.integrity 2>/dev/null || true)
  if [ -z "$there" ]; then
    npm publish "./$file" --access public --tag "$tag"
  elif [ "$there" = "$here" ]; then
    echo "$name is there already"
  else
    echo "$name@$version on npm is not the file that is here. Stopped."
    exit 1
  fi
done
