#!/bin/sh
# Publishes the packages of build/npm. It is for .github/workflows/publish.yml. By hand it works too,
# but npm asks for a confirmation in the browser for each package.
# The main package goes last, because it needs the others. It is safe to run it again: what is on npm is skipped, if it is the same file.
set -e
cd "$(dirname "$0")/../build/npm"
version=$(node -p "require('./oxcel-exceljs/package.json').version")
systems=$(ls -d oxcel-*-*/ | tr -d /)
count=$(echo "$systems" | wc -l | tr -d ' ')
[ "$count" = 7 ] || { echo "only $count of the 7 systems are here"; exit 1; }
case $version in *-*) tag=beta ;; *) tag=latest ;; esac
echo "Version $version, tag $tag."
for folder in $systems oxcel-exceljs; do
  if [ "$folder" = oxcel-exceljs ]; then
    # npm shows a new version only after some minutes. Without its engine, an install gets the slower one
    for system in $systems; do
      tries=0
      until npm view "$system@$version" version --prefer-online 2>/dev/null | grep -q .; do
        tries=$((tries + 1))
        [ "$tries" -le 60 ] || { echo "npm does not show $system@$version yet. Run this again later."; exit 1; }
        sleep 10
      done
      echo "npm shows $system@$version"
    done
  fi
  file="$folder-$version.tgz"
  name=$(node -p "require('./$folder/package.json').name")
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
