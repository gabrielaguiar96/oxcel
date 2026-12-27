// Where the rels of a part are, and where one of them goes. A stream needs only this of preserve-read.js
const USUAL_TARGET = /^(?:\.\.\/)?(?:\w+\/)*\w+\.\w+$/;

// The name of a part that a rel points to, or undefined if it is not in the package
const resolveTarget = (base, target) => {
  // sheet1.xml, or ../tables/table1.xml
  if (USUAL_TARGET.test(target)) {
    const isAbove = target.startsWith('../');
    let folder = base.slice(0, Math.max(base.lastIndexOf('/'), 0));
    if (isAbove && !folder) return undefined;
    if (isAbove) folder = folder.slice(0, Math.max(folder.lastIndexOf('/'), 0));
    const path = isAbove ? target.slice(3) : target;
    return folder ? `${folder}/${path}` : path;
  }
  if (/[\\?#]|^[a-z][a-z0-9+.-]*:|^\/\//i.test(target)) return undefined;
  const path = target.startsWith('/') ? [] : base.split('/').slice(0, -1);
  for (const segment of target.split('/')) {
    if (segment === '..') {
      if (!path.length) return undefined;
      path.pop();
    } else if (segment && segment !== '.') {
      path.push(segment);
    }
  }
  return path.join('/');
};

const relsNameOf = name => {
  const at = name.lastIndexOf('/') + 1;
  return `${name.slice(0, at)}_rels/${name.slice(at)}.rels`;
};

module.exports = {resolveTarget, relsNameOf};
