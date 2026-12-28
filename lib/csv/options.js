const escapeRegExp = text => String(text).replace(/[\\^$.*+?()[\]{}|]/g, '\\$&');

// An option that is undefined is not there. fast-csv takes it in the place of the default, and nothing works
const withDefaults = (defaults, own) => {
  const options = {...defaults};
  Object.keys(own || {}).forEach(name => {
    if (own[name] !== undefined) options[name] = own[name];
  });
  return options;
};

module.exports = {escapeRegExp, withDefaults};
