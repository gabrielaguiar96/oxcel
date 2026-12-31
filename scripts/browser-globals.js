// What Node gives to each file, for the files in dist/. See build.js
import buffer from './browser-buffer';
import process from './browser-process';

export const {Buffer} = buffer;
export {process};
