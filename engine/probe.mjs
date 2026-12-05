import {pathToFileURL} from 'node:url';
const target = pathToFileURL(process.argv[2]).href;
const mod = await import(target);
console.log(Object.keys(mod).join(','));
