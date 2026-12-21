// Loads ../apps-script/Logic.gs as a Node module (a .gs file is plain JavaScript).
const fs = require('fs');
const path = require('path');
const Module = require('module');

const file = path.join(__dirname, '..', 'apps-script', 'Logic.gs');
const m = new Module(file, module);
m.filename = file;
m._compile(fs.readFileSync(file, 'utf8'), file);
module.exports = m.exports;
