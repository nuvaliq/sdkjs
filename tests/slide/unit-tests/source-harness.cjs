'use strict';
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const root = path.resolve(__dirname, '../../..');
function source(file) { return fs.readFileSync(path.join(root, file), 'utf8'); }
function method(text, name, prefix = 'asc_docs_api.prototype.') {
    const start = text.indexOf(prefix + name + ' =');
    if (start < 0) throw new Error('Missing method: ' + name);
    const fn = text.indexOf('function', start), open = text.indexOf('{', fn);
    let depth = 0, quote = '', comment = '';
    for (let i = open; i < text.length; i++) {
        const c = text[i], n = text[i + 1];
        if (comment === '//') { if (c === '\n') comment = ''; continue; }
        if (comment === '/*') { if (c === '*' && n === '/') { comment = ''; i++; } continue; }
        if (quote) { if (c === '\\') i++; else if (c === quote) quote = ''; continue; }
        if (c === '/' && (n === '/' || n === '*')) { comment = c + n; i++; continue; }
        if (c === '"' || c === "'") { quote = c; continue; }
        if (c === '{') depth++;
        if (c === '}' && --depth === 0) return text.slice(fn, i + 1);
    }
    throw new Error('Unclosed method: ' + name);
}
function docInfoClass() {
    const text = source('common/apiCommon.js');
    const body = text.slice(text.indexOf('function asc_CDocInfo()'), text.indexOf('prot.extendWithWopiParams'));
    const tokenEnd = text.indexOf('prot.get_OfflineApp', text.indexOf('prot.get_Token ='));
    return vm.runInNewContext(body + text.slice(text.indexOf('prot.get_Token ='), tokenEnd) + '\nasc_CDocInfo;', {JSON});
}
function connection() {
    let options;
    const messages = [];
    const timers = new Map();
    let nextTimer = 0;
    const common = {
        getUserColorById: () => 0,
        getBaseUrlPathname: () => '/web-apps/apps/presentationeditor/main/',
        getSocketIO: () => value => {
            options = value;
            const events = new Map();
            return {
                auth: value.auth, io: {on() {}}, connected: true,
                on(name, callback) { events.set(name, callback); },
                emit(name, data) { if (name === 'message') messages.push(data); },
                receive(name, data) { events.get(name)(data); },
                disconnect() { this.receive('disconnect', 'io client disconnect'); }
            };
        }
    };
    const Asc = {editor: {isPdfEditor: () => false}};
    const window = {Asc, AscCommon: common, atob, setTimeout: callback => { timers.set(++nextTimer, callback); return nextTimer; }};
    const globals = {window, Asc, AscCommon: common, setTimeout: window.setTimeout, clearTimeout: id => timers.delete(id), performance: {now: () => 0}};
    vm.runInNewContext(source('common/docscoapicommon.js') + '\n' + source('common/docscoapi.js'), globals);
    const wrapper = new common.CDocsCoApi();
    const api = wrapper._CoAuthoringApi;
    function init(token, type, editor = 2, target = api, editorKey = 'test-document', mode = 'view') {
        const info = {
            get_Mode: () => mode, get_Permissions: () => ({edit: mode === 'edit'}), get_Lang: () => 'en',
            get_Token: () => token, get_Encrypted: () => false, get_IsWebOpening: () => false,
            get_IsAnonymousUser: () => false, asc_getCoEditingMode: () => undefined
        };
        if (type !== undefined) info.get_TokenType = () => type;
        const user = {asc_getId: () => 'test', asc_getUserName: () => 'Test', asc_getFirstName: () => '', asc_getLastName: () => ''};
        target.init(user, editorKey, null, 'service-token', editor, 0, info);
        return options;
    }
    return {api, wrapper, init, messages, timers, globals};
}
module.exports = {source, method, docInfoClass, connection};
