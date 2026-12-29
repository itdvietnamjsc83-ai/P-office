/* Dựng installer.nsi từ mẫu của tauri-bundler, như lệnh tauri build trên Windows, để thử bộ cài bằng wine ngay trên Linux.
   node render.cjs <thư mục nsis của tauri-bundler> <poffice.exe> <thư mục chứa nsis_tauri_utils.dll> <số bản> <thư mục ra> */
const fs = require('fs'), path = require('path');
const H = require(require.resolve('handlebars', { paths: [process.cwd()] })).create();
const [, , tpl, exe, plug, version, out] = process.argv, root = path.resolve(__dirname, '../..');
const base = JSON.parse(fs.readFileSync(root + '/tauri.conf.json', 'utf8')), win = JSON.parse(fs.readFileSync(root + '/tauri.windows.conf.json', 'utf8'));
const b = { ...base.bundle, ...win.bundle }, ns = base.bundle.windows.nsis;
H.registerHelper('or', (a, c) => a || c); H.registerHelper('association-description', (d, e) => d || e.toUpperCase() + ' File'); H.registerHelper('no-escape', (s) => new H.SafeString(s));
H.Utils.escapeExpression = (s) => (s == null ? '' : s.toHTML ? s.toHTML() : String(s).replace(/["$`\n]/g, (c) => ({ '"': '$\\"', $: '$$', '`': '$\\`', '\n': '$\\n' })[c]));
// tệp kèm theo (biểu tượng tệp Pw, Ps, Pl)
const res = Object.entries(b.resources || {}), dirs = [...new Set(res.map(([, t]) => path.dirname(t)))];
fs.mkdirSync(out, { recursive: true }); fs.cpSync(tpl + '/includes', out, { recursive: true });
const bom = (f, s) => fs.writeFileSync(f, '\ufeff' + s);
bom(out + '/English.nsh', fs.readFileSync(tpl + '/languages/English.nsh', 'utf8'));
const nsi = H.compile(fs.readFileSync(tpl + '/installer.nsi', 'utf8'))({
  installer_target: 'x86-unicode', unicode: true, compression: 'lzma', additional_plugins_paths: [path.resolve(plug)], tauri_dir: root, installer_hooks: process.env.NO_HOOKS ? '' : path.resolve(root, ns.installerHooks),
  manufacturer: b.publisher, product_name: base.productName, version, version_with_build: version + '.0', homepage: b.homepage, install_mode: ns.installMode, main_binary_name: 'poffice', main_binary_path: path.resolve(exe),
  bundle_id: base.identifier, copyright: b.copyright, out_file: 'setup.exe', arch: 'x64', allow_downgrades: 'true', display_language_selector: 'false', install_webview2_mode: 'downloadBootstrapper', webview2_installer_args: '/silent',
  estimated_size: Math.round(fs.statSync(exe).size / 1024), file_associations: b.fileAssociations, resources: Object.fromEntries(res.map(([a, t]) => [path.resolve(root, a), [path.dirname(t), t.replace(/\//g, '\\')]])), resources_dirs: dirs, resources_ancestors: dirs,
  languages: ['English'], language_files: [path.resolve(out, 'English.nsh')],
});
bom(out + '/installer.nsi', nsi);
