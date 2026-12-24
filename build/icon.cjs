// 產生 assets/icon.png：npx electron build/icon.cjs
const { app, BrowserWindow } = require('electron'); const fs = require('fs'), path = require('path');
app.commandLine.appendSwitch('force-device-scale-factor', '1');
app.whenReady().then(async () => {
  const w = new BrowserWindow({ show: false, width: 600, height: 600, webPreferences: { offscreen: true } });
  await w.loadURL('data:text/html,<body></body>');
  const svg = fs.readFileSync(path.join(__dirname, '../assets/icon.svg')).toString('base64');
  const url = await w.webContents.executeJavaScript(`new Promise((ok, bad) => { const i = new Image(); i.onerror = bad; i.onload = () => { const c = document.createElement('canvas'); c.width = c.height = 512; c.getContext('2d').drawImage(i, 0, 0, 512, 512); ok(c.toDataURL('image/png')); }; i.src = 'data:image/svg+xml;base64,${svg}'; })`);
  fs.writeFileSync(path.join(__dirname, '../assets/icon.png'), Buffer.from(url.split(',')[1], 'base64')); app.exit(0);
});
