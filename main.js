const { app, BrowserWindow, ipcMain, shell, dialog } = require('electron');
const path = require('path');
const { execFile } = require('child_process');

function createWindow() {
  const win = new BrowserWindow({
    width: 600,
    height: 500,
    webPreferences: {
      preload: path.join(__dirname, 'preload.js'),
      contextIsolation: true
    }
  });

  win.loadFile('index.html');
}

app.whenReady().then(() => {
  createWindow();

  ipcMain.handle('open-word', async () => {

    // ⭐⭐⭐ 수정하는 부분 ⭐⭐⭐
    const filePath = 'C:\\reports\\일일보고서.docx';

    const result = await shell.openPath(filePath);

    if (result) {
      return { ok: false, message: result };
    }

    return { ok: true };
  });

  ipcMain.handle('open-report', async () => {
    const filePath = 'C:\\reports\\3_핵심예제.xlsm';

    const result = await shell.openPath(filePath);

    if (result) {
      return { ok: false, message: result };
    }

    return { ok: true };
  });

  ipcMain.handle('apply-blue-theme', async (event) => {
    // 파일 선택 다이얼로그
    const { canceled, filePaths } = await dialog.showOpenDialog({
      title: 'PPTX 파일 선택',
      defaultPath: 'C:\\reports',
      filters: [{ name: 'PowerPoint', extensions: ['pptx', 'ppt'] }],
      properties: ['openFile']
    });

    if (canceled || filePaths.length === 0) {
      return { ok: true, cancelled: true };
    }

    const pptxPath = filePaths[0];

    const ps = `
$ErrorActionPreference = 'Stop'
$pptxPath = '${pptxPath.replace(/'/g, "''")}'
$themeFile = Get-ChildItem 'C:\\reports' -Filter '*blue*.thmx' | Select-Object -First 1
if (-not $themeFile) { throw '테마 파일을 찾을 수 없습니다 (C:\\reports\\*blue*.thmx)' }
$themePath = $themeFile.FullName
$ppt = New-Object -ComObject PowerPoint.Application
$ppt.Visible = 1
$pres = $ppt.Presentations.Open($pptxPath)
$pres.ApplyTheme($themePath)
$pres.Save()
`;

    return new Promise((resolve) => {
      execFile('powershell.exe', ['-NoProfile', '-NonInteractive', '-Command', ps], (err, stdout, stderr) => {
        if (err) {
          resolve({ ok: false, message: stderr || err.message });
        } else {
          resolve({ ok: true });
        }
      });
    });
  });

  ipcMain.handle('open-youtube', async () => {
    await shell.openExternal('https://www.youtube.com/');
    return { ok: true };
  });

  ipcMain.handle('new-blue-presentation', async () => {
    const ps = `
$ErrorActionPreference = 'Stop'
$themeFile = Get-ChildItem 'C:\\reports' -Filter '*blue*.thmx' | Select-Object -First 1
if (-not $themeFile) { throw '테마 파일을 찾을 수 없습니다 (C:\\reports\\*blue*.thmx)' }
$themePath = $themeFile.FullName
$ppt = New-Object -ComObject PowerPoint.Application
$ppt.Visible = 1
$pres = $ppt.Presentations.Add()
$pres.ApplyTheme($themePath)
`;

    return new Promise((resolve) => {
      execFile('powershell.exe', ['-NoProfile', '-NonInteractive', '-Command', ps], (err, stdout, stderr) => {
        if (err) {
          resolve({ ok: false, message: stderr || err.message });
        } else {
          resolve({ ok: true });
        }
      });
    });
  });
});