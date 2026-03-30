const { app, BrowserWindow, ipcMain, dialog } = require('electron');
const fs = require('fs');
const path = require('path');
const { generateRAMSPack } = require('./pdfGenerator');

let mainWindow;

function getTemplatesPath() {
  if (app.isPackaged) {
    return path.join(process.resourcesPath, 'templates');
  }
  return path.join(__dirname, '..');
}

function validatePackagedTemplates() {
  if (!app.isPackaged) return true;
  const dir = getTemplatesPath();
  const cfgPath = path.join(dir, 'templates.json');
  if (!fs.existsSync(cfgPath)) {
    dialog.showErrorBox(
      'RAMS Document Builder',
      'Template configuration is missing. Reinstall the app or run a fresh build with all .docx files in the project folder.\n\nExpected:\n' + cfgPath,
    );
    return false;
  }
  let config;
  try {
    config = JSON.parse(fs.readFileSync(cfgPath, 'utf8'));
  } catch (e) {
    dialog.showErrorBox('RAMS Document Builder', 'Could not read templates.json:\n' + e.message);
    return false;
  }
  const msPath = path.join(dir, config.methodStatement.filename);
  if (!fs.existsSync(msPath)) {
    dialog.showErrorBox(
      'RAMS Document Builder',
      'Method Statement file is missing from the installation:\n' + msPath + '\n\nRebuild the installer with that file next to templates.json.',
    );
    return false;
  }
  const missing = [];
  for (const ra of config.riskAssessments || []) {
    const p = path.join(dir, ra.filename);
    if (!fs.existsSync(p)) missing.push(ra.filename);
  }
  if (missing.length) {
    dialog.showErrorBox(
      'RAMS Document Builder',
      'Some Risk Assessment templates were not packaged (' +
        missing.length +
        ' missing).\n\nExamples:\n' +
        missing.slice(0, 5).join('\n') +
        (missing.length > 5 ? '\n…' : '') +
        '\n\nRebuild on a PC that has every .docx in the project folder next to templates.json.',
    );
    return false;
  }
  return true;
}

function createWindow() {
  mainWindow = new BrowserWindow({
    width: 900,
    height: 820,
    minWidth: 800,
    minHeight: 700,
    webPreferences: {
      preload: path.join(__dirname, 'preload.js'),
      contextIsolation: true,
      nodeIntegration: false,
    },
    title: 'RAMS Document Builder',
    autoHideMenuBar: true,
  });

  const isDev = !app.isPackaged;
  if (isDev) {
    mainWindow.loadURL('http://localhost:3456');
  } else {
    mainWindow.loadFile(path.join(__dirname, '..', 'dist', 'index.html'));
  }
}

ipcMain.handle('get-templates-config', async () => {
  const cfgPath = path.join(getTemplatesPath(), 'templates.json');
  const raw = fs.readFileSync(cfgPath, 'utf8');
  return JSON.parse(raw);
});

ipcMain.handle('select-output-folder', async () => {
  const result = await dialog.showOpenDialog(mainWindow, {
    properties: ['openDirectory'],
    title: 'Select Output Folder',
  });
  if (result.canceled) return null;
  return result.filePaths[0];
});

ipcMain.handle('generate-rams', async (event, payload) => {
  const { jobDetails, selectedRAs, outputFolder } = payload;
  const templatesPath = getTemplatesPath();

  try {
    const outputFilename = `${jobDetails.jobNumber} - ${jobDetails.siteName} - RAMS Pack.docx`;
    const outputPath = path.resolve(outputFolder, outputFilename);

    await generateRAMSPack({
      jobDetails,
      selectedRAs,
      templatesPath,
      outputPath,
      onProgress: (message) => {
        if (mainWindow && !mainWindow.isDestroyed()) {
          mainWindow.webContents.send('generation-progress', message);
        }
      },
    });

    return { success: true, outputPath };
  } catch (err) {
    const msg = err && err.message ? err.message : String(err);
    if (mainWindow && !mainWindow.isDestroyed()) {
      dialog.showMessageBox(mainWindow, {
        type: 'error',
        title: 'Could not generate RAMS pack',
        message: msg.length > 2000 ? msg.slice(0, 2000) + '\n…' : msg,
      });
    }
    return { success: false, error: msg };
  }
});

app.whenReady().then(() => {
  validatePackagedTemplates();
  createWindow();
});

app.on('window-all-closed', () => {
  app.quit();
});

app.on('activate', () => {
  if (BrowserWindow.getAllWindows().length === 0) {
    createWindow();
  }
});
