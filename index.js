const { app, BrowserWindow, ipcMain, dialog } = require("electron");
const path = require("path");
const { spawn } = require("child_process");
const fs = require("fs");

let mainWindow;
let pythonProcess = null;

function createWindow() {
  mainWindow = new BrowserWindow({
    width: 1200,
    height: 800,
    webPreferences: {
      nodeIntegration: true,
      contextIsolation: false,
    },
    icon: path.join(__dirname, "build/icon.ico"),
  });

  mainWindow.loadFile("index.html");

  // Open DevTools in development
  // mainWindow.webContents.openDevTools();
}

app.whenReady().then(createWindow);

app.on("window-all-closed", () => {
  if (process.platform !== "darwin") {
    stopPythonServer();
    app.quit();
  }
});

app.on("activate", () => {
  if (BrowserWindow.getAllWindows().length === 0) {
    createWindow();
  }
});

// Python Server Management
function startPythonServer() {
  const pythonScript = path.join(__dirname, "python_server", "main.py");

  if (!fs.existsSync(pythonScript)) {
    dialog.showErrorBox("Error", "Python server files not found!");
    return;
  }

  // Check if Python is available
  pythonProcess = spawn("python", [pythonScript], {
    cwd: path.join(__dirname, "python_server"),
    stdio: ["pipe", "pipe", "pipe"],
  });

  pythonProcess.stdout.on("data", (data) => {
    console.log(`Python Server: ${data}`);
    mainWindow.webContents.send("server-log", data.toString());
  });

  pythonProcess.stderr.on("data", (data) => {
    console.error(`Python Error: ${data}`);
    mainWindow.webContents.send("server-error", data.toString());
  });

  pythonProcess.on("close", (code) => {
    console.log(`Python server exited with code ${code}`);
    mainWindow.webContents.send("server-stopped");
    pythonProcess = null;
  });
}

function stopPythonServer() {
  if (pythonProcess) {
    pythonProcess.kill();
    pythonProcess = null;
  }
}

// IPC Handlers
ipcMain.handle("start-server", () => {
  startPythonServer();
  return "Server started";
});

ipcMain.handle("stop-server", () => {
  stopPythonServer();
  return "Server stopped";
});

ipcMain.handle("open-browser", () => {
  const { shell } = require("electron");
  shell.openExternal("http://localhost:8000");
});

ipcMain.handle("select-folder", async () => {
  const result = await dialog.showOpenDialog(mainWindow, {
    properties: ["openDirectory"],
  });
  return result.filePaths[0] || null;
});
