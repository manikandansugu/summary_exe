const { app, BrowserWindow, ipcMain, dialog } = require("electron");
const path = require("path");
const { spawn } = require("child_process");
const fs = require("fs");

let mainWindow;
let pythonProcess = null;
const isDev = !app.isPackaged;

function createWindow() {
  mainWindow = new BrowserWindow({
    width: 1200,
    height: 800,
    webPreferences: {
      nodeIntegration: true,
      contextIsolation: false,
    },
    icon: path.join(__dirname, "build", "icon.ico"),
  });

  mainWindow.loadFile("index.html");
}

// ------- PYTHON SERVER --------
function stopPythonServer() {
  if (pythonProcess) {
    try {
      pythonProcess.kill("SIGTERM");
      pythonProcess.kill("SIGINT");
    } catch {}
    pythonProcess = null;
  }
}

function startPythonServer() {
  const pythonDir = path.join(__dirname, "python_server");
  const pythonScript = path.join(pythonDir, "main.py");
  const batScript = path.join(pythonDir, "launch_api.bat");

  stopPythonServer();

  if (isDev && fs.existsSync(batScript)) {
    // DEV: use launcher (venv + deps)
    pythonProcess = spawn(batScript, ["2"], {
      cwd: pythonDir,
      stdio: ["pipe", "pipe", "pipe"],
      shell: true,
    });
  } else {
    // EXE: call Python directly
    pythonProcess = spawn("python", [pythonScript], {
      cwd: pythonDir,
      stdio: ["pipe", "pipe", "pipe"],
    });
  }

  pythonProcess.stdout.on("data", (data) => {
    mainWindow?.webContents.send("server-log", data.toString());
  });
  pythonProcess.stderr.on("data", (data) => {
    mainWindow?.webContents.send("server-error", data.toString());
  });
  pythonProcess.on("close", () => {
    mainWindow?.webContents.send("server-stopped");
    pythonProcess = null;
  });
}

// ------- APP LIFECYCLE --------
app.whenReady().then(() => {
  createWindow();

  // Auto‑start Python a moment after UI appears
  setTimeout(() => {
    startPythonServer();
  }, 2000);
});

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

// IPC buttons still work
ipcMain.handle("start-server", async () => {
  startPythonServer();
  return "OK";
});
ipcMain.handle("stop-server", async () => {
  stopPythonServer();
  return "OK";
});
