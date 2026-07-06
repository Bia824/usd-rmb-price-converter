const { app, BrowserWindow, dialog, ipcMain, shell } = require("electron");
const { autoUpdater } = require("electron-updater");
const path = require("path");

autoUpdater.autoDownload = true;
autoUpdater.autoInstallOnAppQuit = true;

const sendUpdateStatus = (payload) => {
  BrowserWindow.getAllWindows().forEach((window) => {
    window.webContents.send("update-status", payload);
  });
};

function setupAutoUpdater() {
  if (!app.isPackaged) return;

  autoUpdater.on("checking-for-update", () => {
    sendUpdateStatus({ type: "checking", message: "正在检查更新..." });
  });

  autoUpdater.on("update-available", (info) => {
    sendUpdateStatus({
      type: "available",
      message: `发现新版本 ${info.version}，正在下载...`,
    });
  });

  autoUpdater.on("update-not-available", () => {
    sendUpdateStatus({ type: "not-available", message: "当前已经是最新版本。" });
  });

  autoUpdater.on("update-downloaded", () => {
    sendUpdateStatus({ type: "downloaded", message: "新版本已下载完成，请重启更新。" });
    const focusedWindow = BrowserWindow.getFocusedWindow();
    dialog
      .showMessageBox(focusedWindow ?? undefined, {
        type: "info",
        buttons: ["立即重启更新", "稍后"],
        defaultId: 0,
        cancelId: 1,
        title: "发现新版本",
        message: "新版本已经下载完成，重启软件后生效。",
      })
      .then(({ response }) => {
        if (response === 0) {
          autoUpdater.quitAndInstall();
        }
      })
      .catch(() => {});
  });

  autoUpdater.on("error", (error) => {
    sendUpdateStatus({
      type: "error",
      message: `检查更新失败：${error instanceof Error ? error.message : String(error)}`,
    });
    console.error("Auto update failed:", error);
  });

  setTimeout(() => {
    autoUpdater.checkForUpdates().catch((error) => {
      console.error("Update check failed:", error);
    });
  }, 3000);
}

ipcMain.handle("check-for-updates", async () => {
  if (!app.isPackaged) {
    return { ok: false, message: "开发模式下不会检查更新。" };
  }

  try {
    await autoUpdater.checkForUpdates();
    return { ok: true, message: "已开始检查更新。" };
  } catch (error) {
    const message = error instanceof Error ? error.message : String(error);
    return { ok: false, message: `检查更新失败：${message}` };
  }
});

function createWindow() {
  const iconPath = path.join(__dirname, "..", "assets", "app-icon.ico");

  const win = new BrowserWindow({
    width: 1180,
    height: 760,
    minWidth: 960,
    minHeight: 640,
    title: "USD RMB Price Converter",
    icon: iconPath,
    backgroundColor: "#8acaa5",
    autoHideMenuBar: true,
    webPreferences: {
      contextIsolation: true,
      nodeIntegration: false,
      preload: path.join(__dirname, "preload.cjs"),
      sandbox: true,
    },
  });

  win.loadFile(path.join(__dirname, "..", "dist", "index.html"));

  win.webContents.setWindowOpenHandler(({ url }) => {
    shell.openExternal(url);
    return { action: "deny" };
  });
}

app.whenReady().then(() => {
  createWindow();
  setupAutoUpdater();

  app.on("activate", () => {
    if (BrowserWindow.getAllWindows().length === 0) {
      createWindow();
    }
  });
});

app.on("window-all-closed", () => {
  if (process.platform !== "darwin") {
    app.quit();
  }
});
