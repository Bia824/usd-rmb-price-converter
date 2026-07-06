const { contextBridge, ipcRenderer } = require("electron");

contextBridge.exposeInMainWorld("priceConverterUpdater", {
  checkForUpdates: () => ipcRenderer.invoke("check-for-updates"),
  onUpdateStatus: (callback) => {
    const listener = (_event, payload) => callback(payload);
    ipcRenderer.on("update-status", listener);

    return () => {
      ipcRenderer.removeListener("update-status", listener);
    };
  },
});
