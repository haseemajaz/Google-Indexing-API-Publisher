module.exports = {
  version: "1.0",
  title: "Google Indexing API Publisher",
  description: "Submit URLs to Google's Indexing API in bulk, with a simple GUI. Pick your service-account JSON key and an Excel file of URLs, and get faster indexing.",
  icon: "icon.png",
  menu: async (kernel) => {
    let installed = await kernel.exists(__dirname, "env")
    let installing = kernel.running(__dirname, "install.json")
    if (installing) {
      return [{ default: true, icon: "fa-solid fa-plug", text: "Installing", href: "install.json" }]
    } else if (installed) {
      let running = kernel.running(__dirname, "start.json")
      if (running) {
        return [{ default: true, icon: "fa-solid fa-terminal", text: "Running", href: "start.json" }]
      } else {
        return [
          { default: true, icon: "fa-solid fa-power-off", text: "Start", href: "start.json" },
          { icon: "fa-solid fa-arrow-rotate-right", text: "Update", href: "update.json" },
          { icon: "fa-solid fa-trash", text: "Reset", href: "reset.json" }
          ]
      }
    } else {
      return [{ default: true, icon: "fa-solid fa-plug", text: "Install", href: "install.json" }]
    }
  }
}
