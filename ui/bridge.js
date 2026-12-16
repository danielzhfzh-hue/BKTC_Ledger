"use strict";
(() => {
  const themeKey = "ledger.appearance";
  const toggle = document.getElementById("themeSwitch");
  function applyTheme(theme) {
    const blue = theme === "classic";
    document.documentElement.classList.toggle("classic", blue);
    toggle.setAttribute("aria-pressed", String(blue));
    toggle.querySelector("span").textContent = blue ? "切换新版 UI" : "切换老版 UI";
  }
  applyTheme(localStorage.getItem(themeKey));
  toggle.onclick = () => {
    const next = document.documentElement.classList.contains("classic") ? "modern" : "classic";
    localStorage.setItem(themeKey, next);
    applyTheme(next);
  };
  window.addEventListener("storage", event => {
    if (event.key === themeKey) applyTheme(event.newValue);
  });
  const key = location.hash.slice(1) || localStorage.getItem("ledgerBrowser") || sessionStorage.getItem("ledgerAccess") || "";
  if (location.hash) history.replaceState(null, "", "/");
  let token;
  async function request(name, args, credential = token) {
    let response;
    try {
      response = await fetch("/api", {
        method: "POST", headers: {"Content-Type":"application/json", Authorization:"Bearer " + credential},
        body: JSON.stringify([name, args]), keepalive: name === "disconnect"
      });
    } catch (_) {
      throw new Error("本地服务已断开，请重新启动 Ledger Web");
    }
    const result = await response.json();
    if (!response.ok) throw new Error(result.error || "本地服务请求失败");
    return result.value;
  }
  window.addEventListener("DOMContentLoaded", async () => {
    try {
      const connection = await request("connect", [], key);
      window.ledgerStartup = { connected: performance.now() };
      $("erpRefreshStatus").textContent = "正在读取本地台账…";
      token = connection.token;
      if (connection.device) localStorage.setItem("ledgerBrowser", connection.device);
      if (!connection.resident) sessionStorage.setItem("ledgerAccess", key);
      window.ledgerCall = async (name, args) => {
        if (name === "open_path") return downloadAttachment(await request("file", args));
        return request(name, args);
      };
      const label = connection.preview ? "纯网页版 · 测试副本" : "纯网页版";
      window.ledgerPageTitle = document.title = "Ledger Web · " + label;
      document.querySelector(".erp-nav-brand small").textContent = label;
      $("webInfo").textContent = (connection.preview ? "测试副本与正式库、混合版相互独立。" : "") +
        "关闭最后一个标签页约 15 秒后停止本地服务。";
      if (connection.resident) {
        $("webInfo").textContent = "登录后常驻 · 按 Ctrl+D 收藏 " + location.origin + "/，关页后服务继续运行。";
        $("stopWeb").textContent = "退出后台服务";
      }
      const banner = document.createElement("button");
      banner.hidden = true;
      banner.style.cssText = "position:fixed;bottom:32px;right:22px;z-index:120;background:#12634e;color:white;padding:10px 18px";
      document.body.append(banner);
      banner.onclick = () => {
        if (state.dirty || state._saving || state.quoteDirty) return toast("有未保存的修改，请先保留修改再刷新", "error");
        location.reload();
      };
      let stopped = false;
      let timer;
      async function heartbeat() {
        if (stopped) return;
        try {
          const info = await request("heartbeat", []);
          if (info.web && window.ledgerWebVersion && info.web !== window.ledgerWebVersion) {
            banner.textContent = "新界面 v" + info.web + " 已就绪 · 刷新";
            banner.hidden = false;
          } else if (info.revision > state.databaseInfo?.revision) {
            banner.textContent = "其他页面已保存修改 · 刷新查看";
            banner.hidden = false;
          } else banner.hidden = true;
          timer = setTimeout(heartbeat, 100);
        } catch (_) {
          if (!stopped) setStatus("本地服务连接中断，请重新启动 Ledger Web", "error");
        }
      }
      heartbeat();
      $("stopWeb").onclick = async () => {
        if (state.dirty || state.quoteDirty || state._saving) return toast("请先保存当前修改", "error");
        if (!confirm("停止本地服务？下次使用请重新启动 Ledger Web。")) return;
        try {
          await request("stop", []);
          stopped = true;
          clearTimeout(timer);
          for (const child of document.body.children) child.style.display = "none";
          const message = document.createElement("h2");
          message.textContent = "Ledger Web 已停止，可以关闭此标签页。";
          message.style.cssText = "margin:auto;padding:32px";
          document.body.append(message);
        } catch (e) { toast(String(e), "error"); }
      };
      $("webUpdate").onclick = async () => {
        const button = $("webUpdate");
        button.disabled = true;
        try {
          const version = await request("check_web_update", []);
          if (version === window.ledgerWebVersion) return toast("当前界面已是最新版本", "ok");
          if (state.dirty || state.quoteDirty || state._saving) return toast("新界面已就绪，保存修改后再刷新", "ok");
          if (confirm("界面 v" + version + " 已校验通过，立即刷新？")) location.reload();
        } catch (e) { toast("无法更新界面，继续使用当前版本。" + String(e), "error"); }
        finally { button.disabled = false; }
      };
      window.addEventListener("pagehide", e => {
        if (!stopped && !e.persisted) request("disconnect", []).catch(() => {});
      });
      await startLedger();
    } catch (e) {
      $("webInfo").textContent = String(e);
      setStatus(String(e), "error");
      toast(String(e), "error");
    }
  });
})();

function downloadAttachment(file) {
  const bytes = Uint8Array.from(atob(file.data), c => c.charCodeAt(0));
  const url = URL.createObjectURL(new Blob([bytes], {type: "application/octet-stream"}));
  const link = document.createElement("a");
  link.href = url;
  link.download = file.name;
  document.body.append(link);
  link.click();
  link.remove();
  setTimeout(() => URL.revokeObjectURL(url), 30000);
}

function chooseWorkbook() {
  return new Promise(resolve => {
    const input = document.createElement("input");
    input.type = "file";
    input.accept = ".xlsx";
    input.onchange = () => resolve(input.files[0]);
    input.oncancel = () => resolve(null);
    input.click();
  });
}

async function encodeWorkbook(file) {
  if (file.size > 23 * 1024 * 1024) throw new Error("工作簿过大，请选择 23 MB 以内的文件");
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(reader.result.split(",")[1]);
    reader.onerror = () => reject(reader.error);
    reader.readAsDataURL(file);
  });
}
