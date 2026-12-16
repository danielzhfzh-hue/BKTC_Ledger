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
  const checkNow = location.hash.endsWith(":update");
  const key = location.hash.slice(1).replace(/:update$/, "") || localStorage.getItem("ledgerBrowser") || sessionStorage.getItem("ledgerAccess") || "";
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
      throw new Error("本地服务已断开，请重新启动 上海康肯营业管理系统");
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
      const label = connection.preview ? "测试副本" : connection.native ? "营业管理系统 · 客户端" : "营业管理系统 · 网页版";
      window.ledgerPageTitle = document.title = "上海康肯营业管理系统 · " + label;
      document.querySelector(".erp-nav-brand small").textContent = label;
      $("webInfo").textContent = (connection.preview ? "测试副本与正式库、混合版相互独立。" : "") +
        "关闭最后一个标签页约 15 秒后停止本地服务。";
      if (connection.resident) {
        $("webInfo").textContent = "登录后常驻 · 按 Ctrl+D 收藏 " + location.origin + "/，关页后服务继续运行。";
        $("stopWeb").textContent = "退出后台服务";
      }
      if (connection.platform === "mac") {
        $("webInfo").textContent = "macOS · Apple 芯片 · 数据仅存储在本机";
        $("stopWeb").hidden = true;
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
          if (!stopped) setStatus("本地服务连接中断，请重新启动 上海康肯营业管理系统", "error");
        }
      }
      heartbeat();
      $("stopWeb").onclick = async () => {
        if (state.dirty || state.quoteDirty || state._saving) return toast("请先保存当前修改", "error");
        if (!confirm("停止本地服务？下次使用请重新启动 上海康肯营业管理系统。")) return;
        try {
          await request("stop", []);
          stopped = true;
          clearTimeout(timer);
          for (const child of document.body.children) child.style.display = "none";
          const message = document.createElement("h2");
          message.textContent = "上海康肯营业管理系统 已停止，可以关闭此标签页。";
          message.style.cssText = "margin:auto;padding:32px";
          document.body.append(message);
        } catch (e) { toast(String(e), "error"); }
      };
      const panel = $("updatePanel"), button = $("webUpdate"), action = $("updateAction");
      const hide = $("updateHide"), meter = $("updateMeter");
      const dirty = () => state.dirty || state.quoteDirty || state._saving;
      const pause = ms => new Promise(resolve => setTimeout(resolve, ms));
      const mb = n => (n / 1048576).toFixed(1);
      let ready = null, downloading = false;
      function show(title, detail, label, run, locked=false) {
        $("updateTitle").textContent = title;
        $("updateDetail").textContent = detail;
        meter.hidden = !downloading;
        action.hidden = !label;
        action.textContent = label || "";
        action.onclick = run;
        hide.hidden = locked;
        hide.textContent = label ? "稍后" : "关闭";
        panel.oncancel = e => { if (locked) e.preventDefault(); };
        if (!panel.open) panel.showModal();
      }
      hide.onclick = () => panel.close();
      const failure = e => show("暂时无法更新", String(e.message || e), "重试", () => button.click());
      async function install() {
        if (dirty()) return show("请先保存修改", "更新包已就绪。保存后再次点击检查更新即可继续。");
        show("正在备份并准备重启", "正在校验安装文件和备份本地数据库，请勿关闭窗口。", null, null, true);
        try {
          await request("client_install", [ready.latest]);
          stopped = true;
          clearTimeout(timer);
          show("正在安装更新", "新版本启动后将自动恢复窗口，请稍候。", null, null, true);
          if (connection.native) return;
          await pause(2200);
          for (let i=0; i<120; i++) {
            try {
              const response = await fetch("/", {cache:"no-store",signal:AbortSignal.timeout(2500)});
              if (response.ok && (await response.text()).includes('id="erpSidebar"')) return location.reload();
            } catch (_) {}
            await pause(1000);
          }
          show("等待服务启动超时", "请从桌面打开客户端，确认服务状态后刷新。", "刷新", () => location.reload());
        } catch(e) { failure(e); }
      }
      function promptRestart() {
        show("更新已准备就绪", "版本 " + ready.latest + " 已校验。重启前请保存并关闭其他窗口，本窗口将自动恢复。", "立即重启", install);
      }
      async function download(info) {
        downloading = true;
        meter.value = 0;
        show("正在下载更新", "正在连接更新服务器…");
        hide.textContent = "后台下载";
        const start = performance.now();
        try {
          await request("client_download", [info.latest]);
          while (true) {
            await pause(350);
            const p = await request("client_progress", []);
            if (p.error) throw Error(p.error);
            const received = p.received || 0;
            meter.value = received / info.size;
            button.textContent = "下载中 " + Math.floor(100 * meter.value) + "%";
            $("updateDetail").textContent = mb(received) + " / " + mb(info.size) + " MB · " +
              mb(received * 1000 / (performance.now() - start)) + " MB/s";
            if (!p.running) break;
          }
          ready = info;
          downloading = false;
          button.textContent = "重启更新";
          promptRestart();
        } catch (e) {
          downloading = false;
          button.textContent = "检查更新";
          failure(e);
        }
      }
      button.onclick = async () => {
        if (downloading) return panel.showModal();
        if (ready) return promptRestart();
        button.disabled = true;
        show("正在检查更新", "正在获取并验证版本信息…");
        try {
          if (connection.platform) {
            const info = await request("client_check", []);
            if (info.error) throw Error(info.error);
            if (info.has_update) return show("发现版本 " + info.latest,
              "当前版本 " + info.current + " · " + mb(info.size) + " MB\n" + info.notes,
              "下载更新", () => download(info));
          }
          const version = await request("check_web_update", []);
          if (version === window.ledgerWebVersion) return show("已是最新版本", connection.platform ?
            "当前界面 " + version + " · 客户端 " + connection.version :
            "界面 " + version + "。旧版服务请从 Windows 托盘检查服务更新。");
          show("界面更新已就绪", "界面 " + version + " 已通过校验，刷新即可使用。", "刷新", () => {
            if (dirty()) return show("请先保存修改", "保存后再次检查更新即可刷新。");
            location.reload();
          });
        } catch (e) { failure(e); }
        finally { button.disabled = false; }
      };
      window.addEventListener("pagehide", e => {
        if (!stopped && !e.persisted) request("disconnect", []).catch(() => {});
      });
      await startLedger();
      if (connection.platform) {
        const result = await request("client_result", []);
        if (result) toast(result.ok ? "已更新到 " + result.version : result.message, result.ok ? "ok" : "error");
      }
      if (checkNow) button.click();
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
