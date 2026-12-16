"use strict";
(() => {
  const key = location.hash.slice(1) || sessionStorage.getItem("ledgerAccess");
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
      throw new Error("本地服务连接中断，请确认 Ledger 桌面端仍在运行");
    }
    const result = await response.json();
    if (!response.ok) throw new Error(result.error || "本地服务请求失败");
    return result.value;
  }
  window.addEventListener("DOMContentLoaded", async () => {
    try {
      const connection = await request("connect", [], key);
      token = connection.token;
      sessionStorage.setItem("ledgerAccess", key);
      window.ledgerCall = request;
      const desktop = connection.desktop;
      $("openBrowser").hidden = !desktop;
      $("webUpdate").hidden = !desktop;
      $("hybridInfo").textContent = desktop ? "仅限本机 · 网页与桌面共用数据库，退出桌面端将停止服务" :
        "本机浏览器 · 请保持桌面端运行。切换数据库和更新请使用桌面端。";
      if (connection.preview) {
        $("hybridInfo").textContent = "测试副本 · 修改不会同步至正式库。" + $("hybridInfo").textContent;
        document.title = "测试副本 · " + document.title;
        document.querySelector(".erp-nav-brand small").textContent = "开发版 · 测试副本";
        for (const id of ["btnPickStore","btnApplyStorePath","setStoreInput","btnCheckUpdate"]) $(id).disabled = true;
      }
      if (!desktop) {
        for (const id of ["btnPickStore","btnApplyStorePath","setStoreInput","btnSetOperator","setOperatorName","btnCheckUpdate","btnDownloadUpdate"]) {
          $(id).disabled = true;
          $(id).title = "请在桌面端操作";
        }
        $("updateInfo").textContent = "请在桌面端更新";
      }
      $("openBrowser").onclick = async () => {
        if (state.dirty || state.quoteDirty || state._saving) return toast("请先保存修改再打开浏览器", "error");
        try { await request("open_browser", []); } catch (e) { toast(String(e), "error"); }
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
        if (!e.persisted) request("disconnect", []).catch(() => {});
      });
      await startLedger(desktop);
    } catch (e) {
      setStatus(String(e), "error");
      toast(String(e), "error");
    }
  });
})();
