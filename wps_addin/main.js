// MWL工具 · WPS 演示加载项
// 这个文件由 index.html 引入，WPS 启动时加载。
// 它只做一件事：把「按一下按钮」变成「调用本地 Python 桥」。
// 真正的排版计算、COM 读写全在 wps_bridge.py 那侧，这里不碰形状。

var BRIDGE = "http://127.0.0.1:8619";
var BRIDGE_HINT = "后台服务没有启动。\n\n"
    + "源码版：双击文件夹里的 start_wps_bridge.bat；\n"
    + "便携版：双击文件夹里的 MLTools-WPS.exe（或重新运行一次安装程序）。\n\n"
    + "启动后再按一次这个按钮。";
var lineOn = false;          // 画线模式当前状态，和桥保持一致
var lineHinted = false;      // 手势说明只弹一次，别每次开都烦人
var lockOn = false;          // 当前页是否已「锁定位置」
var toastScale = 0.4;        // 提示停留倍率（后台「排版参数 → 提示速度」可调）

// ---------------------------------------------------------------- 生命周期

function OnAddinLoad(ribbonUI) {
    try {
        if (typeof window.Application.ribbonUI != "object") {
            window.Application.ribbonUI = ribbonUI;
        }
    } catch (e) { }
    hello();
    syncLineState();
    syncLockState();
    syncToastSpeed();
    try {
        if (!window._toastTimer) { window._toastTimer = setInterval(syncToastSpeed, 1500); }
    } catch (e) { }
    return true;
}

function hello() {
    api("/api/hello", { nonce: "wpp-" + new Date().getTime() }, function () { });
}

// 非模态、自动消失的成功提示（不再弹「确定」框）。错误仍用 alert。
function toast(msg, ms) {
    try {
        var dur = Math.max(700, Math.round((ms || 2600) * toastScale));
        var url = GetUrlPath() + "/ui/toast.html?m=" + encodeURIComponent(msg)
            + "&ms=" + dur;
        window.Application.ShowDialog(url, "MWL工具",
            Math.round(380 * window.devicePixelRatio),
            Math.round(132 * window.devicePixelRatio), false);
    } catch (e) {
        alert(msg);
    }
}

function syncToastSpeed() {
    api("/api/settings", null, function (res, err) {
        if (err || !res || !res.ok) { return; }
        var v = parseFloat(res.toast_scale);
        if (isFinite(v) && v >= 0.25 && v <= 1.5) { toastScale = v; }
    });
}

function GetImage(control) {
    switch (control.Id) {
        case "btnLayout": return "images/layout.svg";
        case "btnUndo": return "images/undo.svg";
        case "btnSize": return "images/size.svg";
        case "btnSnap": return "images/snapshot.svg";
        case "btnRestore": return "images/restore.svg";
        case "btnLock": return lockOn ? "images/lock_on.svg" : "images/lock.svg";
        case "btnUnlock": return "images/unlock.svg";
        case "btnExportOne": return "images/export.svg";
        case "btnExportSel": return "images/export_pages.svg";
        // 开启状态靠换图标表达：WPS 的 ribbon 只认 getImage，
        // 不支持 getPressed（写了会让整个 customUI 解析失败、选项卡直接消失）。
        case "btnLine": return lineOn ? "images/line_on.svg" : "images/line.svg";
        case "btnSetting": return "images/setting.svg";
        case "btnHelp": return "images/help.svg";
        default: return "images/layout.svg";
    }
}

function OnAction(control) {
    switch (control.Id) {
        case "btnLayout": doLayout(); break;
        case "btnUndo": doUndo(); break;
        case "btnSize": openSizeDialog(); break;
        case "btnSnap": doSnapshot(); break;
        case "btnRestore": doRestore(); break;
        case "btnLock": doLock(); break;
        case "btnUnlock": doUnlock(); break;
        case "btnExportOne": doExport("current"); break;
        case "btnExportSel": doExport("selection"); break;
        case "btnLine": doLineMode(); break;
        case "btnSetting": openSettings(); break;
        case "btnHelp": openHelp(); break;
    }
}

// ------------------------------------------------------------------ 按钮

function doLayout() {
    api("/api/layout", null, function (res, err) {
        if (err) { alert(failHint(err)); return; }
        if (!res.ok) { alert("没有排版：\n\n" + res.error); return; }

        var where = res.source === "selection" ? "选中的" : "整页的";
        var lines = ["已把" + where + res.count + " 张图片排成 " + res.rows + " 行。"];
        if (res.cropped) {
            // 以前的提示不提裁切，用户只会觉得"怎么图被切了"
            lines.push("其中 " + res.cropped + " 张为了填满格子做了居中裁切（Ctrl+Z 可撤销）。");
        }
        if (res.warnings && res.warnings.length) {
            lines.push("");
            for (var i = 0; i < res.warnings.length; i++) {
                lines.push("· " + res.warnings[i]);
            }
        }
        if (res.source === "slide") {
            lines.push("");
            lines.push("如果只想排其中几张，先选中它们再按一次；");
            lines.push("排错了按「撤销排版」（只撤这一页，其他页不动）。");
        }
        // 选中几张、没裁切、没警告时保持安静，别每次成功都弹窗
        var noisy = (res.source === "slide") || res.cropped
            || (res.warnings && res.warnings.length > 0);
        if (noisy) { toast(lines.join("\n"), 4200); }
    });
}

function doUndo() {
    api("/api/undo", null, function (res, err) {
        if (err) { alert(failHint(err)); return; }
        if (!res.ok) { alert("无法撤销：\n\n" + res.error); return; }
        toast("已还原本页 " + res.count + " 张图片（上一次操作前的状态）。\n其他页没有改动。", 2600);
    });
}

// ------------------------------------------------------------------ 导出
// mode: "current"（当前页）/ "selection"（选中的页，没选就是当前页）
// 服务端生成副本、删掉别的页、另存为 .pptx，然后打开所在文件夹。

function doExport(mode) {
    api("/api/export", { mode: mode, open: "1" }, function (res, err) {
        if (err) { alert(failHint(err)); return; }
        if (!res.ok) { alert("没有导出：\n\n" + res.error); return; }
        var what = res.count > 1 ? ("这 " + res.count + " 页") : "这一页";
        toast("已把" + what + "导出成一个 pptx：\n" + res.path + "\n"
            + "（原文件没动，文件夹已打开）", 4500);
    });
}

function openSettings() {
    // 不先 ping：ping 会做一次完整的 COM 探测，排版正在算的时候能把参数窗口
    // 卡几十秒。页面自己会在服务没起来时给出提示。
    try {
        window.Application.ShowDialog(
            GetUrlPath() + "/ui/settings.html", "MWL工具 · 排版参数",
            Math.round(360 * window.devicePixelRatio),
            Math.round(300 * window.devicePixelRatio), false);
    } catch (e) {
        alert("打不开参数窗口：" + e.message);
    }
}

// ------------------------------------------------------------------ 保护
// 统一大小 / 本页快照 / 还原本页 / 锁定位置

function openSizeDialog() {
    try {
        window.Application.ShowDialog(
            GetUrlPath() + "/ui/size.html", "MWL工具 · 统一大小",
            Math.round(390 * window.devicePixelRatio),
            Math.round(320 * window.devicePixelRatio), false);
    } catch (e) {
        alert("打不开统一大小窗口：" + e.message);
    }
}

function doSnapshot() {
    api("/api/snapshot", { action: "take" }, function (res, err) {
        if (err) { alert(failHint(err)); return; }
        if (!res.ok) { alert("没有拍成快照：\n\n" + res.error); return; }
        toast("已给本页 " + res.count + " 个对象拍了快照（" + res.when + "）。\n"
            + "之后乱了按「还原本页」。", 3200);
    });
}

function doRestore() {
    api("/api/snapshot", { action: "restore" }, function (res, err) {
        if (err) { alert(failHint(err)); return; }
        if (!res.ok) { alert("没有还原：\n\n" + res.error); return; }
        toast(res.msg, 2800);
    });
}

function doLock() {
    api("/api/lock", { set: "on" }, function (res, err) {
        if (err) { alert(failHint(err)); return; }
        if (!res.ok) { alert("锁定失败：\n\n" + res.error); return; }
        lockOn = !!res.on;
        invalidateControl("btnLock");
        invalidateControl("btnUnlock");
        if (res.was_on) {
            if (res.added) {
                toast("又锁定了 " + res.added + " 个对象，本页现在共 " + res.count + " 个被锁。", 2800);
            } else {
                toast("本页已经锁定了 " + res.count + " 个对象。要再锁别的，先选中它再按「锁定」。", 2800);
            }
            return;
        }
        toast("已锁定选中的 " + res.count + " 个对象（拖不动、选不中）。\n"
            + "要解锁按旁边的「解锁」。", 2800);
    });
}

function doUnlock() {
    api("/api/lock", { set: "off" }, function (res, err) {
        if (err) { alert(failHint(err)); return; }
        if (!res.ok) { alert("解锁失败：\n\n" + res.error); return; }
        lockOn = !!res.on;
        invalidateControl("btnLock");
        invalidateControl("btnUnlock");
        if (res.was_on) {
            var msg = "已解锁：这一页被锁的对象可以自由移动了。";
            if (res.shift && typeof res.shift.max_position_delta_pt === "number") {
                msg += "\n\n位置变化量（最大）："
                    + res.shift.max_position_delta_pt.toFixed(2) + " pt";
                if (res.shift.after_max_position_delta_pt < 0.05) {
                    msg += "；已按锁定前的位置写回（偏差 "
                        + res.shift.after_max_position_delta_pt.toFixed(2) + " pt）。";
                } else {
                    msg += "；写回后仍有 "
                        + res.shift.after_max_position_delta_pt.toFixed(2) + " pt 偏差。";
                }
            }
            toast(msg, 3200);
        } else {
            toast("这一页现在没有锁定的对象。", 2200);
        }
    });
}

function syncLockState() {
    api("/api/lock", null, function (res, err) {
        if (err || !res || !res.ok) { return; }
        lockOn = !!res.on;
        invalidateControl("btnLock");
        invalidateControl("btnUnlock");
    });
}

function invalidateControl(id) {
    try { window.Application.ribbonUI.InvalidateControl(id); } catch (e) { }
}

// -------------------------------------------------------------- 画线模式
// 真正的钩子装在后台服务进程里（wps_bridge.py -> line_mode.py），
// 这里只负责「按一下 -> 通知它切一下 -> 把按钮状态对上」。

function doLineMode() {
    api("/api/line", { set: "toggle" }, function (res, err) {
        if (err) { alert(failHint(err)); return; }
        if (!res.ok) {
            alert("画线模式没打开：\n\n" + (res.error || "未知原因"));
            syncLineState();
            return;
        }
        lineOn = !!res.on;
        invalidateLine();
        if (lineOn) {
            if (!lineHinted) {
                lineHinted = true;
                if (res.ready === false) {
                    // 连不上 WPS 时不吞滚轮，所以这里得说清楚"为什么没效果"
                    alert("画线模式已开启，但没连上 WPS 演示。\n\n"
                        + "滚轮会保持原来的行为（不会白吞）。\n"
                        + "先在 WPS 里打开一份 .pptx，再按一次这个按钮。");
                } else {
                    toast("画线模式已开启。\n"
                        + "滚轮=上下移动｜Ctrl=原生粗调｜Shift=左右｜中键/Alt=上下\n"
                        + "版式里临时加了 4 个远边界桩，滚轮不容易跳页；再按一次关闭。", 4200);
                }
            }
        } else {
            toast("画线模式已关闭，滚轮恢复原来的行为。", 2000);
        }
    });
}

function syncLineState() {
    api("/api/line", null, function (res, err) {
        if (err || !res || !res.ok) { return; }
        lineOn = !!res.on;
        invalidateLine();
    });
}

function invalidateLine() {
    try {
        window.Application.ribbonUI.InvalidateControl("btnLine");
    } catch (e) { }
}

function openHelp() {
    try {
        window.Application.ShowDialog(
            GetUrlPath() + "/ui/help.html", "MWL工具 · 怎么用",
            Math.round(520 * window.devicePixelRatio),
            Math.round(560 * window.devicePixelRatio), false);
    } catch (e) {
        alert("打不开说明窗口：" + e.message);
    }
}

// ------------------------------------------------------------------ 工具

// 出错时说人话：以前超时 / 返回坏 JSON 也一律提示"服务没启动"，完全误导
function failHint(err) {
    if (err === "timeout") {
        return "这次算太久了（超过 90 秒还没算完）。\n\n"
            + "照片越多越慢：可以先分两页排，或者少选几张。";
    }
    if (err === "bad-json") {
        return "后台服务回了看不懂的内容。\n\n"
            + "多半是 8619 端口被别的程序占了 —— 看 wps_bridge.log 末尾。";
    }
    return BRIDGE_HINT;
}

function api(path, params, cb) {
    var called = false;
    // 一次请求只回一次：readyState=4 和 ontimeout 有可能都触发，
    // 以前会连着弹两个窗
    function reply(data, err) {
        if (called) { return; }
        called = true;
        cb(data, err);
    }

    var url = BRIDGE + path;
    if (params) {
        var parts = [];
        for (var k in params) {
            if (params.hasOwnProperty(k)) {
                parts.push(encodeURIComponent(k) + "=" + encodeURIComponent(params[k]));
            }
        }
        if (parts.length) { url += "?" + parts.join("&"); }
    }

    var xhr = new XMLHttpRequest();
    xhr.open("GET", url, true);
    xhr.timeout = 90000;
    xhr.onreadystatechange = function () {
        if (xhr.readyState !== 4 || called) { return; }
        if (xhr.status === 0) { reply(null, "offline"); return; }   // 服务没起来
        var data = null;
        try { data = JSON.parse(xhr.responseText); } catch (e) { }
        if (!data) { reply(null, "bad-json"); return; }
        // 业务错误放在 200 里，状态码只表示链路是否通
        reply(data, null);
    };
    xhr.ontimeout = function () { reply(null, "timeout"); };
    xhr.onerror = function () { reply(null, "offline"); };
    xhr.send();
}

function GetUrlPath() {
    var e = document.location.toString();
    e = decodeURI(e);
    if (e.indexOf("/") !== -1) { e = e.substring(0, e.lastIndexOf("/")); }
    return e;
}
