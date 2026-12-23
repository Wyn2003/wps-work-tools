
// 功能区回调（与官方 wpsjs 模板 js/ribbon.js 一致：全局 function 声明，
// 通过 window.Application 调用 CreateTaskPane / PluginStorage / ribbonUI）

//这个函数在整个wps加载项中是第一个执行的
function OnAddinLoad(ribbonUI) {
    if (typeof (window.Application.ribbonUI) != "object") {
        window.Application.ribbonUI = ribbonUI
    }

    if (typeof (window.Application.Enum) != "object") { // 如果没有内置枚举值
        window.Application.Enum = WPS_Enum
    }

    return true
}

function WWT_OpenPane(tab) {
    var app = WWT_App()
    if (!app) {
        alert("工作工具：无法获取 WPS 应用对象，请重启 WPS 后重试。")
        return
    }
    WWT_StorageSet("WpsWorkTools_active_tab", tab || "random")
    var url = GetUrlPath() + "/ui/taskpane.html#" + (tab || "random")
    try {
        var tsId = WWT_StorageGet("WpsWorkTools_taskpane_id")
        var pane = null
        if (tsId) {
            try { pane = app.GetTaskPane(tsId) } catch (e) { pane = null }
        }
        if (pane) {
            // 已有面板且就在目标页签：只显示，不 Navigate 重载整页（v1.3.1 流畅度）
            var curTab = null
            try { curTab = WWT_StorageGet("WpsWorkTools_active_tab") } catch (e0) {}
            if (curTab === (tab || "random")) {
                pane.Visible = true
                return
            }
            // 已有面板：优先导航到目标页签，导航不可用则重建，保证页签切换生效
            var navigated = false
            try {
                if (pane.Navigate) { pane.Navigate(url); navigated = true }
            } catch (e2) { navigated = false }
            if (!navigated) {
                try { pane.Delete() } catch (e3) {}
                pane = null
            }
        }
        if (!pane) {
            pane = app.CreateTaskPane(url)
            WWT_StorageSet("WpsWorkTools_taskpane_id", pane.ID)
            try { pane.Width = 420 } catch (e4) {}
            try {
                var dock = (window.Application.Enum && window.Application.Enum.msoCTPDockPositionRight !== undefined)
                    ? window.Application.Enum.msoCTPDockPositionRight
                    : WPS_Enum.msoCTPDockPositionRight
                pane.DockPosition = dock
            } catch (e5) {}
        }
        try { if ((tab || "random") === "photo" && pane.Width < 400) pane.Width = 420 } catch (e6) {}
        pane.Visible = true
    } catch (err) {
        alert("打开工作工具面板失败：" + (err && err.message ? err.message : err))
    }
}

function OnAction(control) {
    const eleId = control.Id
    switch (eleId) {
        case "btnRandom":
            WWT_OpenPane("random")
            break
        case "btnRedReplace":
            WWT_OpenPane("red")
            break
        case "btnCalc":
            WWT_OpenPane("calc")
            break
        case "btnPhotoSize":
            WWT_OpenPane("photo")
            break
        case "btnReport":
            WWT_OpenPane("report")
            break
        case "btnPrefix":
            WWT_OpenPane("prefix")
            break
        case "btnAi":
            WWT_OpenPane("ai")
            break
        default:
            break
    }
    return true
}

function GetImage(control) {
    const eleId = control.Id
    switch (eleId) {
        case "btnRandom":
            return "images/random.svg"
        case "btnRedReplace":
            return "images/red.svg"
        case "btnCalc":
            return "images/calc.svg"
        case "btnPhotoSize":
            return "images/photo.svg"
        case "btnReport":
            return "images/report.svg"
        case "btnPrefix":
            return "images/prefix.svg"
        case "btnAi":
            return "images/ai.svg"
        default:
            ;
    }
    return "images/random.svg"
}

function OnGetEnabled(control) {
    return true
}

var WWT_HostTypeCache = null
function OnGetVisible(control) {
    const eleId = control.Id
    if (eleId === "btnPhotoSize" || eleId === "btnRedReplace" || eleId === "btnReport" || eleId === "btnAi") {
        // 照片统一尺寸、标红替换、报告汇总、AI助手仅 WPS 文字；表格里隐藏。宿主类型只判一次并缓存，
        // 避免功能区每次刷新都跨 JSAPI 读 ActiveWorkbook/ActiveDocument。
        if (!WWT_HostTypeCache) WWT_HostTypeCache = WWT_HostType()
        return WWT_HostTypeCache !== "et"
    }
    if (eleId === "btnCalc") {
        // 计算表：WPS 表格识别原 Excel 表，WPS 文字侧边栏内嵌生成，两边都显示
        return true
    }
    return true
}
