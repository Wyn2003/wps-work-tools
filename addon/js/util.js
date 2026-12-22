//在后续的wps版本中，wps的所有枚举值都会通过wps.Enum对象来自动支持，现阶段先人工定义
//（与官方 wpsjs 模板 js/util.js 一致）
var WPS_Enum = {
    msoCTPDockPositionLeft: 0,
    msoCTPDockPositionRight: 2
}

function GetUrlPath() {
    let e = document.location.toString()
    return -1 != (e = decodeURI(e)).indexOf("/") && (e = e.substring(0, e.lastIndexOf("/"))), e
}

// ---- 以下为本插件辅助函数 ----

// 宿主应用对象：官方模板用 window.Application；个别环境下回退到 wps.*Application()
function WWT_App() {
    if (typeof window.Application !== "undefined" && window.Application) return window.Application
    try {
        if (window.wps && window.wps.WpsApplication && window.wps.WpsApplication()) return window.wps.WpsApplication()
    } catch (e) {}
    try {
        if (window.wps && window.wps.EtApplication && window.wps.EtApplication()) return window.wps.EtApplication()
    } catch (e2) {}
    return null
}

// 判断宿主：文字 wps / 表格 et
function WWT_HostType() {
    try {
        var app = window.Application
        if (app) {
            if (app.ActiveWorkbook) return "et"
            if (app.ActiveDocument) return "wps"
            if (typeof app.Workbooks !== "undefined" && typeof app.Documents === "undefined") return "et"
            if (typeof app.Documents !== "undefined" && typeof app.Workbooks === "undefined") return "wps"
        }
    } catch (e) {}
    try {
        if (window.wps && window.wps.EtApplication && window.wps.EtApplication().ActiveWorkbook) return "et"
    } catch (e2) {}
    try {
        if (window.wps && window.wps.WpsApplication && window.wps.WpsApplication().ActiveDocument) return "wps"
    } catch (e3) {}
    return "unknown"
}

// PluginStorage：官方模板走 window.Application.PluginStorage
function WWT_StorageGet(key) {
    try { return window.Application.PluginStorage.getItem(key) } catch (e) {}
    try { return window.wps.PluginStorage.getItem(key) } catch (e2) {}
    try { return window.localStorage.getItem(key) } catch (e3) { return null }
}

function WWT_StorageSet(key, val) {
    try { window.Application.PluginStorage.setItem(key, val); return } catch (e) {}
    try { window.wps.PluginStorage.setItem(key, val); return } catch (e2) {}
    try { window.localStorage.setItem(key, val) } catch (e3) {}
}
