/* 管理员会话：令牌保存在 sessionStorage，同一标签页内页面间共享，关闭标签页即失效。
   权限以后端校验为准，这里的角色仅用于界面提示。 */
(function (global) {
    var API_BASE = 'https://trace-api.olywell.com';
    var KEY = 'device_mgmt_session';

    function load() {
        try {
            var s = JSON.parse(sessionStorage.getItem(KEY) || 'null');
            return s && s.token ? s : null;
        } catch (e) { return null; }
    }

    function parseRole(jwt) {
        try {
            var payload = jwt.split('.')[1].replace(/-/g, '+').replace(/_/g, '/');
            return JSON.parse(atob(payload)).role || null;
        } catch (e) { return null; }
    }

    function token() { var s = load(); return s ? s.token : null; }
    function role() { var t = token(); return t ? parseRole(t) : null; }

    function logout() { sessionStorage.removeItem(KEY); }

    // 需要登录的页面调用：未登录则跳转到登录页，登录后回到当前页
    function requireLogin(page) {
        if (!token()) {
            location.replace('admin-login.html?next=' + encodeURIComponent(page));
            return false;
        }
        return true;
    }

    // 带令牌的请求，401 时清除会话并回到登录页
    function api(path, opts) {
        opts = opts || {};
        var headers = { 'Content-Type': 'application/json' };
        var t = token();
        if (t) headers['Authorization'] = 'Bearer ' + t;
        return fetch(API_BASE + path, {
            method: opts.method || 'GET',
            headers: headers,
            body: opts.body ? JSON.stringify(opts.body) : undefined
        }).then(function (res) {
            return res.text().then(function (text) {
                var data = null;
                try { data = text ? JSON.parse(text) : null; } catch (e) { data = text; }
                if (res.status === 401 && t) {
                    logout();
                    throw new Error('登录已失效，请重新登录');
                }
                if (!res.ok) {
                    var detail = (data && data.detail) ? (Array.isArray(data.detail) ? data.detail.map(function (d) { return d.msg; }).join('；') : data.detail) : ('HTTP ' + res.status);
                    throw new Error(detail);
                }
                return data;
            });
        });
    }

    global.DeviceAuth = {
        API_BASE: API_BASE,
        token: token,
        role: role,
        logout: logout,
        requireLogin: requireLogin,
        api: api
    };
})(window);
