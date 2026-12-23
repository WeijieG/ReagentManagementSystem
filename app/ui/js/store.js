/* 全局状态。
 *
 * 只有一个 reactive 对象，通过 provide/inject 下发，不引入状态库。
 * 跨窗口的耦合靠后端推送的 db.changed 事件解除 —— 旧实现里
 * 入库/出库对话框关闭后由父窗口回头调 refresh_widget()，新模型下改为
 * 后端主动通知、前端各自刷新当前页。
 */
window.RMS = window.RMS || {};

(function (RMS) {
  'use strict';

  var bridge = RMS.bridge;

  /* 界面风格清单。明暗色不再单独切换，而是并入风格：
   * 每一项同时决定皮肤（data-style）与明暗（data-theme）。
   * 新增风格只需要两步：
   *   1. 在 css 里补一套 [data-style="<id>"][data-theme="..."] 规则；
   *   2. 往下面加一行（value 用小写字母/数字/连字符）。
   * 设置页的下拉读这份清单，后端不需要跟着改。
   */
  var STYLES = [
    { value: 'bright', label: '明亮', style: 'bright', theme: 'light' },
    { value: 'night',  label: '暗夜', style: 'night',  theme: 'dark' },
    // 科技只有深色版
    { value: 'tech',   label: '科技', style: 'tech',   theme: 'dark' },
    { value: 'vivid',  label: '灵动', style: 'vivid',  theme: 'light' },
    { value: 'soft',   label: '柔光', style: 'soft',   theme: 'light' },
    { value: 'depth',  label: '浮影', style: 'depth',  theme: 'light' },
    { value: 'glass',  label: '琉璃', style: 'glass',  theme: 'dark' },
    { value: 'paper',  label: '纸墨', style: 'paper',  theme: 'light' },
  ];

  function findStyle(value) {
    for (var i = 0; i < STYLES.length; i++) {
      if (STYLES[i].value === value) { return STYLES[i]; }
    }
    return STYLES[0];
  }

  var store = Vue.reactive({
    // 应用信息
    ready: false,
    fatal: '',
    version: '',
    dbPath: '',

    // 界面风格：bright（明亮） / night（暗夜） / tech（科技）等
    style: 'bright',

    // 动效等级：auto | high | medium | low | ultra。
    // auto 时由系统版本/渲染模式和当前皮肤自动判断（见 resolveMotionLevel）。
    motionLevel: 'auto',
    effectiveMotion: 'medium',   // auto 解析后的实际档位，设置页展示用
    renderMode: 'hardware',
    win7: false,

    // 界面缩放（1.0 = 100%），由 QWebEngineView.setZoomFactor 应用
    scale: 1.0,

    // 出入库快捷键（单个字母/数字/F1–F12，空串表示未设置）
    shortcuts: { inbound: 'F2', outbound: 'F3' },

    // 免责声明
    disclaimerAccepted: true,

    // 开库一致性自检：修复过的孤立名称 / 修不了的违例
    dbRepaired: [],
    dbIssues: [],

    // 库存页
    inventory: {
      rows: [],
      total: 0,
      page: 1,
      pageSize: 50,
      pages: 1,
      loading: false,
      filters: { name: '', batch: '', expiry: 'all' },
      sort: { col: 'id', dir: 'asc' },
    },

    // 出入库记录页
    records: {
      rows: [],
      total: 0,
      page: 1,
      pageSize: 50,
      pages: 1,
      loading: false,
      filters: { type: 'all', name: '', batch: '', start: '', end: '' },
    },

    // 试剂名称页
    names: {
      rows: [],
      loading: false,
      filter: '',
    },

    // 概览页
    dashboard: {
      data: null,
      loading: false,
    },

    // 后端推送的失效信号：数据库有变动时自增，各页 watch 它重新取数
    dirty: 0,

    // 概览卡片跳转到列表页时携带的一次性筛选条件（用后由目标页清空）
    pending: { inventory: null, records: null },

    toasts: [],
    nextToastId: 1,
  });

  /* ---------------- 界面风格 ---------------- */

  function applyStyle(style) {
    // 未知风格（例如旧配置里的值）回落到白色默认，避免界面停在半套样式上
    var resolved = findStyle(style);
    store.style = resolved.value;
    document.documentElement.setAttribute('data-style', resolved.style);
    document.documentElement.setAttribute('data-theme', resolved.theme);
    // 换风格后 auto 档位的解析结果可能变化（见 resolveMotionLevel）
    applyMotion();
  }

  function setStyle(style) {
    applyStyle(style);
    // 落盘到 userData.ini。file:// 源下 localStorage 不可用，只能走后端。
    bridge.call('style.set', { style: store.style }).catch(function (err) {
      console.warn('[style] 保存界面风格偏好失败:', err.message);
    });
  }

  /* ---------------- 动效等级 ----------------
   * 五档：auto / high / medium / low / ultra，具体效果见 css/motion.css。
   *
   * auto 的判定依据：
   *   - 系统是 Win7（后端检测，最可靠的信号）
   *   - RenderMode=software
   *   - 逻辑核心 <= 2 或设备内存 <= 2GB（Chromium 83 提供这两个值）
   *
   * 判定为低配时：明亮、科技这两套本身很轻的皮肤保持中级，其余皮肤
   * （毛玻璃/滚动背景/大阴影）自动降到低级。需要连明亮/科技一起降级，
   * 或想获得更强动效，直接在设置页选具体档位即可。
   */
  function resolveMotionLevel() {
    if (store.motionLevel !== 'auto') { return store.motionLevel; }

    var cores = navigator.hardwareConcurrency || 4;
    var memory = navigator.deviceMemory || 4;
    var lowEnd = store.win7 || store.renderMode === 'software'
                 || cores <= 2 || memory <= 2;
    if (!lowEnd) { return 'medium'; }

    return (store.style === 'bright' || store.style === 'tech')
      ? 'medium' : 'low';
  }

  function applyMotion() {
    var level = resolveMotionLevel();
    store.effectiveMotion = level;
    document.documentElement.setAttribute('data-motion', level);
  }

  function setMotionLevel(level) {
    var previous = store.motionLevel;
    store.motionLevel = level || 'auto';
    applyMotion();
    bridge.call('motion.set', { level: store.motionLevel }).catch(function (err) {
      store.motionLevel = previous;
      applyMotion();
      toast('error', '保存动效等级失败：' + err.message);
    });
  }

  /* 兼容上一版的调用方（性能模式 on/off/auto） */
  function setPerformanceMode(mode) {
    var mapped = { on: 'low', off: 'medium', auto: 'auto' }[mode] || 'auto';
    setMotionLevel(mapped);
  }

  /* ---------------- 快捷键 ---------------- */

  /* 把按键事件转成存盘用的名称；只接受字母、数字、F1–F12，
     任何修饰键组合（含单独按下的 Shift/Esc/Enter）都返回空串。 */
  function shortcutFromEvent(e) {
    if (!e || e.ctrlKey || e.altKey || e.metaKey) { return ''; }
    var key = e.key || '';
    if (/^[a-zA-Z]$/.test(key)) { return key.toUpperCase(); }
    if (/^[0-9]$/.test(key)) { return key; }
    var f = key.match(/^F([1-9]|1[0-2])$/i);
    return f ? ('F' + f[1]) : '';
  }

  function setShortcut(which, key) {
    var previous = store.shortcuts[which];
    store.shortcuts[which] = key || '';
    bridge.call('shortcuts.set', {
      inbound: store.shortcuts.inbound,
      outbound: store.shortcuts.outbound,
    }).catch(function (err) {
      store.shortcuts[which] = previous;
      RMS.toast('error', '保存快捷键失败：' + err.message);
    });
  }

  /* ---------------- Toast ---------------- */

  function toast(kind, text, timeoutMs) {
    var id = store.nextToastId++;
    store.toasts.push({ id: id, kind: kind, text: text });
    var ttl = timeoutMs === undefined ? (kind === 'error' ? 6000 : 3000) : timeoutMs;
    if (ttl > 0) {
      setTimeout(function () { dismissToast(id); }, ttl);
    }
    return id;
  }

  function dismissToast(id) {
    for (var i = 0; i < store.toasts.length; i++) {
      if (store.toasts[i].id === id) {
        store.toasts.splice(i, 1);
        return;
      }
    }
  }

  /* ---------------- 初始化 ---------------- */

  function bootstrap() {
    return bridge.call('app.bootstrap').then(function (info) {
      store.version = info.version || '';
      store.dbPath = info.dbPath || '';
      store.disclaimerAccepted = !!info.disclaimerAccepted;
      if (info.shortcuts) {
        store.shortcuts.inbound = info.shortcuts.inbound || '';
        store.shortcuts.outbound = info.shortcuts.outbound || '';
      }
      store.dbRepaired = info.dbRepaired || [];
      store.dbIssues = info.dbIssues || [];
      store.renderMode = info.renderMode || 'hardware';
      store.win7 = !!info.win7;
      // motionLevel 是当前后端的字段；performanceMode 用于兼容旧后端，
      // 新后端始终会同时给出 motionLevel。
      store.motionLevel = info.motionLevel
        || { on: 'low', off: 'medium' }[info.performanceMode]
        || 'auto';
      store.scale = Number(info.scale) || 1.0;
      applyMotion();
      applyStyle(info.style || 'light');
      store.ready = true;

      // 老库自检结果要让用户看见，而不是等他写数据时才撞上报错
      if (store.dbIssues.length) {
        toast('error',
          '数据库存在 ' + store.dbIssues.length + ' 条无法自动修复的记录不一致，' +
          '相关记录的出入库操作可能失败。建议先备份数据库。', 15000);
      } else if (store.dbRepaired.length) {
        toast('info',
          '已自动修复 ' + store.dbRepaired.length + ' 个缺失的试剂名称。', 6000);
      }

      return info;
    });
  }

  // 后端推送的事件统一在这里落到状态上
  bridge.on('db.changed', function () {
    store.dirty++;
  });

  bridge.on('toast', function (data) {
    if (data && data.text) { toast(data.kind || 'info', data.text); }
  });

  bridge.on('style.changed', function (data) {
    if (data && data.style) { applyStyle(data.style); }
  });

  RMS.store = store;
  RMS.styles = STYLES;
  RMS.bootstrap = bootstrap;
  RMS.setStyle = setStyle;
  RMS.setMotionLevel = setMotionLevel;
  RMS.setPerformanceMode = setPerformanceMode;   // 兼容旧调用
  RMS.setShortcut = setShortcut;
  RMS.shortcutFromEvent = shortcutFromEvent;
  RMS.toast = toast;
  RMS.dismissToast = dismissToast;
}(window.RMS));
