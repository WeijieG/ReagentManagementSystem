/* 设置页。原先是一个 300x350 的「更多功能」弹窗，现在拆成带分组的整页。 */
window.RMS = window.RMS || {};
window.RMS.screens = window.RMS.screens || {};

(function (RMS) {
  'use strict';

  var bridge = RMS.bridge;
  var store = RMS.store;

  RMS.screens['screen-settings'] = {
    components: {
      'ui-modal': RMS.components['ui-modal'],
      'ui-select': RMS.components['ui-select'],
    },
    template: [
      '<div class="page page-narrow">',

      /* 设置是独立页面，给一个明确的返回入口，不必再点侧栏 */
      '  <div class="page-toolbar">',
      '    <button class="btn btn-sm" title="返回概览" @click="goBack">',
      '      <svg class="btn-icon" viewBox="0 0 24 24" aria-hidden="true">',
      '        <path d="M19 12H5"></path>',
      '        <path d="M12 19l-7-7 7-7"></path>',
      '      </svg>',
      '      返回概览',
      '    </button>',
      '  </div>',

      /* 导入后必须重启才生效 —— 当前连接里读的还是旧库 */
      '  <div v-if="needRestart" class="card" style="margin-bottom:20px;border-color:var(--warning)">',
      '    <div class="card-body" style="display:flex;align-items:center">',
      '      <div style="flex:1">',
      '        <div style="font-weight:600;margin-bottom:4px">数据库已导入</div>',
      '        <div class="muted">需要重启程序，新数据才会生效。</div>',
      '      </div>',
      '      <button class="btn btn-primary" @click="restart">立即重启</button>',
      '    </div>',
      '  </div>',

      /* ---- 外观 ---- */
      '  <div class="card" style="margin-bottom:20px">',
      '    <div class="card-header"><div class="card-title">外观</div></div>',
      '    <div class="card-body">',
      '      <div class="setting-row">',
      '        <div class="setting-main">',
      '          <div class="setting-label">界面风格</div>',
      '          <div class="setting-desc">',
      '            明暗已并入风格，选择后立即生效',
      '          </div>',
      '        </div>',
      '        <ui-select class="setting-select" :model-value="uiStyle"',
      '                   :options="styles" @change="setStyle"></ui-select>',
      '      </div>',
      '      <div class="setting-row">',
      '        <div class="setting-main">',
      '          <div class="setting-label">动效等级</div>',
      '          <div class="setting-desc">{{ motionHint }}</div>',
      '        </div>',
      '        <ui-select class="setting-select" :model-value="motionLevel"',
      '                   :options="motionOptions" @change="setMotionLevel"></ui-select>',
      '      </div>',
      '      <div class="setting-row">',
      '        <div class="setting-main">',
      '          <div class="setting-label">界面缩放</div>',
      '          <div class="setting-desc">调整整体显示比例，适合不同屏幕尺寸和视力</div>',
      '        </div>',
      '        <ui-select class="setting-select" :model-value="scale"',
      '                   :options="scaleOptions" @change="setScale"></ui-select>',
      '      </div>',
      '    </div>',
      '  </div>',

      /* ---- 快捷键 ---- */
      '  <div class="card" style="margin-bottom:20px">',
      '    <div class="card-header"><div class="card-title">快捷键</div></div>',
      '    <div class="card-body">',
      '      <div class="setting-row">',
      '        <div class="setting-main">',
      '          <div class="setting-label">入库</div>',
      '          <div class="setting-desc">',
      '            聚焦后按下要使用的按键；支持字母、数字与 F1–F12',
      '          </div>',
      '        </div>',
      '        <input class="input shortcut-input" readonly',
      '               :value="capturing === \'inbound\' ? \'按下按键…\' : (shortcuts.inbound || \'未设置\')"',
      '               @focus="startCapture(\'inbound\')"',
      '               @blur="endCapture"',
      '               @keydown="onShortcutKey($event, \'inbound\')" />',
      '        <button class="btn btn-sm" style="margin-left:8px"',
      '                @click="clearShortcut(\'inbound\')">清除</button>',
      '      </div>',
      '      <div class="setting-row">',
      '        <div class="setting-main">',
      '          <div class="setting-label">出库</div>',
      '          <div class="setting-desc">',
      '            出入库界面打开时快捷键自动失效；按 Esc 可关闭界面',
      '          </div>',
      '        </div>',
      '        <input class="input shortcut-input" readonly',
      '               :value="capturing === \'outbound\' ? \'按下按键…\' : (shortcuts.outbound || \'未设置\')"',
      '               @focus="startCapture(\'outbound\')"',
      '               @blur="endCapture"',
      '               @keydown="onShortcutKey($event, \'outbound\')" />',
      '        <button class="btn btn-sm" style="margin-left:8px"',
      '                @click="clearShortcut(\'outbound\')">清除</button>',
      '      </div>',
      '    </div>',
      '  </div>',

      /* ---- 数据 ---- */
      '  <div class="card" style="margin-bottom:20px">',
      '    <div class="card-header"><div class="card-title">数据</div></div>',
      '    <div class="card-body">',
      '      <div class="setting-row">',
      '        <div class="setting-main">',
      '          <div class="setting-label">备份数据库</div>',
      '          <div class="setting-desc">导出一份完整的数据库副本到指定位置</div>',
      '        </div>',
      '        <button class="btn" :disabled="busy" @click="backup">立即备份</button>',
      '      </div>',
      '      <div class="setting-row">',
      '        <div class="setting-main">',
      '          <div class="setting-label">导入数据库</div>',
      '          <div class="setting-desc">',
      '            用备份文件替换当前数据。原库会自动备份到 Backups 目录，操作后需要重启。',
      '          </div>',
      '        </div>',
      '        <button class="btn" :disabled="busy" @click="importDb">选择文件</button>',
      '      </div>',
      '      <div class="setting-row">',
      '        <div class="setting-main">',
      '          <div class="setting-label">导出出入库记录</div>',
      '          <div class="setting-desc">按日期范围导出为 Excel，可在「出入库记录」页做更细的筛选</div>',
      '        </div>',
      '        <button class="btn" @click="$emit(\'goto-records\')">前往导出</button>',
      '      </div>',
      '      <div class="setting-row">',
      '        <div class="setting-main">',
      '          <div class="setting-label">数据库位置</div>',
      '          <div class="setting-desc mono" style="word-break:break-all">{{ dbPath }}</div>',
      '        </div>',
      '      </div>',
      '      <div class="setting-row">',
      '        <div class="setting-main">',
      '          <div class="setting-label">数据一致性</div>',
      '          <div class="setting-desc">',
      '            <span v-if="dbIssues.length" style="color:var(--danger)">',
      '              发现 {{ dbIssues.length }} 条记录不一致，相关记录的改名操作会失败；建议先备份数据库。',
      '            </span>',
      '            <span v-else-if="dbRepaired.length">',
      '              启动时已自动修复 {{ dbRepaired.length }} 个缺失的试剂名称，当前无异常。',
      '            </span>',
      '            <span v-else>正常，未发现记录不一致。</span>',
      '          </div>',
      '        </div>',
      '      </div>',
      '    </div>',
      '  </div>',

      /* ---- 关于 ---- */
      '  <div class="card">',
      '    <div class="card-header"><div class="card-title">关于</div></div>',
      '    <div class="card-body">',
      '      <div class="setting-row">',
      '        <div class="setting-main">',
      '          <div class="setting-label">试剂库存管理系统</div>',
      '          <div class="setting-desc">版本 {{ version || "未知" }}</div>',
      '        </div>',
      '        <button class="btn" @click="showAbout = true">开源声明</button>',
      '      </div>',
      '    </div>',
      '  </div>',

      '  <ui-modal v-if="showAbout" title="开源声明" size="lg" @close="showAbout = false">',
      '    <div class="legal-text">{{ aboutText }}</div>',
      '  </ui-modal>',

      '</div>',
    ].join(''),
    data: function () {
      return {
        styles: RMS.styles,
        motionOptions: [
          { value: 'auto', label: '自动（推荐）' },
          { value: 'high', label: '高级' },
          { value: 'medium', label: '中级' },
          { value: 'low', label: '低级' },
          { value: 'ultra', label: '极低' },
        ],
        scaleOptions: [
          { value: 0.8, label: '80%' },
          { value: 0.9, label: '90%' },
          { value: 1, label: '100%' },
          { value: 1.1, label: '110%' },
          { value: 1.25, label: '125%' },
          { value: 1.5, label: '150%' },
        ],
        busy: false,
        needRestart: false,
        showAbout: false,
        aboutText: '',
        capturing: '',   // 正在录入快捷键的行：inbound / outbound
      };
    },
    computed: {
      uiStyle: function () { return store.style; },
      motionLevel: function () { return store.motionLevel; },
      scale: function () { return store.scale; },
      effectiveMotionLabel: function () {
        return {
          high: '高级', medium: '中级', low: '低级', ultra: '极低',
        }[store.effectiveMotion] || store.effectiveMotion;
      },
      motionHint: function () {
        return '当前实际：' + this.effectiveMotionLabel
          + '。高级增加页面切换与悬停动效，中级保持原有观感，'
          + '低级/极低减少绘制开销；Win7 建议保持「自动」';
      },
      shortcuts: function () { return store.shortcuts; },
      version: function () { return store.version; },
      dbPath: function () { return store.dbPath; },
      dbIssues: function () { return store.dbIssues; },
      dbRepaired: function () { return store.dbRepaired; },
    },
    created: function () {
      var self = this;
      bridge.call('about.text').then(function (res) {
        self.aboutText = res.text;
      }).catch(function () { self.aboutText = '无法加载说明文本。'; });
    },
    mounted: function () {
      document.addEventListener('keydown', this.onEsc);
    },
    beforeUnmount: function () {
      document.removeEventListener('keydown', this.onEsc);
    },
    methods: {
      goBack: function () { RMS.router.go('dashboard'); },

      /* Esc 返回主界面。弹窗、下拉、快捷键录入优先处理，避免误退出。 */
      onEsc: function (e) {
        if (e.key !== 'Escape') { return; }
        if (this.capturing) { return; }
        if (document.querySelector('.modal-scrim')) { return; }
        if (document.querySelector('.drawer-scrim')) { return; }
        if (document.querySelector('.select-menu')) { return; }
        e.preventDefault();
        RMS.router.go('dashboard');
      },

      setStyle: function (style) { RMS.setStyle(style); },
      setMotionLevel: function (level) { RMS.setMotionLevel(level); },

      setScale: function (value) {
        var self = this;
        var previous = store.scale;
        var next = Number(value);
        store.scale = next;
        bridge.call('app.scale.set', { scale: next }).then(function (res) {
          store.scale = Number(res.scale) || next;
        }).catch(function (err) {
          store.scale = previous;
          RMS.toast('error', '设置界面缩放失败：' + err.message);
        });
      },

      /* ---------- 快捷键录入 ---------- */
      startCapture: function (which) { this.capturing = which; },
      endCapture: function () { this.capturing = ''; },
      onShortcutKey: function (e, which) {
        e.preventDefault();
        e.stopPropagation();

        if (e.key === 'Escape') {
          this.capturing = '';
          e.target.blur();
          return;
        }
        if (e.key === 'Backspace' || e.key === 'Delete') {
          this.capturing = '';
          e.target.blur();
          RMS.setShortcut(which, '');
          return;
        }

        var key = RMS.shortcutFromEvent(e);
        if (!key) {
          RMS.toast('warning', '该按键不可用，请使用字母、数字或 F1–F12');
          return;
        }
        var other = which === 'inbound' ? 'outbound' : 'inbound';
        if (store.shortcuts[other] === key) {
          RMS.toast('warning', '该按键已用于' + (other === 'inbound' ? '入库' : '出库'));
          return;
        }

        this.capturing = '';
        e.target.blur();
        RMS.setShortcut(which, key);
      },
      clearShortcut: function (which) { RMS.setShortcut(which, ''); },

      backup: function () {
        var self = this;
        this.busy = true;
        bridge.call('data.backup').then(function (res) {
          self.busy = false;
          if (res.cancelled) { return; }
          RMS.toast('success', '数据库已备份到：' + res.path);
        }).catch(function (err) {
          self.busy = false;
          RMS.toast('error', '备份失败：' + err.message);
        });
      },

      importDb: function () {
        var self = this;
        this.busy = true;
        bridge.call('data.import').then(function (res) {
          self.busy = false;
          if (res.cancelled) { return; }
          // 导入是覆盖数据库文件，当前连接里的还是旧数据，必须重启才生效
          self.needRestart = true;
          RMS.toast('success', '已导入。需要重启程序使新数据生效。');
        }).catch(function (err) {
          self.busy = false;
          RMS.toast('error', '导入失败：' + err.message);
        });
      },

      restart: function () {
        RMS.toast('info', '正在重启…');
        bridge.call('data.restart');
      },
    },
  };
}(window.RMS));
