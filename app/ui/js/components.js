/* 可复用组件。注册到 RMS.components，由 app.js 统一接进 Vue 应用。 */
window.RMS = window.RMS || {};
window.RMS.components = window.RMS.components || {};

(function (RMS) {
  'use strict';

  var components = RMS.components;

  /* ============================================================
     效期徽章 —— 阈值与后端 _expiry_state 一致
     ============================================================ */
  components['ui-expiry-badge'] = {
    props: {
      state: String,      // expired | warn30 | warn90 | ok
      daysLeft: Number,
    },
    template: '<span class="badge" :class="cls">{{ label }}</span>',
    computed: {
      cls: function () {
        return {
          expired: 'badge-expired',
          warn30: 'badge-warn30',
          warn90: 'badge-warn90',
          ok: 'badge-ok',
        }[this.state] || 'badge-neutral';
      },
      label: function () {
        if (this.state === 'expired') {
          return '已过期 ' + Math.abs(this.daysLeft || 0) + ' 天';
        }
        if (this.daysLeft === null || this.daysLeft === undefined) { return '—'; }
        return '剩 ' + this.daysLeft + ' 天';
      },
    },
  };

  /* ============================================================
     系统时钟
     ------------------------------------------------------------
     程序完全离线，业务时间一律取本机时间。顶栏常驻一个时钟，
     方便第一时间发现电脑日期/时间不对，避免出入库记录错日期。
     年份明显不合理时标黄提醒。
     ============================================================ */
  var WEEKDAYS = ['周日', '周一', '周二', '周三', '周四', '周五', '周六'];

  components['ui-clock'] = {
    template: [
      '<div class="topbar-clock" :class="{ \'is-suspect\': suspect }" :title="title">',
      '  <span class="topbar-clock-date">{{ dateText }}</span>',
      '  <span class="topbar-clock-week">{{ weekText }}</span>',
      '  <span class="topbar-clock-time">{{ timeText }}</span>',
      '</div>',
    ].join(''),
    data: function () {
      return { now: new Date(), timer: null };
    },
    computed: {
      valid: function () { return !isNaN(this.now.getTime()); },
      dateText: function () {
        if (!this.valid) { return '------ -- --'; }
        return [
          this.now.getFullYear(),
          pad2(this.now.getMonth() + 1),
          pad2(this.now.getDate()),
        ].join('-');
      },
      weekText: function () {
        return this.valid ? WEEKDAYS[this.now.getDay()] : '--';
      },
      timeText: function () {
        if (!this.valid) { return '--:--:--'; }
        return [
          pad2(this.now.getHours()),
          pad2(this.now.getMinutes()),
          pad2(this.now.getSeconds()),
        ].join(':');
      },
      suspect: function () {
        if (!this.valid) { return true; }
        // 明显不合理的年份（刚装机没设时间、CMOS 电池没电等）
        var year = this.now.getFullYear();
        return year < 2000 || year > 2100;
      },
      title: function () {
        if (this.suspect) {
          return '系统时间可能异常，请检查电脑的日期与时间设置';
        }
        return '当前系统时间';
      },
    },
    methods: {
      refresh: function () { this.now = new Date(); },
    },
    mounted: function () {
      var self = this;
      // 每秒刷新：时间被调整或秒针停住都能马上看出来
      this.timer = setInterval(function () { self.now = new Date(); }, 1000);
      // 窗口最小化时浏览器可能节流定时器，恢复可见/聚焦时立刻刷新
      document.addEventListener('visibilitychange', this.refresh);
      window.addEventListener('focus', this.refresh);
      this.refresh();
    },
    beforeUnmount: function () {
      if (this.timer) { clearInterval(this.timer); }
      document.removeEventListener('visibilitychange', this.refresh);
      window.removeEventListener('focus', this.refresh);
    },
  };

  function pad2(n) {
    return n < 10 ? '0' + n : String(n);
  }

  /* ============================================================
     空状态
     ============================================================ */
  components['ui-empty'] = {
    props: {
      title: { type: String, default: '暂无数据' },
      hint: { type: String, default: '' },
    },
    template: [
      '<div class="empty">',
      '  <div class="empty-title">{{ title }}</div>',
      '  <div v-if="hint" class="empty-hint">{{ hint }}</div>',
      '</div>',
    ].join(''),
  };

  /* ============================================================
     批号选择框
     ------------------------------------------------------------
     输入框 + 下拉候选。候选按当前试剂名称从后端拉取，便于没有 GS1
     条码时直接选批号；同时保留自由输入，入库遇到新批号不必先进名称表。
     `withStock` 打开时在候选右侧显示当前库存（出库用）。
     ============================================================ */
  components['ui-batch-picker'] = {
    props: {
      modelValue: { type: String, default: '' },
      name: { type: String, default: '' },
      withStock: Boolean,
      placeholder: { type: String, default: '输入或下拉选择批号' },
    },
    emits: ['update:modelValue', 'change'],
    template: [
      '<div class="combo" ref="root">',
      '  <div class="combo-field">',
      '    <input class="input combo-input" ref="input" :value="modelValue"',
      '           :placeholder="placeholder" autocomplete="off"',
      '           @input="onInput" @focus="onFocus"',
      '           @keydown.down.prevent="move(1)" @keydown.up.prevent="move(-1)"',
      '           @keydown.enter.prevent="onEnter" @keydown.esc="open = false"',
      '           @keydown.tab="open = false" />',
      '    <button type="button" class="combo-toggle" tabindex="-1"',
      '            @mousedown.prevent @click="toggle">&#9662;</button>',
      '  </div>',
      '  <div v-if="open" class="combo-menu">',
      '    <div v-for="(item, i) in filtered" :key="item.batch" class="combo-item"',
      '         :class="{ \'is-active\': i === active }"',
      '         @mousedown.prevent="pick(item)">',
      '      <span class="mono combo-batch">{{ item.batch }}</span>',
      '      <span v-if="withStock" class="combo-stock">库存 {{ item.quantity }}</span>',
      '    </div>',
      '    <div v-if="filtered.length === 0" class="combo-empty">{{ emptyHint }}</div>',
      '  </div>',
      '</div>',
    ].join(''),
    data: function () {
      return {
        items: [],
        open: false,
        active: -1,
        loading: false,
        typed: false,     // 只有用户手动输入时才按输入内容过滤
        loadedName: '',   // 已拉取过批号的名称，避免重复请求
        timer: null,
        seq: 0,
      };
    },
    computed: {
      filtered: function () {
        var q = this.typed ? (this.modelValue || '').trim().toLowerCase() : '';
        if (!q) { return this.items; }
        return this.items.filter(function (item) {
          return item.batch.toLowerCase().indexOf(q) >= 0;
        });
      },
      emptyHint: function () {
        if (!this.name) { return '请先选择试剂名称'; }
        if (this.loading) { return '加载中…'; }
        return '该名称下暂无批号，可直接输入新批号';
      },
    },
    watch: {
      name: function () {
        this.items = [];
        this.loadedName = '';
        this.typed = false;
        this.scheduleLoad();
      },
    },
    mounted: function () {
      document.addEventListener('mousedown', this.onDocDown);
      this.scheduleLoad();
    },
    beforeUnmount: function () {
      document.removeEventListener('mousedown', this.onDocDown);
      if (this.timer) { clearTimeout(this.timer); }
    },
    methods: {
      onDocDown: function (e) {
        if (this.$refs.root && !this.$refs.root.contains(e.target)) {
          this.open = false;
        }
      },
      scheduleLoad: function () {
        var self = this;
        if (this.timer) { clearTimeout(this.timer); }
        // 名称逐字输入时防抖，避免每敲一个字符就过一次桥
        this.timer = setTimeout(function () { self.load(); }, 180);
      },
      load: function () {
        var self = this;
        var name = (this.name || '').trim();
        if (!name) {
          this.items = [];
          this.loading = false;
          return;
        }

        var seq = ++this.seq;
        this.loading = true;
        RMS.bridge.call('batches.list', { name: name, withStock: !!(this.withStock) })
          .then(function (data) {
            if (seq !== self.seq) { return; }
            self.items = (data.items || []).map(function (item) {
              return typeof item === 'string'
                ? { batch: item, quantity: null }
                : item;
            });
            self.loadedName = name;
            self.active = -1;
          })
          .catch(function () {
            if (seq === self.seq) { self.items = []; }
          })
          .then(function () {
            if (seq === self.seq) { self.loading = false; }
          });
      },
      ensureLoaded: function () {
        var name = (this.name || '').trim();
        if (name && this.loadedName !== name && !this.loading) { this.load(); }
      },
      emitValue: function (value) {
        this.$emit('update:modelValue', value);
        this.$emit('change', value);
      },
      onInput: function (e) {
        this.typed = true;
        this.open = true;
        this.active = -1;
        this.emitValue(e.target.value);
      },
      onFocus: function () {
        this.open = true;
        this.typed = false;
        this.ensureLoaded();
      },
      toggle: function () {
        this.open = !this.open;
        if (this.open) {
          this.typed = false;
          this.active = -1;
          this.ensureLoaded();
        }
      },
      move: function (delta) {
        this.open = true;
        this.typed = false;
        var count = this.filtered.length;
        if (!count) { this.active = -1; return; }
        var next = this.active + delta;
        if (next < 0) { next = count - 1; }
        if (next >= count) { next = 0; }
        this.active = next;
      },
      onEnter: function () {
        if (this.open && this.active >= 0 && this.filtered[this.active]) {
          this.pick(this.filtered[this.active]);
          return;
        }
        this.open = false;
      },
      pick: function (item) {
        this.open = false;
        this.active = -1;
        this.typed = false;
        this.emitValue(item.batch);
      },
    },
  };

  /* ============================================================
     备注单元格
     ------------------------------------------------------------
     表格里只显示前 5 个字 + 省略号；点击后在单元格附近浮出完整
     备注。透明遮罩铺满全屏，点击空白处关闭，同时挡住底层点击。
     ============================================================ */
  components['ui-remark'] = {
    props: {
      text: { type: String, default: '' },
    },
    template: [
      '<span class="remark-cell" :class="{ \'is-empty\': !hasText }"',
      '      :title="hasText ? \'点击查看完整备注\' : \'\'" @click.stop="onClick">',
      '  {{ preview }}</span>',
      '<teleport to="body">',
      '  <div v-if="open" class="remark-pop-layer" @mousedown.self="close">',
      '    <div class="remark-pop" :style="popStyle">',
      '      <div class="remark-pop-header">',
      '        <span>备注</span>',
      '        <button type="button" class="icon-btn remark-pop-close" @click="close">',
      '          &times;</button>',
      '      </div>',
      '      <div class="remark-pop-body">{{ text }}</div>',
      '    </div>',
      '  </div>',
      '</teleport>',
    ].join(''),
    data: function () {
      return { open: false, popStyle: {} };
    },
    computed: {
      hasText: function () {
        return !!(this.text && this.text.trim());
      },
      preview: function () {
        var text = (this.text || '').trim();
        if (!text) { return '—'; }
        return text.length > 5 ? text.slice(0, 5) + '…' : text;
      },
    },
    methods: {
      onClick: function (e) {
        if (!this.hasText) { return; }
        this.popStyle = this.calcStyle(e.currentTarget);
        this.open = true;
        document.addEventListener('keydown', this.onKeydown);
      },
      calcStyle: function (el) {
        var rect = el.getBoundingClientRect();
        var vw = window.innerWidth || document.documentElement.clientWidth;
        var vh = window.innerHeight || document.documentElement.clientHeight;
        var width = Math.min(360, vw - 16);
        var left = Math.min(Math.max(8, rect.left), vw - width - 8);
        var maxHeight = 300;
        var top = rect.bottom + 6;
        if (top + maxHeight + 8 > vh) {
          top = Math.max(8, rect.top - maxHeight - 6);
        }
        return {
          left: left + 'px',
          top: top + 'px',
          width: width + 'px',
        };
      },
      close: function () {
        this.open = false;
        document.removeEventListener('keydown', this.onKeydown);
      },
      onKeydown: function (e) {
        if (e.key !== 'Escape') { return; }
        e.stopPropagation();
        this.close();
      },
    },
    beforeUnmount: function () {
      document.removeEventListener('keydown', this.onKeydown);
    },
  };

  /* ============================================================
     下拉选择
     ------------------------------------------------------------
     替代原生 <select>：原生弹层由浏览器/系统绘制，不同主题下
     配色不可控（深色主题曾出现浅底浅字）。这里复用批号选择器的
     下拉面板样式，保证所有下拉的观感一致。
     ============================================================ */
  components['ui-select'] = {
    props: {
      modelValue: { type: [String, Number], default: '' },
      options: { type: Array, default: function () { return []; } },
      placeholder: { type: String, default: '请选择' },
      dropup: Boolean,     // 靠近页面底部时向上展开
    },
    emits: ['update:modelValue', 'change'],
    template: [
      '<div class="select-combo" ref="root">',
      '  <button type="button" class="input select select-trigger"',
      '          :class="{ \'is-open\': open }"',
      '          :aria-expanded="open ? \'true\' : \'false\'" aria-haspopup="listbox"',
      '          @click="toggle"',
      '          @keydown.down.prevent="move(1)" @keydown.up.prevent="move(-1)"',
      '          @keydown.enter.prevent="onEnter" @keydown.space.prevent="onEnter"',
      '          @keydown.esc="close" @keydown.tab="close">',
      '    <span class="select-value">{{ currentLabel }}</span>',
      '    <span class="select-caret">&#9662;</span>',
      '  </button>',
      '  <div v-if="open" class="combo-menu select-menu" :class="{ \'is-dropup\': dropup }">',
      '    <div v-for="(opt, i) in options" :key="opt.value"',
      '         class="combo-item select-item"',
      '         :class="{ \'is-active\': i === active, \'is-selected\': isSelected(opt) }"',
      '         @mousedown.prevent="pick(opt)">',
      '      <span class="select-item-label">{{ opt.label }}</span>',
      '      <span v-if="isSelected(opt)" class="select-check">&#10003;</span>',
      '    </div>',
      '    <div v-if="!options.length" class="combo-empty">无可选项</div>',
      '  </div>',
      '</div>',
    ].join(''),
    data: function () {
      return { open: false, active: -1 };
    },
    computed: {
      currentLabel: function () {
        var value = String(this.modelValue);
        for (var i = 0; i < this.options.length; i++) {
          if (String(this.options[i].value) === value) {
            return this.options[i].label;
          }
        }
        return this.placeholder;
      },
    },
    mounted: function () {
      document.addEventListener('mousedown', this.onDocDown);
    },
    beforeUnmount: function () {
      document.removeEventListener('mousedown', this.onDocDown);
      this.raiseCard(false);
    },
    methods: {
      onDocDown: function (e) {
        if (this.$refs.root && !this.$refs.root.contains(e.target)) {
          this.close();
        }
      },
      /* 卡片皮肤带 backdrop-filter 时会形成独立层叠上下文，
         必须把整张卡片抬高，否则下拉会被后面的卡片盖住 */
      raiseCard: function (raised) {
        if (this._card) {
          this._card.classList.toggle('has-open-select', raised);
        }
        if (!raised) { return; }
        var el = this.$el;
        while (el && el !== document.body) {
          if (el.classList && el.classList.contains('card')) {
            this._card = el;
            el.classList.add('has-open-select');
            return;
          }
          el = el.parentNode;
        }
      },
      close: function () {
        this.open = false;
        this.raiseCard(false);
      },
      isSelected: function (opt) {
        return String(opt.value) === String(this.modelValue);
      },
      selectedIndex: function () {
        for (var i = 0; i < this.options.length; i++) {
          if (this.isSelected(this.options[i])) { return i; }
        }
        return -1;
      },
      toggle: function () {
        this.open = !this.open;
        if (this.open) {
          this.active = this.selectedIndex();
          this.raiseCard(true);
        } else {
          this.raiseCard(false);
        }
      },
      move: function (delta) {
        if (!this.open) {
          this.open = true;
          this.active = this.selectedIndex();
          this.raiseCard(true);
          return;
        }
        var count = this.options.length;
        if (!count) { return; }
        var next = this.active + delta;
        if (next < 0) { next = count - 1; }
        if (next >= count) { next = 0; }
        this.active = next;
      },
      onEnter: function () {
        if (this.open && this.active >= 0 && this.options[this.active]) {
          this.pick(this.options[this.active]);
          return;
        }
        this.open = !this.open;
        if (this.open) {
          this.active = this.selectedIndex();
          this.raiseCard(true);
        } else {
          this.raiseCard(false);
        }
      },
      pick: function (opt) {
        this.close();
        this.active = -1;
        this.$emit('update:modelValue', opt.value);
        this.$emit('change', opt.value);
      },
    },
  };

  /* ============================================================
     分页条
     ============================================================ */
  components['ui-pager'] = {
    components: { 'ui-select': components['ui-select'] },
    props: {
      page: { type: Number, default: 1 },
      pages: { type: Number, default: 1 },
      total: { type: Number, default: 0 },
      pageSize: { type: Number, default: 50 },
      pageSizes: { type: Array, default: function () { return [20, 50, 100, 200]; } },
      loading: Boolean,
    },
    emits: ['change', 'size-change'],
    template: [
      '<div class="pager">',
      '  <span>每页</span>',
      '  <ui-select class="pager-size" :model-value="pageSize"',
      '             :options="sizeOptions" dropup @change="onSize"></ui-select>',
      '  <span class="pager-info">共 {{ total }} 条，第 {{ page }} / {{ pages }} 页</span>',
      '  <span class="spacer"></span>',
      '  <span v-if="loading" class="muted" style="margin-right:12px">',
      '    <span class="spinner"></span> 加载中',
      '  </span>',
      '  <button class="btn btn-sm" :disabled="page <= 1" @click="go(1)">首页</button>',
      '  <button class="btn btn-sm" style="margin-left:6px" :disabled="page <= 1" @click="go(page - 1)">上一页</button>',
      '  <button class="btn btn-sm" style="margin-left:6px" :disabled="page >= pages" @click="go(page + 1)">下一页</button>',
      '  <button class="btn btn-sm" style="margin-left:6px" :disabled="page >= pages" @click="go(pages)">末页</button>',
      '</div>',
    ].join(''),
    computed: {
      sizeOptions: function () {
        return this.pageSizes.map(function (size) {
          return { value: size, label: String(size) };
        });
      },
    },
    methods: {
      go: function (p) {
        var target = Math.min(Math.max(1, p), this.pages);
        if (target !== this.page) { this.$emit('change', target); }
      },
      onSize: function (value) {
        this.$emit('size-change', parseInt(value, 10));
      },
    },
  };

  /* ============================================================
     弹窗
     ============================================================ */
  components['ui-modal'] = {
    props: {
      title: String,
      size: { type: String, default: '' },       // '' | 'lg' | 'xl'
      dismissible: { type: Boolean, default: true },
    },
    template: [
      '<div class="modal-scrim" @mousedown.self="onScrim">',
      '  <div class="modal" :class="sizeClass">',
      '    <div class="modal-header">',
      '      <div class="modal-title">{{ title }}</div>',
      '      <button v-if="dismissible" class="icon-btn modal-close" @click="close">&times;</button>',
      '    </div>',
      '    <div class="modal-body"><slot></slot></div>',
      '    <div class="modal-footer" v-if="$slots.footer"><slot name="footer"></slot></div>',
      '  </div>',
      '</div>',
    ].join(''),
    computed: {
      sizeClass: function () {
        return this.size ? ('modal-' + this.size) : '';
      },
    },
    methods: {
      close: function () { this.$emit('close'); },
      onScrim: function () {
        if (this.dismissible) { this.$emit('close'); }
      },
      onKeydown: function (e) {
        if (e.key !== 'Escape' || !this.dismissible) { return; }
        // 弹窗优先：阻止 Esc 继续冒泡到页面级的“返回主界面”等处理
        e.preventDefault();
        e.stopPropagation();
        this.close();
      },
    },
    mounted: function () {
      document.addEventListener('keydown', this.onKeydown);
      // 打开弹窗时把焦点收进来，避免扫码枪仍打在背景输入框上
      var el = this.$el.querySelector('input, button');
      if (el) { el.focus(); }
    },
    beforeUnmount: function () {
      document.removeEventListener('keydown', this.onKeydown);
    },
  };
}(window.RMS));
