/**
 * SumCheck - 應用程式入口
 * 管理主題、分頁切換、共用模式說明視窗與工作區實例
 */

const SumCheck = {
  workspaces: {},
  activeTab: 'file-page',
  _modeHelpTarget: null,

  init() {
    this._initTheme();

    const toastContainer = document.getElementById('toastContainer');
    const fileRoot = document.getElementById('file-page');
    const pasteRoot = document.getElementById('paste-page');

    if (fileRoot) {
      this.workspaces['file-page'] = new Workspace({
        root: fileRoot,
        type: 'file',
        toastContainer,
        onOpenModeHelp: (ws) => this.openModeHelp(ws),
      });
    }

    if (pasteRoot) {
      this.workspaces['paste-page'] = new Workspace({
        root: pasteRoot,
        type: 'paste',
        toastContainer,
        onOpenModeHelp: (ws) => this.openModeHelp(ws),
      });
    }

    this._bindTabs();
    this._bindModeHelpModal();
    this._bindShortcuts();
  },

  getActiveWorkspace() {
    return this.workspaces[this.activeTab] || null;
  },

  _initTheme() {
    const saved = localStorage.getItem('theme') || 'light';
    document.documentElement.setAttribute('data-theme', saved);

    const toggle = document.getElementById('themeToggle');
    if (toggle) {
      toggle.setAttribute('aria-pressed', String(saved === 'dark'));
      toggle.addEventListener('click', () => {
        const current = document.documentElement.getAttribute('data-theme');
        const next = current === 'dark' ? 'light' : 'dark';
        document.documentElement.setAttribute('data-theme', next);
        localStorage.setItem('theme', next);
        toggle.setAttribute('aria-pressed', String(next === 'dark'));
      });
    }
  },

  _bindTabs() {
    const tabBtns = document.querySelectorAll('.tab-btn');
    const tabPages = document.querySelectorAll('.tab-page');

    tabBtns.forEach((btn) => {
      btn.addEventListener('click', () => {
        const targetId = btn.dataset.tab;
        if (!targetId) return;

        this.activeTab = targetId;
        tabBtns.forEach((b) => {
          const isActive = b === btn;
          b.classList.toggle('active', isActive);
          b.setAttribute('aria-selected', String(isActive));
        });

        tabPages.forEach((page) => {
          page.classList.toggle('hidden', page.id !== targetId);
        });

        const ws = this.workspaces[targetId];
        ws?.syncConfigFromStorage();

        if (targetId === 'paste-page' && ws && !ws.isLoaded) {
          ws.el.pasteInput?.focus();
        }
      });
    });
  },

  _bindModeHelpModal() {
    const backdrop = document.getElementById('modeHelpBackdrop');
    const panel = document.getElementById('modeHelpPanel');
    const closeBtn = document.getElementById('btnCloseModeHelp');

    closeBtn?.addEventListener('click', () => this.closeModeHelp());
    backdrop?.addEventListener('click', (e) => {
      if (e.target === backdrop) this.closeModeHelp();
    });

    panel?.querySelectorAll('.mode-card').forEach((card) => {
      card.addEventListener('click', () => {
        const mode = card.dataset.mode;
        const target = this._modeHelpTarget || this.getActiveWorkspace();
        if (mode && target) {
          target.setMode(mode, { syncSelect: true });
          this.closeModeHelp();
          const title = card.querySelector('.mode-card-title')?.textContent || mode;
          target.showToast('success', `已切換至：${title}`);
        }
      });
    });
  },

  openModeHelp(workspace) {
    this._modeHelpTarget = workspace;
    const backdrop = document.getElementById('modeHelpBackdrop');
    const panel = document.getElementById('modeHelpPanel');
    if (!backdrop || !panel) return;

    panel.querySelectorAll('.mode-card').forEach((card) => {
      card.classList.toggle('selected', card.dataset.mode === workspace.currentMode);
    });
    backdrop.classList.remove('hidden');
  },

  closeModeHelp() {
    document.getElementById('modeHelpBackdrop')?.classList.add('hidden');
    this._modeHelpTarget = null;
  },

  _bindShortcuts() {
    document.addEventListener('keydown', (e) => {
      if (e.key === 'Escape') {
        const backdrop = document.getElementById('modeHelpBackdrop');
        if (backdrop && !backdrop.classList.contains('hidden')) {
          this.closeModeHelp();
        }
        return;
      }

      if ((e.metaKey || e.ctrlKey) && e.key === 'Enter') {
        const ws = this.getActiveWorkspace();
        if (ws && ws.isLoaded) {
          e.preventDefault();
          ws.runValidation();
        }
      }
    });
  },
};

document.addEventListener('DOMContentLoaded', () => {
  SumCheck.init();
});

if (typeof window !== 'undefined') {
  window.SumCheck = SumCheck;
}
