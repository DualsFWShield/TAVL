import { DFWSEngine } from './dfws-core/js/dfws-engine.js';
import { DFWSShell } from './dfws-core/js/dfws-shell.js';

DFWSEngine.init({
    appId: 'tavl',
    defaultStyle: 'liquid-glass',
    defaultPreset: 'iris-void',
    crossAppSync: false
});

DFWSShell.init({
    appId: 'tavl',
    apps: [{ id: 'tavl', name: 'TAVL Tool' }]
});

DFWSEngine.registerGlassTargets([
    { selector: '.mode-switcher', kind: 'topbar', depth: 11, strength: 58, chromaticAberration: 3, blur: 2.5, saturate: 1.8, brightness: 1.06 },
    { selector: '.sidebar', kind: 'card', depth: 10, strength: 52, chromaticAberration: 2, blur: 3, saturate: 1.6, brightness: 1.04 },
    { selector: '.form-container', kind: 'card', depth: 10, strength: 50, chromaticAberration: 2, blur: 3, saturate: 1.6, brightness: 1.04 },
    { selector: '.dashboard-panel', kind: 'card', depth: 10, strength: 50, chromaticAberration: 2, blur: 3, saturate: 1.6, brightness: 1.04 },
    { selector: '.modal-dialog', kind: 'modal', depth: 14, strength: 64, chromaticAberration: 3, blur: 3.5, saturate: 1.8, brightness: 1.05 }
]);

const modeSwitcher = document.getElementById('mode-switcher');
if (modeSwitcher) {
    DFWSShell.attachSlidingPill(modeSwitcher, {
        itemSelector: '.mode-tab',
        activeClass: 'active',
        pillClass: 'dfws-sliding-pill'
    });
}

window.dfwsSyncPills = () => {
    DFWSShell.syncAllSlidingPills(true);
};

export function openDFWSAppearanceModal() {
    const host = document.createElement('div');

    DFWSShell.openModal({
        title: 'Apparence & Thème DFWS',
        size: 'lg',
        content: host,
        footer: '<button type="button" class="dfws-btn dfws-btn--primary" data-dfws-modal-close>Fermer</button>'
    });

    // Render after openModal() so host.isConnected is true and syncUI() initializes all selects/presets
    DFWSEngine.renderSettingsPanel(host);

    // Ensure cross-app sync UI is completely absent
    const syncRow = host.querySelector('[data-dfws-control="crossAppSync"]')?.closest('.dfws-settings-row');
    if (syncRow) syncRow.remove();
}

const themeBtn = document.getElementById('theme-toggle');
if (themeBtn) {
    themeBtn.addEventListener('click', (e) => {
        e.preventDefault();
        openDFWSAppearanceModal();
    });
}
