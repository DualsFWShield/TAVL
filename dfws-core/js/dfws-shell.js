/**
 * dfws-shell.js — DFWS-Core Universal Application Shell & Navigation Pill
 * Standalone ES Module (zero external dependencies).
 * Provides TopBar, Detached BottomBar with sliding/drag-to-scrub nav pill,
 * DFW Ecosystem App Switcher, Modals, and Toasts.
 */

const DRAG_THRESHOLD_PX = 6;
const LONG_PRESS_MS = 450;

const FALLBACK_APPS_REGISTRY = [
  {
    id: 'dfwstore',
    name: 'DFWApps Store',
    tagline: 'Install, update & launch Android APKs and Web PWAs across the DFWApps suite',
    url: 'https://ui.dualsfwshield.be/store/',
    repo: 'DualsFWShield/DFWS',
    category: 'system',
    flagship: false,
    icon: '🛍️',
    iconUrl: 'https://ui.dualsfwshield.be/DFWS-Core/icons/dfwstore.svg',
    monochromeIconUrl: 'https://ui.dualsfwshield.be/DFWS-Core/icons/monochrome/dfwstore.svg',
    accent: '#10B981',
    defaultStyle: 'liquid-glass',
    integration: 'dfws-core',
    platforms: ['web', 'android'],
    packageId: 'be.dualsfwshield.dfwstore',
    androidScheme: 'dfws-dfwstore',
    hasAndroidRelease: true,
    showInLauncher: true,
    showInStore: true,
    status: 'live'
  },
  {
    id: 'dualsfwshield-hub',
    name: 'DualsFWShield Hub',
    tagline: 'Interactive portfolio hub, accessible desktop launcher & DFWApps downloads center',
    url: 'https://dualsfwshield.be',
    repo: 'DualsFWShield/DFWSite',
    category: 'hub',
    flagship: false,
    icon: '🛡️',
    iconUrl: 'https://ui.dualsfwshield.be/DFWS-Core/icons/dualsfwshield-hub.svg',
    accent: '#CCFF00',
    defaultStyle: 'neon',
    integration: 'independent',
    platforms: ['web'],
    packageId: null,
    androidScheme: null,
    hasAndroidRelease: false,
    showInLauncher: true,
    showInStore: true,
    status: 'live'
  },
  {
    id: 'beerdex',
    name: 'Beerdex',
    tagline: 'Zythology companion, barcode scanner, achievements & BAC tracker',
    url: 'https://beerdex.be',
    repo: 'DualsFWShield/rustdex',
    category: 'lifestyle',
    flagship: true,
    icon: '🍺',
    iconUrl: 'https://ui.dualsfwshield.be/DFWS-Core/icons/beerdex.png',
    accent: '#FFC000',
    defaultStyle: 'liquid-glass',
    integration: 'independent',
    platforms: ['web', 'android'],
    packageId: 'be.beerdex.app.online',
    packageIds: ['be.beerdex.app.online', 'be.beerdex.app.offline', 'co.median.android.yeenpjz'],
    androidScheme: null,
    hasAndroidRelease: true,
    showInLauncher: true,
    showInStore: true,
    status: 'live'
  },
  {
    id: 'adexploit',
    name: 'ADExploit',
    tagline: 'Hourly auditorium schedule grid & mobile field checklist',
    url: 'https://adexploit.dualsfwshield.be',
    repo: 'DualsFWShield/ADExploit',
    category: 'productivity',
    flagship: true,
    icon: '📅',
    iconUrl: 'https://ui.dualsfwshield.be/DFWS-Core/icons/adexploit.svg',
    accent: '#38BDF8',
    defaultStyle: 'standard',
    integration: 'independent',
    platforms: ['web'],
    packageId: null,
    androidScheme: null,
    hasAndroidRelease: false,
    showInLauncher: false,
    showInStore: false,
    status: 'live'
  },
  {
    id: 'dfwmeteo',
    name: 'DFWMeteo',
    tagline: 'Twelve numerical weather models resolved into one forecast',
    url: 'https://dfwmeteo.dualsfwshield.be',
    repo: 'DualsFWShield/DFWMeteo',
    category: 'utility',
    flagship: false,
    icon: '🌦️',
    iconUrl: 'https://ui.dualsfwshield.be/DFWS-Core/icons/dfwmeteo.svg',
    accent: '#D71920',
    defaultStyle: 'liquid-glass',
    integration: 'dfws-core',
    platforms: ['web', 'android'],
    packageId: 'be.dualsfwshield.dfwmeteo',
    packageIds: ['be.dualsfwshield.dfwmeteo', 'com.dfwmeteo.app'],
    androidScheme: 'dfws-dfwmeteo',
    hasAndroidRelease: true,
    status: 'live',
    monochromeIconUrl: 'https://ui.dualsfwshield.be/DFWS-Core/icons/monochrome/dfwmeteo.svg'
  },
  {
    id: 'dfwatch',
    name: 'DFWatch',
    tagline: 'Unified streaming tracker, watchlist & episode telemetry',
    url: 'https://dfwatch.dualsfwshield.be',
    repo: 'DualsFWShield/DFWatch',
    category: 'media',
    flagship: false,
    icon: '🎬',
    iconUrl: 'https://ui.dualsfwshield.be/DFWS-Core/icons/dfwatch.svg',
    accent: '#818CF8',
    defaultStyle: 'liquid-glass',
    integration: 'dfws-core',
    platforms: ['web', 'android'],
    hasAndroidRelease: true,
    status: 'live',
    monochromeIconUrl: 'https://ui.dualsfwshield.be/DFWS-Core/icons/monochrome/dfwatch.svg'
  },
  {
    id: 'dfwol',
    name: 'DFWol',
    tagline: 'Modernized study workspace, Bible reader & media tools',
    url: 'https://dfwol.dualsfwshield.be',
    repo: 'DualsFWShield/DFWol',
    category: 'productivity',
    flagship: false,
    icon: '📖',
    iconUrl: 'https://ui.dualsfwshield.be/DFWS-Core/icons/dfwol.svg',
    accent: '#4A6DA7',
    defaultStyle: 'liquid-glass',
    integration: 'dfws-core',
    platforms: ['web', 'android'],
    hasAndroidRelease: true,
    status: 'live',
    monochromeIconUrl: 'https://ui.dualsfwshield.be/DFWS-Core/icons/monochrome/dfwol.svg'
  },
  {
    id: 'dfwshare',
    name: 'DFWShare',
    tagline: 'Serverless E2EE Omnishare over P2P, NFC & optical QR stream',
    url: 'https://share.dualsfwshield.be',
    repo: 'DualsFWShield/share',
    category: 'utility',
    flagship: false,
    icon: '🌌',
    iconUrl: 'https://ui.dualsfwshield.be/DFWS-Core/icons/dfwshare.svg',
    accent: '#00E5FF',
    defaultStyle: 'liquid-glass',
    integration: 'dfws-core',
    platforms: ['web', 'android'],
    hasAndroidRelease: true,
    status: 'live'
  },
  {
    id: 'dfwmaps',
    name: 'DFWMaps',
    tagline: '3D cockpit navigation, multi-route planner & speed telemetry',
    url: 'https://dfwmaps.dualsfwshield.be',
    repo: 'DualsFWShield/DFWMaps',
    category: 'navigation',
    flagship: false,
    icon: '🗺️',
    iconUrl: 'https://ui.dualsfwshield.be/DFWS-Core/icons/dfwmaps.svg',
    accent: '#3B82F6',
    defaultStyle: 'liquid-glass',
    integration: 'dfws-core',
    platforms: ['web', 'android'],
    hasAndroidRelease: true,
    status: 'live'
  },
  {
    id: 'dfwvoid',
    name: 'DFWVoid',
    tagline: '100% client-side retro, glitch & aesthetic multimedia studio',
    url: 'https://filetransformer.dualsfwshield.be',
    repo: 'DualsFWShield/File-manipulator',
    category: 'creative',
    flagship: false,
    icon: '🎛️',
    iconUrl: 'https://ui.dualsfwshield.be/DFWS-Core/icons/dfwvoid.svg',
    accent: '#FF2A85',
    defaultStyle: 'neon',
    integration: 'dfws-core',
    platforms: ['web', 'android'],
    hasAndroidRelease: true,
    status: 'live'
  },
  {
    id: 'dfwupdown',
    name: 'DFWUpDown',
    tagline: 'Card game scorekeeper, bids, trump tracking & PDF export',
    url: 'https://updown.dualsfwshield.be',
    repo: 'DualsFWShield/UpDown',
    category: 'gaming',
    flagship: false,
    icon: '🃏',
    iconUrl: 'https://ui.dualsfwshield.be/DFWS-Core/icons/dfwupdown.svg',
    accent: '#6366F1',
    defaultStyle: 'standard',
    integration: 'dfws-core',
    platforms: ['web', 'android'],
    hasAndroidRelease: true,
    status: 'live'
  },
  {
    id: 'dfwcode',
    name: 'DFWCode',
    tagline: 'Custom vector QR code studio, SVG branding & batch encoding engine',
    url: 'https://dfwcode.dualsfwshield.be',
    repo: 'DualsFWShield/DFWCode-web',
    category: 'utility',
    flagship: false,
    icon: '📱',
    iconUrl: 'https://ui.dualsfwshield.be/DFWS-Core/icons/dfwcode.svg',
    accent: '#20C20E',
    defaultStyle: 'standard',
    integration: 'dfws-core',
    platforms: ['web', 'android'],
    packageId: 'be.dualsfwshield.dfwcode',
    androidScheme: 'dfws-dfwcode',
    hasAndroidRelease: true,
    status: 'live',
    monochromeIconUrl: 'https://ui.dualsfwshield.be/DFWS-Core/icons/monochrome/dfwcode.svg'
  },
  {
    id: 'dfwblur',
    name: 'DFWBlur',
    tagline: 'Client-side Web Worker image obfuscation & cryptographic redaction',
    url: 'https://dualsfwshield.github.io/Image-obfuscator/',
    repo: 'DualsFWShield/Image-obfuscator',
    category: 'creative',
    flagship: false,
    icon: '🧩',
    iconUrl: 'https://ui.dualsfwshield.be/DFWS-Core/icons/dfwblur.svg',
    accent: '#F59E0B',
    defaultStyle: 'liquid-glass',
    integration: 'dfws-core',
    platforms: ['web', 'android'],
    hasAndroidRelease: true,
    status: 'live'
  },
  {
    id: 'dfwchess',
    name: 'DFWChess',
    tagline: 'Stockfish WASM chess suite, post-game review & tactical trainer',
    url: 'https://dualsfwshield.github.io/DFWS-Chess/',
    repo: 'DualsFWShield/DFWS-Chess',
    category: 'gaming',
    flagship: false,
    icon: '♟️',
    iconUrl: 'https://ui.dualsfwshield.be/DFWS-Core/icons/dfwchess.svg',
    accent: '#10B981',
    defaultStyle: 'standard',
    integration: 'dfws-core',
    platforms: ['web', 'android'],
    hasAndroidRelease: true,
    status: 'live'
  },
  {
    id: 'dfwbureacracy',
    name: 'DFWBureacracy',
    legacyName: 'Tampon Total',
    tagline: 'Satirical incremental bureaucracy idle game: stamp queues, catch frauds & validate humanity',
    url: 'https://dualsfwshield.github.io/DFWBureacracy/',
    repo: 'DualsFWShield/DFWBureacracy',
    category: 'gaming',
    flagship: false,
    icon: '📮',
    iconUrl: 'https://ui.dualsfwshield.be/DFWS-Core/icons/dfwbureacracy.svg',
    monochromeIconUrl: 'https://ui.dualsfwshield.be/DFWS-Core/icons/monochrome/dfwbureacracy.svg',
    accent: '#E11D48',
    defaultStyle: 'standard',
    integration: 'independent',
    platforms: ['web', 'android'],
    packageId: 'be.dualsfwshield.dfwbureacracy',
    androidScheme: 'dfws-dfwbureacracy',
    hasAndroidRelease: true,
    showInLauncher: true,
    showInStore: true,
    status: 'live'
  },
  {
    id: 'dfwspotify',
    name: 'DFWSpotify',
    tagline: 'Local-first Spotify streaming history analytics & Wrapped telemetry',
    url: 'https://spotify.dualsfwshield.be',
    repo: 'DualsFWShield/Spotify-wrapped-and-listen-history',
    category: 'media',
    flagship: false,
    icon: '🎧',
    iconUrl: 'https://ui.dualsfwshield.be/DFWS-Core/icons/dfwspotify.svg',
    accent: '#1DB954',
    defaultStyle: 'liquid-glass',
    integration: 'dfws-core',
    platforms: ['web', 'android'],
    hasAndroidRelease: true,
    status: 'live'
  },
  {
    id: 'dfwprofiler',
    name: 'DFWProfiler',
    tagline: 'Forensic OSINT behavioral & digital profiling workbench',
    url: 'https://profiler.dualsfwshield.be',
    repo: 'DualsFWShield/The-Profiler',
    category: 'utility',
    flagship: false,
    icon: '🎯',
    iconUrl: 'https://ui.dualsfwshield.be/DFWS-Core/icons/dfwprofiler.svg',
    accent: '#EF4444',
    defaultStyle: 'nothing',
    integration: 'dfws-core',
    platforms: ['web', 'android'],
    hasAndroidRelease: true,
    status: 'live'
  },
  {
    id: 'dfwpersona',
    name: 'DFWPersona',
    tagline: 'Interactive cognitive personality psychometric test suite',
    url: 'https://personnality.dualsfwshield.be',
    repo: 'DualsFWShield/DFWPersonnality',
    category: 'lifestyle',
    flagship: false,
    icon: '💎',
    iconUrl: 'https://ui.dualsfwshield.be/DFWS-Core/icons/dfwpersona.svg',
    accent: '#EC4899',
    defaultStyle: 'liquid-glass',
    integration: 'dfws-core',
    platforms: ['web', 'android'],
    hasAndroidRelease: true,
    status: 'live'
  },
  {
    id: 'dfwdrive',
    name: 'DFWDrive',
    tagline: 'Personal cloud workspace & local-first file explorer',
    url: 'https://dualsfwshield.github.io/DFWDrive/',
    repo: 'DualsFWShield/DFWDrive',
    category: 'utility',
    flagship: false,
    icon: '☁️',
    iconUrl: 'https://ui.dualsfwshield.be/DFWS-Core/icons/dfwdrive.svg',
    accent: '#A3E635',
    defaultStyle: 'standard',
    integration: 'planned',
    platforms: ['web'],
    hasAndroidRelease: false,
    status: 'live'
  },
  {
    id: 'dfws-playground',
    name: 'DFWS Playground',
    tagline: 'Interactive DFWS-Core token, Liquid Glass refraction & sliding pill sandbox',
    url: 'https://ui.dualsfwshield.be/DFWS-Core/playground.html',
    repo: 'DualsFWShield/DFWS',
    category: 'system',
    flagship: false,
    icon: '✨',
    iconUrl: 'https://ui.dualsfwshield.be/DFWS-Core/icons/dfws-playground.svg',
    accent: '#FFC000',
    defaultStyle: 'liquid-glass',
    integration: 'dfws-core',
    platforms: ['web'],
    hasAndroidRelease: false,
    status: 'system'
  }
];

let _appId = '';
let _registryCache = null;
let _registryPromise = null;
let _escBound = false;
let _themeChangeBound = false;

let _switcherOverlay = null;
let _toastStack = null;
const _modalCallbacks = new WeakMap();
const _openModals = [];

/* --------------------------------------------------------------------------
   Multi-Instance Sliding & Drag-to-Scrub Pill State
   -------------------------------------------------------------------------- */
let _nav = null;
const _pillControllers = new WeakMap();
const _activeContainers = new Set();
let _globalPillListenersBound = false;
let _autoDiscoverObserver = null;
let _autoDiscoverRafId = 0;

/* --------------------------------------------------------------------------
   Internal DOM & Utility Helpers
   -------------------------------------------------------------------------- */
function _resolveTarget(target) {
  if (typeof document === 'undefined') return null;
  if (!target) return null;
  if (typeof target === 'string') return document.querySelector(target);
  if (target instanceof Element) return target;
  return null;
}

function _escapeHtml(str) {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function _resolveCoreIconUrl(iconUrl) {
  if (!iconUrl || typeof iconUrl !== 'string') return '';
  const marker = '/DFWS-Core/icons/';
  const idx = iconUrl.indexOf(marker);
  if (idx !== -1 && typeof import.meta !== 'undefined' && import.meta.url) {
    try {
      const filename = iconUrl.slice(idx + marker.length);
      return new URL('../icons/' + filename, import.meta.url).href;
    } catch { /* fall back to original URL */ }
  }
  return iconUrl;
}

function _appendContent(container, content) {
  if (content === null || content === undefined) return;
  if (typeof content === 'string') {
    container.innerHTML = content;
    return;
  }
  if (content instanceof Node) {
    container.appendChild(content);
    return;
  }
  if (Array.isArray(content)) {
    for (const item of content) {
      if (item instanceof Node) container.appendChild(item);
      else if (typeof item === 'string') container.insertAdjacentHTML('beforeend', item);
    }
  }
}

function _isReducedMotion() {
  if (typeof document === 'undefined') return true;
  if (document.documentElement.getAttribute('data-dfws-motion') === 'reduced') return true;
  return (
    typeof window !== 'undefined' &&
    typeof window.matchMedia === 'function' &&
    window.matchMedia('(prefers-reduced-motion: reduce)').matches
  );
}

function _syncModalOpenAttribute() {
  if (typeof document === 'undefined') return;
  const switcherOpen = Boolean(_switcherOverlay && !_switcherOverlay.hidden);
  const modalOpen = _openModals.some((el) => el.isConnected && !el.hidden);
  if (switcherOpen || modalOpen) {
    document.documentElement.setAttribute('data-dfws-modal-open', 'true');
  } else {
    document.documentElement.removeAttribute('data-dfws-modal-open');
  }
}

function _refreshLiquidGlass() {
  if (typeof window !== 'undefined' && typeof window.DFWSEngine?.refreshLiquidGlass === 'function') {
    window.DFWSEngine.refreshLiquidGlass();
  }
}

function _ensureToastStack() {
  if (typeof document === 'undefined') return null;
  if (_toastStack && _toastStack.isConnected) return _toastStack;
  const existing = document.querySelector('.dfws-toast-stack');
  if (existing) {
    _toastStack = existing;
    return _toastStack;
  }
  const stack = document.createElement('div');
  stack.className = 'dfws-toast-stack';
  stack.setAttribute('aria-live', 'polite');
  stack.setAttribute('aria-atomic', 'false');
  document.body.appendChild(stack);
  _toastStack = stack;
  return _toastStack;
}

function _bindGlobalEsc() {
  if (_escBound || typeof document === 'undefined') return;
  document.addEventListener('keydown', (event) => {
    if (event.key !== 'Escape') return;
    if (_switcherOverlay && !_switcherOverlay.hidden) {
      event.preventDefault();
      DFWSShell.closeAppSwitcher();
      return;
    }
    if (_openModals.length > 0) {
      event.preventDefault();
      DFWSShell.closeModal(_openModals[_openModals.length - 1]);
    }
  });
  _escBound = true;
}

/* --------------------------------------------------------------------------
   Multi-Instance Sliding & Pointer Drag-to-Scrub Pill Implementation
   -------------------------------------------------------------------------- */
function _triggerHapticLight() {
  try {
    if (typeof navigator !== 'undefined' && typeof navigator.vibrate === 'function') {
      navigator.vibrate(8);
    }
  } catch (_) {}
}

function _isItemActive(el, opts) {
  if (!el || !el.classList) return false;
  if (opts.activeAttr) {
    const attrVal = el.getAttribute(opts.activeAttr);
    if (attrVal === 'true' || attrVal === 'page') return true;
  }
  for (const attr of ['aria-current', 'aria-selected', 'aria-pressed']) {
    const v = el.getAttribute(attr);
    if (v === 'true' || v === 'page') return true;
  }
  return opts.activeClasses.some((cls) => el.classList.contains(cls));
}

function _getVisibleItems(ctrl) {
  const { container, opts } = ctrl;
  if (!container || !container.isConnected) return [];
  let items;
  try {
    items = container.querySelectorAll(opts.itemSelector);
  } catch (_) {
    return [];
  }
  const visible = [];
  for (let i = 0; i < items.length; i++) {
    const el = items[i];
    if (!el.isConnected || el.hidden) continue;
    const cs = getComputedStyle(el);
    if (cs.display === 'none' || cs.visibility === 'hidden') continue;
    if (el.offsetWidth <= 0 || el.offsetHeight <= 0) continue;
    visible.push(el);
  }
  return visible;
}

function _measureItem(container, item) {
  if (item.offsetParent === container) {
    return {
      left: item.offsetLeft,
      top: item.offsetTop,
      width: item.offsetWidth,
      height: item.offsetHeight
    };
  }
  const navRect = container.getBoundingClientRect();
  const itemRect = item.getBoundingClientRect();
  return {
    left: itemRect.left - navRect.left - (container.clientLeft || 0) + (container.scrollLeft || 0),
    top: itemRect.top - navRect.top - (container.clientTop || 0) + (container.scrollTop || 0),
    width: itemRect.width,
    height: itemRect.height
  };
}

function _applyPillGeometry(ctrl, left, top, width, height, immediate, targetEl) {
  const { pill } = ctrl;
  if (!pill) return;

  const sameGeometry =
    ctrl.hasPositioned &&
    Math.abs(ctrl.lastLeft - left) < 0.5 &&
    Math.abs(ctrl.lastTop - top) < 0.5 &&
    Math.abs(ctrl.lastWidth - width) < 0.5 &&
    Math.abs(ctrl.lastHeight - height) < 0.5 &&
    ctrl.lastTargetEl === targetEl;

  if (sameGeometry && !pill.classList.contains('is-hidden')) {
    return;
  }

  const noAnim = immediate || !ctrl.hasPositioned || _isReducedMotion() || Boolean(document.hidden);

  if (noAnim) {
    clearTimeout(ctrl.slideTimer);
    pill.classList.remove('is-sliding');
    pill.classList.add('is-immediate');
  } else {
    pill.classList.remove('is-immediate');
    pill.classList.add('is-sliding');
    clearTimeout(ctrl.slideTimer);
    ctrl.slideTimer = setTimeout(() => {
      if (ctrl.pill) ctrl.pill.classList.remove('is-sliding');
    }, 360);
  }

  pill.style.top = '0px';
  pill.style.left = '0px';
  pill.style.height = `${Math.round(height)}px`;
  pill.style.width = `${Math.round(width)}px`;
  pill.style.transform = `translate3d(${Math.round(left)}px, ${Math.round(top)}px, 0)`;
  pill.classList.remove('is-hidden');

  if (noAnim) {
    void pill.offsetWidth;
    pill.classList.remove('is-immediate');
  }

  ctrl.lastLeft = left;
  ctrl.lastTop = top;
  ctrl.lastWidth = width;
  ctrl.lastHeight = height;
  ctrl.lastTargetEl = targetEl;
  ctrl.hasPositioned = true;
}

function _syncControllerPill(ctrl, immediate = false, overrideItem = null) {
  if (typeof document === 'undefined' || !ctrl) return;
  const { container, pill, opts } = ctrl;
  if (!container || !pill || !container.isConnected) return;
  if (ctrl.drag?.isDragging) return;

  const isScrollableX = container.scrollWidth > container.clientWidth + 2;
  container.classList.toggle('is-scrollable-x', isScrollableX);

  const visibleItems = _getVisibleItems(ctrl);
  const target =
    overrideItem && visibleItems.includes(overrideItem)
      ? overrideItem
      : visibleItems.find((el) => _isItemActive(el, opts));

  if (!target) {
    pill.classList.add('is-hidden');
    pill.classList.remove('is-sliding');
    ctrl.hasPositioned = false;
    ctrl.lastTargetEl = null;
    return;
  }

  const { left, top, width, height } = _measureItem(container, target);
  if (width <= 0 || height <= 0) {
    pill.classList.add('is-hidden');
    ctrl.hasPositioned = false;
    return;
  }

  _applyPillGeometry(ctrl, left, top, width, height, immediate, target);
}

function _scheduleControllerSync(ctrl, immediate = false) {
  if (!ctrl) return;
  if (immediate) ctrl.pendingImmediate = true;
  if (ctrl.rafSyncId) return;
  ctrl.rafSyncId = requestAnimationFrame(() => {
    ctrl.rafSyncId = 0;
    const imm = ctrl.pendingImmediate;
    ctrl.pendingImmediate = false;
    _syncControllerPill(ctrl, imm);
  });
}

function _syncAllControllers(immediate = false) {
  for (const container of _activeContainers) {
    if (!container.isConnected) {
      _detachContainerPill(container);
      continue;
    }
    const ctrl = _pillControllers.get(container);
    if (ctrl) _scheduleControllerSync(ctrl, immediate);
  }
}

function _findClosestItem(items, centerX) {
  let best = items[0];
  let bestDist = Math.abs(centerX - best.centerX);
  for (let i = 1; i < items.length; i++) {
    const dist = Math.abs(centerX - items[i].centerX);
    if (dist < bestDist) {
      bestDist = dist;
      best = items[i];
    }
  }
  return best;
}

function _bindGlobalPillListeners() {
  if (_globalPillListenersBound || typeof window === 'undefined') return;
  window.addEventListener('resize', () => _syncAllControllers(true), { passive: true });
  document.addEventListener('visibilitychange', () => {
    if (document.visibilityState === 'visible') _syncAllControllers(true);
  });
  if (!_themeChangeBound) {
    document.addEventListener('dfws:themechange', () => {
      _scheduleAutoDiscover();
      _syncAllControllers(true);
    });
    _themeChangeBound = true;
  }
  if (document.fonts && document.fonts.ready && typeof document.fonts.ready.then === 'function') {
    document.fonts.ready.then(() => _syncAllControllers(true));
  }
  _globalPillListenersBound = true;
}

function _normalizePillOptions(container, options = {}) {
  const isBottomBar = container.classList.contains('dfws-bottombar');
  const isSegmented = container.classList.contains('dfws-segmented');

  const attrItems = container.getAttribute('data-dfws-pill-items');
  const attrActive = container.getAttribute('data-dfws-pill-active');
  const attrActiveAttr = container.getAttribute('data-dfws-pill-active-attr');

  const itemSelector =
    options.itemSelector ||
    attrItems ||
    (isBottomBar ? '.dfws-nav-item' : isSegmented ? '.dfws-segmented-btn' : 'button, a, [role="tab"]');

  const rawActive = options.activeClass || attrActive || 'is-active active';
  const activeClasses = Array.isArray(rawActive)
    ? rawActive
    : String(rawActive).split(/[\s,]+/).filter(Boolean);

  return {
    itemSelector,
    activeClasses,
    activeAttr: options.activeAttr || attrActiveAttr || 'aria-current',
    pillClass: options.pillClass || (isBottomBar ? 'dfws-nav-pill' : 'dfws-sliding-pill'),
    enableDrag: options.enableDrag !== false
  };
}

function _attachContainerPill(container, options = {}) {
  if (typeof document === 'undefined' || !container) return null;
  if (_pillControllers.has(container)) {
    const existing = _pillControllers.get(container);
    _scheduleControllerSync(existing, true);
    return existing;
  }

  const opts = _normalizePillOptions(container, options);
  let pill = container.querySelector(`:scope > .${opts.pillClass}`);
  if (!pill) {
    pill = document.createElement('div');
    pill.className = `${opts.pillClass}${opts.pillClass !== 'dfws-sliding-pill' ? ' dfws-sliding-pill' : ''} is-hidden`;
    pill.setAttribute('aria-hidden', 'true');
    container.insertBefore(pill, container.firstChild);
  }
  container.classList.add('has-sliding-pill');

  const ctrl = {
    container,
    pill,
    opts,
    mutationObserver: null,
    resizeObserver: null,
    rafSyncId: 0,
    pendingImmediate: false,
    slideTimer: 0,
    suppressTimer: 0,
    hasPositioned: false,
    suppressNextClick: false,
    isProgrammaticClick: false,
    drag: null,
    lastLeft: NaN,
    lastTop: NaN,
    lastWidth: NaN,
    lastHeight: NaN,
    lastTargetEl: null,
    handlers: null
  };

  const onClickCapture = (event) => {
    if (ctrl.suppressNextClick && !ctrl.isProgrammaticClick) {
      ctrl.suppressNextClick = false;
      clearTimeout(ctrl.suppressTimer);
      event.preventDefault();
      event.stopImmediatePropagation();
    }
  };

  const onPointerDown = (event) => {
    if (!ctrl.opts.enableDrag || !ctrl.container || !ctrl.pill || ctrl.drag) return;
    if (event.pointerType === 'mouse' && event.button !== 0) return;
    if (ctrl.container.scrollWidth > ctrl.container.clientWidth + 2) return;

    const visible = _getVisibleItems(ctrl);
    if (visible.length < 2) return;

    const navRect = ctrl.container.getBoundingClientRect();
    const clientLeft = ctrl.container.clientLeft || 0;
    const scrollLeft = ctrl.container.scrollLeft || 0;
    const items = visible.map((el) => {
      const m = _measureItem(ctrl.container, el);
      return {
        el,
        left: m.left,
        top: m.top,
        width: m.width,
        height: m.height,
        centerX: m.left + m.width * 0.5
      };
    });

    const minLeft = items[0].left;
    const lastItem = items[items.length - 1];
    const maxRight = lastItem.left + lastItem.width;

    const activeEntry = items.find((item) => _isItemActive(item.el, ctrl.opts)) || items[0];
    const pointerLocalX = event.clientX - navRect.left - clientLeft + scrollLeft;

    const grabOffset =
      pointerLocalX >= activeEntry.left && pointerLocalX <= activeEntry.left + activeEntry.width
        ? pointerLocalX - activeEntry.left
        : activeEntry.width * 0.5;

    ctrl.drag = {
      pointerId: event.pointerId,
      startX: event.clientX,
      startY: event.clientY,
      isDragging: false,
      items,
      activeEntry,
      hoveredEntry: activeEntry,
      grabOffset,
      minLeft,
      maxRight,
      currentWidth: activeEntry.width,
      currentLeft: activeEntry.left,
      currentTop: activeEntry.top,
      currentHeight: activeEntry.height,
      lastX: event.clientX,
      lastTime: performance.now(),
      velocity: 0
    };
  };

  const onPointerMove = (event) => {
    const drag = ctrl.drag;
    if (!drag || event.pointerId !== drag.pointerId || !ctrl.container || !ctrl.pill) return;

    const dx = event.clientX - drag.startX;
    const dy = event.clientY - drag.startY;
    if (!drag.isDragging) {
      if (Math.abs(dy) > Math.abs(dx) * 1.4 && Math.abs(dy) > DRAG_THRESHOLD_PX) {
        ctrl.drag = null;
        return;
      }
      if (Math.abs(dx) <= DRAG_THRESHOLD_PX) return;

      drag.isDragging = true;
      clearTimeout(ctrl.slideTimer);
      ctrl.pill.classList.remove('is-sliding', 'is-hidden', 'is-immediate');
      ctrl.pill.classList.add('is-dragging');
      ctrl.container.classList.add('is-dragging');
      if (drag.hoveredEntry) {
        drag.hoveredEntry.el.classList.add('is-pill-hover');
      }
      try {
        if (typeof ctrl.container.setPointerCapture === 'function') {
          ctrl.container.setPointerCapture(event.pointerId);
        }
      } catch (_) {}
    }

    const navRect = ctrl.container.getBoundingClientRect();
    const pointerLocalX =
      event.clientX - navRect.left - (ctrl.container.clientLeft || 0) + (ctrl.container.scrollLeft || 0);

    const now = performance.now();
    const dt = Math.max(8, now - drag.lastTime);
    const instVel = (event.clientX - drag.lastX) / dt;
    drag.velocity = drag.velocity * 0.65 + instVel * 0.35;
    drag.lastX = event.clientX;
    drag.lastTime = now;

    const rawLeft = pointerLocalX - drag.grabOffset;
    const estCenter = rawLeft + drag.currentWidth * 0.5;
    const estHover = _findClosestItem(drag.items, estCenter);

    drag.currentWidth += (estHover.width - drag.currentWidth) * 0.35;
    drag.currentTop += (estHover.top - drag.currentTop) * 0.35;
    drag.currentHeight += (estHover.height - drag.currentHeight) * 0.35;
    const maxLeft = Math.max(drag.minLeft, drag.maxRight - drag.currentWidth);
    const clampedLeft = Math.max(drag.minLeft, Math.min(rawLeft, maxLeft));

    const pillCenter = clampedLeft + drag.currentWidth * 0.5;
    const hovered = _findClosestItem(drag.items, pillCenter);

    if (hovered !== drag.hoveredEntry) {
      if (drag.hoveredEntry) drag.hoveredEntry.el.classList.remove('is-pill-hover');
      if (hovered) hovered.el.classList.add('is-pill-hover');
      drag.hoveredEntry = hovered;
      _triggerHapticLight();
    }

    let scaleSuffix = '';
    if (!_isReducedMotion()) {
      const stretch = Math.min(0.14, Math.abs(drag.velocity) * 0.085);
      const scaleX = (1.06 + stretch).toFixed(3);
      const scaleY = (1.12 - stretch * 0.25).toFixed(3);
      scaleSuffix = ` scale(${scaleX}, ${scaleY})`;
    }

    ctrl.pill.style.top = '0px';
    ctrl.pill.style.left = '0px';
    ctrl.pill.style.height = `${Math.round(drag.currentHeight)}px`;
    ctrl.pill.style.width = `${Math.round(drag.currentWidth)}px`;
    ctrl.pill.style.transform = `translate3d(${clampedLeft.toFixed(1)}px, ${Math.round(drag.currentTop)}px, 0)${scaleSuffix}`;
    drag.currentLeft = clampedLeft;
  };

  const finishDrag = (event) => {
    const drag = ctrl.drag;
    if (!drag || event.pointerId !== drag.pointerId) return;
    ctrl.drag = null;

    try {
      if (
        ctrl.container &&
        typeof ctrl.container.hasPointerCapture === 'function' &&
        ctrl.container.hasPointerCapture(event.pointerId)
      ) {
        ctrl.container.releasePointerCapture(event.pointerId);
      }
    } catch (_) {}

    if (!drag.isDragging) return;

    ctrl.suppressNextClick = true;
    clearTimeout(ctrl.suppressTimer);
    ctrl.suppressTimer = setTimeout(() => {
      ctrl.suppressNextClick = false;
    }, 120);

    if (ctrl.pill) ctrl.pill.classList.remove('is-dragging');
    if (ctrl.container) ctrl.container.classList.remove('is-dragging');
    for (let i = 0; i < drag.items.length; i++) {
      drag.items[i].el.classList.remove('is-pill-hover');
    }

    const isCommit = event.type === 'pointerup';
    const targetEntry = isCommit ? drag.hoveredEntry : drag.activeEntry;

    if (isCommit && targetEntry && targetEntry.el !== drag.activeEntry?.el) {
      _syncControllerPill(ctrl, false, targetEntry.el);
      ctrl.isProgrammaticClick = true;
      try {
        targetEntry.el.click();
      } finally {
        ctrl.isProgrammaticClick = false;
      }
    } else {
      _syncControllerPill(ctrl, false);
    }
  };

  ctrl.handlers = { onClickCapture, onPointerDown, onPointerMove, finishDrag };
  container.addEventListener('click', onClickCapture, true);
  container.addEventListener('pointerdown', onPointerDown);
  container.addEventListener('pointermove', onPointerMove);
  container.addEventListener('pointerup', finishDrag);
  container.addEventListener('pointercancel', finishDrag);

  if (typeof MutationObserver === 'function') {
    ctrl.mutationObserver = new MutationObserver((mutations) => {
      if (ctrl.drag?.isDragging) return;
      let needsSync = false;
      let needsImmediate = false;

      for (let i = 0; i < mutations.length; i++) {
        const m = mutations[i];
        const t = m.target;
        if (!t || t === ctrl.pill) continue;

        if (t === container) {
          if (m.type === 'childList') {
            needsSync = true;
            needsImmediate = true;
            if (ctrl.resizeObserver) {
              container.querySelectorAll(ctrl.opts.itemSelector).forEach((el) => ctrl.resizeObserver.observe(el));
            }
          }
          continue;
        }

        if (t.matches && t.matches(ctrl.opts.itemSelector)) {
          if (m.attributeName === 'style' || m.attributeName === 'hidden') {
            needsSync = true;
            needsImmediate = true;
          } else {
            needsSync = true;
          }
        }
      }

      if (needsSync) _scheduleControllerSync(ctrl, needsImmediate);
    });

    ctrl.mutationObserver.observe(container, {
      childList: true,
      subtree: true,
      attributes: true,
      attributeFilter: ['class', 'style', 'hidden', 'aria-current', 'aria-selected', 'aria-pressed']
    });
  }

  if (typeof ResizeObserver === 'function') {
    ctrl.resizeObserver = new ResizeObserver(() => {
      if (!ctrl.drag?.isDragging) _scheduleControllerSync(ctrl, true);
    });
    ctrl.resizeObserver.observe(container);
    container.querySelectorAll(ctrl.opts.itemSelector).forEach((el) => ctrl.resizeObserver.observe(el));
  }

  _bindGlobalPillListeners();
  _pillControllers.set(container, ctrl);
  _activeContainers.add(container);

  _syncControllerPill(ctrl, true);
  _scheduleControllerSync(ctrl, true);
  return ctrl;
}

function _detachContainerPill(container) {
  if (!container) return;
  const ctrl = _pillControllers.get(container);
  if (!ctrl) return;

  if (ctrl.rafSyncId) cancelAnimationFrame(ctrl.rafSyncId);
  clearTimeout(ctrl.slideTimer);
  clearTimeout(ctrl.suppressTimer);
  if (ctrl.mutationObserver) ctrl.mutationObserver.disconnect();
  if (ctrl.resizeObserver) ctrl.resizeObserver.disconnect();

  if (ctrl.handlers) {
    container.removeEventListener('click', ctrl.handlers.onClickCapture, true);
    container.removeEventListener('pointerdown', ctrl.handlers.onPointerDown);
    container.removeEventListener('pointermove', ctrl.handlers.onPointerMove);
    container.removeEventListener('pointerup', ctrl.handlers.finishDrag);
    container.removeEventListener('pointercancel', ctrl.handlers.finishDrag);
  }

  container.classList.remove('has-sliding-pill', 'is-dragging');
  try {
    container.querySelectorAll(ctrl.opts.itemSelector).forEach((item) => item.classList.remove('is-pill-hover'));
  } catch (_) {}

  if (ctrl.pill && ctrl.pill.isConnected) {
    ctrl.pill.remove();
  }

  _pillControllers.delete(container);
  _activeContainers.delete(container);
  if (_nav === container) _nav = null;
}

function _discoverSlidingPillBars() {
  if (typeof document === 'undefined') return;
  const targets = document.querySelectorAll('.dfws-bottombar, .dfws-segmented, [data-dfws-pill-bar]');
  for (let i = 0; i < targets.length; i++) {
    const el = targets[i];
    if (!el.closest('[hidden]') && !_pillControllers.has(el)) {
      _attachContainerPill(el);
    }
  }
  _refreshLiquidGlass();
}

function _scheduleAutoDiscover() {
  if (typeof document === 'undefined') return;
  if (_autoDiscoverRafId) return;
  _autoDiscoverRafId = requestAnimationFrame(() => {
    _autoDiscoverRafId = 0;
    _discoverSlidingPillBars();
  });
}

function _ensureAutoDiscoverObserver() {
  if (_autoDiscoverObserver || typeof MutationObserver !== 'function' || typeof document === 'undefined') return;
  if (!document.body) {
    document.addEventListener('DOMContentLoaded', () => _ensureAutoDiscoverObserver(), { once: true });
    return;
  }
  _autoDiscoverObserver = new MutationObserver((mutations) => {
    for (let i = 0; i < mutations.length; i++) {
      const m = mutations[i];
      if (m.type === 'attributes') {
        const target = m.target;
        if (target?.nodeType === 1 && (
          target.matches?.('.dfws-bottombar, .dfws-segmented, [data-dfws-pill-bar]') ||
          target.querySelector?.('.dfws-bottombar, .dfws-segmented, [data-dfws-pill-bar]')
        )) {
          _scheduleAutoDiscover();
          _syncAllControllers(true);
          return;
        }
        continue;
      }
      if (m.type !== 'childList') continue;
      for (let j = 0; j < m.addedNodes.length; j++) {
        const node = m.addedNodes[j];
        if (node.nodeType !== 1) continue;
        if (
          node.matches?.('.dfws-bottombar, .dfws-segmented, [data-dfws-pill-bar]') ||
          node.querySelector?.('.dfws-bottombar, .dfws-segmented, [data-dfws-pill-bar]')
        ) {
          _scheduleAutoDiscover();
          return;
        }
      }
    }
  });
  _autoDiscoverObserver.observe(document.body, {
    childList: true,
    subtree: true,
    attributes: true,
    attributeFilter: ['hidden', 'class', 'style']
  });
}

function _initNavPill(nav) {
  if (!nav) return;
  if (_nav && _nav !== nav) {
    _detachContainerPill(_nav);
  }
  _nav = nav;
  _attachContainerPill(nav, {
    itemSelector: '.dfws-nav-item',
    activeClass: 'is-active',
    pillClass: 'dfws-nav-pill'
  });
}

function _destroyNavPill() {
  if (_nav) {
    _detachContainerPill(_nav);
    _nav = null;
  }
}

function _syncNavPill(immediate = false, overrideItem = null) {
  if (!_nav) return;
  const ctrl = _pillControllers.get(_nav);
  if (ctrl) _syncControllerPill(ctrl, immediate, overrideItem);
}

/* --------------------------------------------------------------------------
   App Switcher Rendering
   -------------------------------------------------------------------------- */
function _getSyncRelayToken() {
  try {
    const eng = typeof window !== 'undefined' ? window.DFWSEngine : null;
    if (!eng?.isCrossAppSyncEnabled?.() || typeof eng.encodeSyncToken !== 'function') {
      return '';
    }
    return eng.encodeSyncToken() || '';
  } catch (_) {
    return '';
  }
}

function _buildSyncRelayUrl(rawUrl, token = _getSyncRelayToken()) {
  if (!rawUrl || !/^https?:\/\//i.test(rawUrl)) return rawUrl || '#';
  if (!token) return rawUrl;
  try {
    const nextUrl = new URL(rawUrl);
    nextUrl.searchParams.set('dfws_sync', token);
    return nextUrl.toString();
  } catch (_) {
    return rawUrl;
  }
}

function _launchEcosystemApp(app, event) {
  const token = _getSyncRelayToken();
  const webUrl = _buildSyncRelayUrl(app?.url || '#', token);
  const cap = typeof window !== 'undefined' ? window.Capacitor : null;
  const isNative = Boolean(cap && (cap.isNativePlatform?.() || cap.isNative));

  if (isNative) {
    const launcher = cap?.Plugins?.DFWSLauncher || cap?.Plugins?.DFWStore;
    if (launcher && (typeof launcher.openApp === 'function' || typeof launcher.launchApp === 'function')) {
      event?.preventDefault();
      const payload = {
        appId: app.id,
        packageIds: Array.isArray(app.packageIds) && app.packageIds.length > 0
          ? app.packageIds
          : (app.packageId ? [app.packageId] : []),
        scheme: app.androidScheme || '',
        syncToken: token || '',
        url: webUrl
      };
      const fn = typeof launcher.openApp === 'function' ? launcher.openApp.bind(launcher) : launcher.launchApp.bind(launcher);
      Promise.resolve(fn(payload)).catch(() => {
        window.open(webUrl, '_blank', 'noopener,noreferrer');
      });
      DFWSShell.closeAppSwitcher();
      return true;
    }
  }

  const isAndroidBrowser = !isNative && typeof navigator !== 'undefined' && /Android/i.test(navigator.userAgent || '');
  if (isAndroidBrowser && app?.packageId && app?.androidScheme) {
    event?.preventDefault();
    const syncPart = token ? `?dfws_sync=${encodeURIComponent(token)}` : '';
    const intentUrl =
      `intent://open${syncPart}#Intent;scheme=${app.androidScheme};package=${app.packageId};` +
      `S.browser_fallback_url=${encodeURIComponent(webUrl)};end`;
    DFWSShell.closeAppSwitcher();
    window.location.href = intentUrl;
    return true;
  }

  return false;
}

function _renderSwitcherGrid(gridEl, apps, filterQuery = '') {
  const currentAppId = _appId || document.documentElement.getAttribute('data-dfws-app') || '';
  const visibleApps = (Array.isArray(apps) ? apps : []).filter(
    (app) => app && app.showInLauncher !== false && app.id !== 'adexploit'
  );
  const query = filterQuery.trim().toLowerCase();
  const filtered = query
    ? visibleApps.filter((app) =>
        `${app.name} ${app.tagline} ${app.category} ${app.id}`.toLowerCase().includes(query)
      )
    : visibleApps;

  gridEl.innerHTML = '';

  if (filtered.length === 0) {
    const empty = document.createElement('div');
    empty.className = 'dfws-card';
    empty.style.gridColumn = '1 / -1';
    empty.innerHTML = '<div class="dfws-card-body">Aucune application trouvée pour cette recherche.</div>';
    gridEl.appendChild(empty);
    return;
  }

  for (const app of filtered) {
    const isCurrent = Boolean(currentAppId && app.id === currentAppId);
    const item = document.createElement('a');
    item.className = `dfws-switcher-item${isCurrent ? ' dfws-switcher-item--current' : ''}`;
    item.href = app.url || '#';
    if (!isCurrent && /^https?:\/\//i.test(app.url || '')) {
      item.target = '_blank';
      item.rel = 'noopener noreferrer';
      const attachSyncRelay = () => {
        item.href = _buildSyncRelayUrl(app.url);
      };
      attachSyncRelay();
      item.addEventListener('click', (e) => {
        attachSyncRelay();
        _launchEcosystemApp(app, e);
      });
      item.addEventListener('auxclick', attachSyncRelay);
      item.addEventListener('contextmenu', attachSyncRelay);
    }
    if (isCurrent) {
      item.setAttribute('aria-current', 'page');
      item.addEventListener('click', (e) => {
        e.preventDefault();
        DFWSShell.closeAppSwitcher();
      });
    }

    const icon = document.createElement('div');
    icon.className = 'dfws-switcher-icon';
    if (app.iconUrl) {
      const img = document.createElement('img');
      img.className = 'dfws-switcher-svg';
      img.src = _resolveCoreIconUrl(app.iconUrl);
      img.alt = '';
      img.loading = 'lazy';
      img.addEventListener('error', () => {
        img.remove();
        icon.textContent = app.icon || '✨';
      });
      icon.appendChild(img);
    } else {
      icon.textContent = app.icon || '✨';
    }
    if (app.accent) {
      icon.style.borderColor = `color-mix(in srgb, ${app.accent} 45%, transparent)`;
    }

    const meta = document.createElement('div');
    meta.className = 'dfws-switcher-meta';

    const nameRow = document.createElement('div');
    nameRow.className = 'dfws-switcher-name-row';

    const name = document.createElement('span');
    name.className = 'dfws-switcher-name';
    name.textContent = app.name || app.id;
    nameRow.appendChild(name);

    const badge = document.createElement('span');
    badge.className = `dfws-badge ${isCurrent ? 'dfws-badge--accent dfws-badge--dot' : ''}`;
    badge.textContent = isCurrent ? 'Active' : app.category || app.defaultStyle || 'app';
    nameRow.appendChild(badge);

    const tagline = document.createElement('span');
    tagline.className = 'dfws-switcher-tagline';
    tagline.textContent = app.tagline || app.url || '';

    meta.appendChild(nameRow);
    meta.appendChild(tagline);
    item.appendChild(icon);
    item.appendChild(meta);
    gridEl.appendChild(item);
  }
}

export const SWITCHER_ICON_SVG =
  '<svg class="dfws-launcher-glyph" viewBox="0 0 24 24" width="18" height="18" fill="currentColor" aria-hidden="true">' +
  '<path d="M 11 3.2 C 11 2.85 10.7 2.65 10.35 2.75 L 4.6 4.45 C 3.9 4.66 3.5 5.28 3.5 6.0 V 9.8 C 3.5 10.46 4.04 11 4.7 11 H 9.8 C 10.46 11 11 10.46 11 9.8 Z"/>' +
  '<path d="M 13 3.2 C 13 2.85 13.3 2.65 13.65 2.75 L 19.4 4.45 C 20.1 4.66 20.5 5.28 20.5 6.0 V 9.8 C 20.5 10.46 19.96 11 19.3 11 H 14.2 C 13.54 11 13 10.46 13 9.8 Z" opacity="0.72"/>' +
  '<path d="M 3.5 14.2 C 3.5 13.54 4.04 13 4.7 13 H 9.8 C 10.46 13 11 13.54 11 14.2 V 20.2 C 11 20.85 10.32 21.24 9.75 20.92 C 5.85 18.72 3.5 16.45 3.5 14.2 Z" opacity="0.72"/>' +
  '<path d="M 20.5 14.2 C 20.5 13.54 19.96 13 19.3 13 H 14.2 C 13.54 13 13 13.54 13 14.2 V 20.2 C 13 20.85 13.68 21.24 14.25 20.92 C 18.15 18.72 20.5 16.45 20.5 14.2 Z"/>' +
  '</svg>';

/* --------------------------------------------------------------------------
   Public DFWSShell API
   -------------------------------------------------------------------------- */
export const DFWSShell = {
  SWITCHER_ICON_SVG,
  /**
   * Replace legacy `⊞` text glyphs inside switcher triggers with the universal Shield Grid SVG.
   * @param {ParentNode} [root=document]
   */
  hydrateSwitcherButtons(root = typeof document !== 'undefined' ? document : null) {
    if (!root || typeof root.querySelectorAll !== 'function') return;
    const candidates = root.querySelectorAll('[data-dfws-switcher], [id$="-switcher"], [id$="-switcher-mobile"]');
    candidates.forEach((btn) => {
      if (btn.querySelector('.dfws-launcher-glyph')) return;
      const rawText = btn.textContent || '';
      if (!rawText.includes('⊞')) return;
      const cleanLabel = rawText.replace(/⊞/g, '').trim();
      btn.innerHTML = cleanLabel
        ? `${SWITCHER_ICON_SVG}<span>${_escapeHtml(cleanLabel)}</span>`
        : SWITCHER_ICON_SVG;
    });
  },
  /**
   * Initialize the DFWS application shell.
   * @param {Object} [config={}]
   * @param {string} [config.appId]
   * @param {Object} [config.topBar] - Options passed to mountTopBar (must include target).
   * @param {Object} [config.bottomBar] - Options passed to mountBottomBar (must include target).
   * @param {string} [config.registryUrl] - Custom URL to apps-registry.json.
   * @param {Array}  [config.apps] - Preloaded apps registry array.
   * @returns {typeof DFWSShell}
   */
  init(config = {}) {
    if (typeof document === 'undefined') return DFWSShell;

    _appId = config.appId || document.documentElement.getAttribute('data-dfws-app') || _appId;
    if (Array.isArray(config.apps) && config.apps.length > 0) {
      _registryCache = config.apps;
    }

    _bindGlobalEsc();
    _ensureToastStack();
    this.loadAppsRegistry(config.registryUrl);

    if (config.topBar && config.topBar.target) {
      this.mountTopBar(config.topBar.target, config.topBar);
    }
    if (config.bottomBar && config.bottomBar.target) {
      this.mountBottomBar(config.bottomBar.target, config.bottomBar);
    }

    this.hydrateSwitcherButtons();
    _discoverSlidingPillBars();
    _ensureAutoDiscoverObserver();

    return DFWSShell;
  },

  /**
   * Attach a sliding + drag-to-scrub glass pill indicator to any segmented bar,
   * tab bar, or bottom nav container.
   * @param {HTMLElement|string} target
   * @param {Object} [options={}]
   * @returns {Object|null}
   */
  attachSlidingPill(target, options = {}) {
    const container = _resolveTarget(target);
    if (!container) return null;
    const ctrl = _attachContainerPill(container, options);
    _refreshLiquidGlass();
    return ctrl;
  },

  /**
   * Detach a sliding pill indicator from a container.
   * @param {HTMLElement|string} target
   */
  detachSlidingPill(target) {
    const container = _resolveTarget(target);
    if (container) _detachContainerPill(container);
  },

  /**
   * Re-measure and synchronize all active sliding pills across the document.
   * @param {boolean} [immediate=false]
   */
  syncAllSlidingPills(immediate = false) {
    _discoverSlidingPillBars();
    _syncAllControllers(immediate);
  },

  /**
   * Legacy alias for attachSlidingPill on a bottom nav container.
   * @param {HTMLElement|string} target
   * @param {Object} [options={}]
   */
  initNavPill(target, options = {}) {
    return this.attachSlidingPill(target, options);
  },

  /**
   * Legacy alias for syncAllSlidingPills.
   * @param {boolean} [immediate=false]
   */
  syncNavPill(immediate = false) {
    this.syncAllSlidingPills(immediate);
  },

  /**
   * Render the floating pill TopBar into target.
   * Clicking or long-pressing (450ms) the brand button opens the DFW App Switcher.
   * @param {HTMLElement|string} target
   * @param {Object} [options={}]
   * @returns {HTMLElement|null}
   */
  mountTopBar(target, options = {}) {
    const container = _resolveTarget(target);
    if (!container) return null;

    const {
      appId,
      appName = 'DFWApp',
      subtitle = '',
      logoHtml = '',
      centerHtml = '',
      search = null,
      actions = [],
      onBrandClick = null
    } = options;

    if (appId) {
      _appId = appId;
      if (!document.documentElement.hasAttribute('data-dfws-app')) {
        document.documentElement.setAttribute('data-dfws-app', appId);
      }
    }

    container.innerHTML = '';

    const header = document.createElement('header');
    header.className = 'dfws-topbar';

    /* Left: Brand Switcher Button */
    const left = document.createElement('div');
    left.className = 'dfws-topbar-left';

    const brandBtn = document.createElement('button');
    brandBtn.type = 'button';
    brandBtn.className = 'dfws-brand-btn';
    brandBtn.setAttribute('aria-label', `${appName} — Ouvrir le sélecteur d'apps DFW`);
    brandBtn.title = 'Écosystème DFW (clic ou appui long)';

    const logo = document.createElement('span');
    logo.className = 'dfws-brand-logo';
    if (logoHtml) {
      logo.innerHTML = logoHtml;
    } else {
      logo.textContent = appName.slice(0, 2).toUpperCase();
    }

    const brandText = document.createElement('span');
    brandText.className = 'dfws-brand-text';

    const titleRow = document.createElement('span');
    titleRow.className = 'dfws-brand-title-row';

    const titleSpan = document.createElement('span');
    titleSpan.className = 'dfws-brand-name';
    titleSpan.textContent = appName;

    const hintSpan = document.createElement('span');
    hintSpan.className = 'dfws-brand-hint';
    hintSpan.setAttribute('aria-hidden', 'true');
    hintSpan.innerHTML =
      '<svg width="11" height="11" viewBox="0 0 24 24" fill="currentColor">' +
      '<path d="M 11 3.2 C 11 2.85 10.7 2.65 10.35 2.75 L 4.6 4.45 C 3.9 4.66 3.5 5.28 3.5 6.0 V 9.8 C 3.5 10.46 4.04 11 4.7 11 H 9.8 C 10.46 11 11 10.46 11 9.8 Z"/>' +
      '<path d="M 13 3.2 C 13 2.85 13.3 2.65 13.65 2.75 L 19.4 4.45 C 20.1 4.66 20.5 5.28 20.5 6.0 V 9.8 C 20.5 10.46 19.96 11 19.3 11 H 14.2 C 13.54 11 13 10.46 13 9.8 Z" opacity="0.72"/>' +
      '<path d="M 3.5 14.2 C 3.5 13.54 4.04 13 4.7 13 H 9.8 C 10.46 13 11 13.54 11 14.2 V 20.2 C 11 20.85 10.32 21.24 9.75 20.92 C 5.85 18.72 3.5 16.45 3.5 14.2 Z" opacity="0.72"/>' +
      '<path d="M 20.5 14.2 C 20.5 13.54 19.96 13 19.3 13 H 14.2 C 13.54 13 13 13.54 13 14.2 V 20.2 C 13 20.85 13.68 21.24 14.25 20.92 C 18.15 18.72 20.5 16.45 20.5 14.2 Z"/>' +
      '</svg>';

    titleRow.appendChild(titleSpan);
    titleRow.appendChild(hintSpan);
    brandText.appendChild(titleRow);

    if (subtitle) {
      const subSpan = document.createElement('span');
      subSpan.className = 'dfws-brand-subtitle';
      subSpan.textContent = subtitle;
      brandText.appendChild(subSpan);
    }

    brandBtn.appendChild(logo);
    brandBtn.appendChild(brandText);

    // Support both click and 450ms long-press on .dfws-brand-btn
    let pressTimer = 0;
    let longPressTriggered = false;
    let startX = 0;
    let startY = 0;

    const cancelPress = () => {
      if (pressTimer) {
        clearTimeout(pressTimer);
        pressTimer = 0;
      }
    };

    brandBtn.addEventListener('pointerdown', (event) => {
      if (event.pointerType === 'mouse' && event.button !== 0) return;
      longPressTriggered = false;
      startX = event.clientX;
      startY = event.clientY;
      cancelPress();
      pressTimer = setTimeout(() => {
        pressTimer = 0;
        longPressTriggered = true;
        DFWSShell.openAppSwitcher();
      }, LONG_PRESS_MS);
    });

    brandBtn.addEventListener('pointermove', (event) => {
      if (!pressTimer) return;
      if (Math.hypot(event.clientX - startX, event.clientY - startY) > 10) {
        cancelPress();
      }
    });

    brandBtn.addEventListener('pointerup', cancelPress);
    brandBtn.addEventListener('pointercancel', cancelPress);
    brandBtn.addEventListener('pointerleave', cancelPress);

    brandBtn.addEventListener('click', (event) => {
      if (longPressTriggered) {
        longPressTriggered = false;
        event.preventDefault();
        return;
      }
      if (typeof onBrandClick === 'function') {
        onBrandClick(event);
      } else {
        DFWSShell.openAppSwitcher();
      }
    });

    left.appendChild(brandBtn);
    header.appendChild(left);

    /* Center: Custom HTML or Search Input */
    const center = document.createElement('div');
    center.className = 'dfws-topbar-center';
    if (centerHtml) {
      _appendContent(center, centerHtml);
    } else if (search) {
      const sCfg = typeof search === 'object' ? search : {};
      const wrap = document.createElement('label');
      wrap.className = 'dfws-search';
      wrap.innerHTML =
        '<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><circle cx="11" cy="11" r="8"/><line x1="21" y1="21" x2="16.65" y2="16.65"/></svg>';
      const input = document.createElement('input');
      input.type = 'search';
      input.className = 'dfws-input';
      if (sCfg.id) input.id = sCfg.id;
      input.placeholder = sCfg.placeholder || 'Rechercher…';
      input.value = sCfg.value || '';
      input.setAttribute('aria-label', sCfg.ariaLabel || input.placeholder);
      if (typeof sCfg.onInput === 'function') {
        input.addEventListener('input', (e) => sCfg.onInput(e.target.value, e));
      }
      if (typeof sCfg.onSubmit === 'function') {
        input.addEventListener('keydown', (e) => {
          if (e.key === 'Enter') sCfg.onSubmit(e.target.value, e);
        });
      }
      wrap.appendChild(input);
      center.appendChild(wrap);
    }
    header.appendChild(center);

    /* Right: Action Buttons */
    const right = document.createElement('div');
    right.className = 'dfws-topbar-right';
    if (typeof actions === 'string' || actions instanceof Node) {
      _appendContent(right, actions);
    } else if (Array.isArray(actions)) {
      for (const act of actions) {
        if (!act) continue;
        if (act instanceof Node) {
          right.appendChild(act);
          continue;
        }
        const el = document.createElement(act.href ? 'a' : 'button');
        if (act.href) {
          el.href = act.href;
          if (act.target) el.target = act.target;
          if (act.rel) el.rel = act.rel;
        } else {
          el.type = 'button';
        }
        const iconMarkup = act.iconHtml
          ? act.iconHtml
          : act.icon
            ? `<span aria-hidden="true">${_escapeHtml(act.icon)}</span>`
            : '';
        const variant = act.variant ? ` dfws-btn--${act.variant}` : ' dfws-btn--ghost';
        const iconOnly = !act.label && iconMarkup ? ' dfws-btn--icon' : '';
        const sizeCls = act.size ? ` dfws-btn--${act.size}` : ' dfws-btn--sm';
        el.className = `dfws-btn${variant}${iconOnly}${sizeCls}${act.className ? ` ${act.className}` : ''}`;
        if (act.id) el.id = act.id;
        if (act.title) el.title = act.title;
        if (act.ariaLabel || act.title || act.label) {
          el.setAttribute('aria-label', act.ariaLabel || act.title || act.label);
        }
        el.innerHTML = `${iconMarkup}${act.label ? `<span>${_escapeHtml(act.label)}</span>` : ''}`;
        if (typeof act.onClick === 'function') {
          el.addEventListener('click', (e) => act.onClick(e));
        }
        right.appendChild(el);
      }
    }
    header.appendChild(right);

    container.appendChild(header);
    _refreshLiquidGlass();
    return header;
  },

  /**
   * Render the detached floating BottomBar with sliding + drag-to-scrub nav pill.
   * @param {HTMLElement|string} target
   * @param {Object} [options={}]
   * @returns {HTMLElement|null}
   */
  mountBottomBar(target, options = {}) {
    const container = _resolveTarget(target);
    if (!container) return null;

    const { tabs = [], activeTab, onTabChange } = options;

    _destroyNavPill();
    container.innerHTML = '';

    const nav = document.createElement('nav');
    nav.className = 'dfws-bottombar';
    nav.setAttribute('aria-label', 'Navigation principale');

    const visibleTabs = tabs.filter((t) => t && !t.hidden);
    const resolvedActive =
      activeTab && visibleTabs.some((t) => t.id === activeTab)
        ? activeTab
        : visibleTabs[0]?.id || '';

    for (const tab of tabs) {
      if (!tab) continue;
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = `dfws-nav-item${tab.id === resolvedActive ? ' is-active' : ''}`;
      btn.setAttribute('data-tab', tab.id);
      if (tab.hidden) btn.hidden = true;
      if (tab.ariaLabel || tab.label) {
        btn.setAttribute('aria-label', tab.ariaLabel || tab.label);
      }
      if (tab.id === resolvedActive) {
        btn.setAttribute('aria-current', 'page');
      }

      if (tab.iconHtml || tab.icon) {
        const iconSpan = document.createElement('span');
        iconSpan.className = 'dfws-nav-icon';
        iconSpan.setAttribute('aria-hidden', 'true');
        if (tab.iconHtml) {
          iconSpan.innerHTML = tab.iconHtml;
        } else {
          iconSpan.textContent = tab.icon;
        }
        btn.appendChild(iconSpan);
      }

      const labelSpan = document.createElement('span');
      labelSpan.className = 'dfws-nav-label';
      labelSpan.textContent = tab.label || tab.id;
      btn.appendChild(labelSpan);

      btn.addEventListener('click', () => {
        DFWSShell.setActiveTab(tab.id);
        if (typeof onTabChange === 'function') {
          onTabChange(tab.id, tab);
        }
      });

      nav.appendChild(btn);
    }

    container.appendChild(nav);
    _initNavPill(nav);
    _refreshLiquidGlass();
    return nav;
  },

  /**
   * Update the active bottombar tab and animate the sliding pill.
   * @param {string} tabId
   */
  setActiveTab(tabId) {
    if (!_nav) return;
    const items = _nav.querySelectorAll('.dfws-nav-item');
    let targetEl = null;
    items.forEach((item) => {
      const match = item.getAttribute('data-tab') === tabId;
      item.classList.toggle('is-active', match);
      if (match) {
        item.setAttribute('aria-current', 'page');
        targetEl = item;
      } else {
        item.removeAttribute('aria-current');
      }
    });
    _syncNavPill(false, targetEl);
  },

  /**
   * Load the ecosystem apps registry JSON with embedded fallback for file:// / offline use.
   * @param {string} [url]
   * @returns {Promise<Array>}
   */
  async loadAppsRegistry(url) {
    if (!url && Array.isArray(_registryCache)) {
      return _registryCache;
    }
    if (!url && _registryPromise) {
      return _registryPromise;
    }

    let resolvedUrl = url;
    if (!resolvedUrl) {
      try {
        resolvedUrl = new URL('../apps-registry.json', import.meta.url).href;
      } catch (_) {
        resolvedUrl = './apps-registry.json';
      }
    }

    const loader = (async () => {
      try {
        if (typeof fetch !== 'function') throw new Error('fetch unavailable');
        const res = await fetch(resolvedUrl, { cache: 'no-cache' });
        if (!res.ok) throw new Error(`HTTP ${res.status}`);
        const data = await res.json();
        const list = Array.isArray(data) ? data : Array.isArray(data?.apps) ? data.apps : null;
        if (list && list.length > 0) {
          _registryCache = list;
          return _registryCache;
        }
      } catch (_) {
        // Fallback ensures offline and file:// usage always succeeds
      }
      if (!Array.isArray(_registryCache)) {
        _registryCache = FALLBACK_APPS_REGISTRY.slice();
      }
      return _registryCache;
    })();

    if (!url) _registryPromise = loader;
    return loader;
  },

  /**
   * Open the DFW Ecosystem App Switcher overlay.
   * @returns {Promise<HTMLElement|null>}
   */
  async openAppSwitcher() {
    if (typeof document === 'undefined') return null;
    _bindGlobalEsc();

    const apps = await this.loadAppsRegistry();

    if (!_switcherOverlay || !_switcherOverlay.isConnected) {
      _switcherOverlay = document.createElement('div');
      _switcherOverlay.className = 'dfws-switcher-overlay';
      _switcherOverlay.hidden = true;
      _switcherOverlay.setAttribute('role', 'dialog');
      _switcherOverlay.setAttribute('aria-modal', 'true');
      _switcherOverlay.setAttribute('aria-label', 'Sélecteur d’applications DFW');

      const panel = document.createElement('div');
      panel.className = 'dfws-switcher';

      const header = document.createElement('div');
      header.className = 'dfws-switcher-header';

      const titleWrap = document.createElement('div');
      titleWrap.className = 'dfws-switcher-title-wrap';
      titleWrap.innerHTML =
        '<h2 class="dfws-switcher-title">Écosystème DFW</h2><p class="dfws-switcher-subtitle">Basculer vers une application DualsFWShield</p>';

      const headerActions = document.createElement('div');
      headerActions.className = 'dfws-switcher-header-actions';

      const storeApp = (apps || FALLBACK_APPS_REGISTRY).find((a) => a.id === 'dfwstore') || FALLBACK_APPS_REGISTRY[0];
      const currentAppId = _appId || document.documentElement.getAttribute('data-dfws-app') || '';
      if (storeApp && currentAppId !== 'dfwstore') {
        const storeBtn = document.createElement('a');
        storeBtn.className = 'dfws-btn dfws-btn--secondary dfws-btn--sm';
        storeBtn.href = _buildSyncRelayUrl(storeApp.url);
        storeBtn.target = '_blank';
        storeBtn.rel = 'noopener noreferrer';
        storeBtn.setAttribute('data-dfws-switcher-store', '');
        storeBtn.innerHTML = '<span>Store</span>';
        storeBtn.addEventListener('click', (e) => {
          storeBtn.href = _buildSyncRelayUrl(storeApp.url);
          _launchEcosystemApp(storeApp, e);
        });
        headerActions.appendChild(storeBtn);
      }

      const closeBtn = document.createElement('button');
      closeBtn.type = 'button';
      closeBtn.className = 'dfws-btn dfws-btn--ghost dfws-btn--icon dfws-btn--sm';
      closeBtn.setAttribute('data-dfws-switcher-close', '');
      closeBtn.setAttribute('aria-label', 'Fermer le sélecteur');
      closeBtn.innerHTML = '✕';
      closeBtn.addEventListener('click', () => this.closeAppSwitcher());

      headerActions.appendChild(closeBtn);
      header.appendChild(titleWrap);
      header.appendChild(headerActions);

      const searchWrap = document.createElement('label');
      searchWrap.className = 'dfws-search dfws-switcher-search';
      searchWrap.innerHTML =
        '<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><circle cx="11" cy="11" r="8"/><line x1="21" y1="21" x2="16.65" y2="16.65"/></svg>';
      const searchInput = document.createElement('input');
      searchInput.type = 'search';
      searchInput.className = 'dfws-input';
      searchInput.placeholder = 'Filtrer les applications…';
      searchInput.setAttribute('aria-label', 'Filtrer les applications DFW');
      searchWrap.appendChild(searchInput);

      const grid = document.createElement('div');
      grid.className = 'dfws-switcher-grid';

      searchInput.addEventListener('input', () => {
        _renderSwitcherGrid(grid, _registryCache || apps, searchInput.value);
      });

      panel.appendChild(header);
      panel.appendChild(searchWrap);
      panel.appendChild(grid);
      _switcherOverlay.appendChild(panel);

      _switcherOverlay.addEventListener('click', (event) => {
        if (event.target === _switcherOverlay) {
          this.closeAppSwitcher();
        }
      });

      document.body.appendChild(_switcherOverlay);
    }

    const grid = _switcherOverlay.querySelector('.dfws-switcher-grid');
    const searchInput = _switcherOverlay.querySelector('.dfws-switcher-search input');
    if (searchInput) searchInput.value = '';
    if (grid) _renderSwitcherGrid(grid, apps, '');

    _switcherOverlay.hidden = false;
    _syncModalOpenAttribute();
    _refreshLiquidGlass();

    if (searchInput && typeof window !== 'undefined' && window.innerWidth > 640 && window.matchMedia?.('(pointer: fine)').matches && !window.matchMedia?.('(pointer: coarse)').matches) {
      requestAnimationFrame(() => searchInput.focus());
    }

    return _switcherOverlay;
  },

  /**
   * Close the DFW Ecosystem App Switcher overlay.
   */
  closeAppSwitcher() {
    if (!_switcherOverlay) return;
    _switcherOverlay.hidden = true;
    _syncModalOpenAttribute();
    _refreshLiquidGlass();
  },

  /**
   * Open a universal DFWS modal dialog.
   * @param {Object} [options={}]
   * @param {string} [options.title='']
   * @param {string|Node|Array<Node|string>} [options.content='']
   * @param {string|Node|Array<Node|string>} [options.footer='']
   * @param {'sm'|'md'|'lg'|'xl'} [options.size='md']
   * @param {Function} [options.onClose]
   * @returns {HTMLElement|null} The created .dfws-modal-overlay element.
   */
  openModal({ title = '', content = '', footer = '', size = 'md', onClose = null } = {}) {
    if (typeof document === 'undefined') return null;
    _bindGlobalEsc();

    const overlay = document.createElement('div');
    overlay.className = 'dfws-modal-overlay';
    overlay.setAttribute('role', 'dialog');
    overlay.setAttribute('aria-modal', 'true');

    const modal = document.createElement('div');
    const sizeCls = size && size !== 'md' ? ` dfws-modal--${size}` : '';
    modal.className = `dfws-modal${sizeCls}`;

    const header = document.createElement('div');
    header.className = 'dfws-modal-header';

    const titleEl = document.createElement('h2');
    titleEl.className = 'dfws-modal-title';
    titleEl.textContent = title;

    const closeBtn = document.createElement('button');
    closeBtn.type = 'button';
    closeBtn.className = 'dfws-btn dfws-btn--ghost dfws-btn--icon dfws-btn--sm';
    closeBtn.setAttribute('aria-label', 'Fermer');
    closeBtn.innerHTML = '✕';
    closeBtn.addEventListener('click', () => this.closeModal(overlay));

    header.appendChild(titleEl);
    header.appendChild(closeBtn);
    modal.appendChild(header);

    const body = document.createElement('div');
    body.className = 'dfws-modal-body';
    _appendContent(body, content);
    modal.appendChild(body);

    if (footer) {
      const footerEl = document.createElement('div');
      footerEl.className = 'dfws-modal-footer';
      _appendContent(footerEl, footer);
      modal.appendChild(footerEl);
    }

    overlay.appendChild(modal);
    overlay.addEventListener('click', (event) => {
      if (event.target === overlay || event.target.closest('[data-dfws-modal-close]')) {
        this.closeModal(overlay);
      }
    });

    if (typeof onClose === 'function') {
      _modalCallbacks.set(overlay, onClose);
    }

    _openModals.push(overlay);
    document.body.appendChild(overlay);
    _syncModalOpenAttribute();
    _refreshLiquidGlass();

    requestAnimationFrame(() => closeBtn.focus());
    return overlay;
  },

  /**
   * Close a modal overlay (or the topmost open modal if omitted).
   * @param {HTMLElement} [overlayEl]
   */
  closeModal(overlayEl) {
    const target = overlayEl || _openModals[_openModals.length - 1];
    if (!target) return;

    const idx = _openModals.indexOf(target);
    if (idx !== -1) {
      _openModals.splice(idx, 1);
    }

    const onClose = _modalCallbacks.get(target);
    if (onClose) {
      _modalCallbacks.delete(target);
      try {
        onClose(target);
      } catch (_) {}
    }

    target.hidden = true;
    target.remove();
    _syncModalOpenAttribute();
    _refreshLiquidGlass();
  },

  /**
   * Close all open modal overlays.
   */
  closeAllModals() {
    while (_openModals.length > 0) {
      this.closeModal(_openModals[_openModals.length - 1]);
    }
  },

  /**
   * Display a non-blocking toast notification.
   * @param {string} message
   * @param {Object} [options={}]
   * @param {'info'|'success'|'danger'|'warning'} [options.type='info']
   * @param {number} [options.duration=3000]
   * @returns {HTMLElement|null}
   */
  toast(message, { type = 'info', duration = 3000 } = {}) {
    if (typeof document === 'undefined') return null;
    const stack = _ensureToastStack();
    if (!stack) return null;

    const toastEl = document.createElement('div');
    toastEl.className = `dfws-toast dfws-toast--${type}`;
    toastEl.setAttribute('role', 'status');

    const dot = document.createElement('span');
    dot.className = 'dfws-toast-dot';
    dot.setAttribute('aria-hidden', 'true');

    const text = document.createElement('span');
    text.textContent = String(message ?? '');

    toastEl.appendChild(dot);
    toastEl.appendChild(text);
    stack.appendChild(toastEl);

    let dismissed = false;
    const dismiss = () => {
      if (dismissed) return;
      dismissed = true;
      toastEl.classList.add('is-leaving');
      setTimeout(() => {
        toastEl.remove();
      }, 180);
    };

    toastEl.dismiss = dismiss;
    toastEl.addEventListener('click', dismiss);

    if (duration > 0) {
      setTimeout(dismiss, duration);
    }

    return toastEl;
  }
};

if (typeof window !== 'undefined') {
  window.DFWSShell = DFWSShell;
}

export default DFWSShell;
