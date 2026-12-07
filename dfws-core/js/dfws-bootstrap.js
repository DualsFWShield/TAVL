/**
 * dfws-bootstrap.js — Synchronous Anti-FOUC Pre-Paint Bootstrapper for DFWS-Core.
 *
 * Include as a blocking `<script src="https://ui.dualsfwshield.be/DFWS-Core/js/dfws-bootstrap.js"></script>`
 * in `<head>` before stylesheets/render so `data-dfws-*` attributes, custom color overrides,
 * and cross-origin `?dfws_sync=` App Switcher tokens are applied prior to first paint.
 */
(function () {
  try {
    var root = document.documentElement;
    if (!root) return;

    var appId = (root.getAttribute('data-dfws-app') || 'dfws-app').trim();
    var storageKey = 'dfws_theme_v1_' + appId;
    var metaKey = 'dfws_theme_meta_v1_' + appId;
    var syncPrefKey = 'dfws_sync_pref_v1_' + appId;

    // 1. Consume optional ?dfws_sync=<base64url> relay token from App Switcher
    try {
      if (typeof window !== 'undefined' && window.location && window.location.search && window.location.search.indexOf('dfws_sync=') !== -1) {
        var url = new URL(window.location.href);
        var token = url.searchParams.get('dfws_sync');
        if (token) {
          url.searchParams.delete('dfws_sync');
          if (window.history && typeof window.history.replaceState === 'function') {
            window.history.replaceState(null, '', url.pathname + (url.search || '') + (url.hash || ''));
          }
          if (localStorage.getItem(syncPrefKey) !== '0') {
            var b64 = token.replace(/-/g, '+').replace(/_/g, '/');
            while (b64.length % 4) b64 += '=';
            var bin = atob(b64);
            var bytes = new Uint8Array(bin.length);
            for (var bi = 0; bi < bin.length; bi++) bytes[bi] = bin.charCodeAt(bi);
            var jsonStr = typeof TextDecoder === 'function' ? new TextDecoder().decode(bytes) : decodeURIComponent(escape(bin));
            var parsedToken = JSON.parse(jsonStr);
            if (parsedToken && typeof parsedToken === 'object') {
              var remoteOverrides = parsedToken.o && typeof parsedToken.o === 'object' ? parsedToken.o : {};
              var remoteTs = Number(parsedToken.t) || 0;
              var localMetaRaw = localStorage.getItem(metaKey);
              var localMeta = localMetaRaw ? JSON.parse(localMetaRaw) : null;
              var localTs = Number(localMeta && localMeta.updatedAt) || 0;
              if (!localTs || remoteTs > localTs) {
                if (Object.keys(remoteOverrides).length === 0) {
                  localStorage.removeItem(storageKey);
                } else {
                  localStorage.setItem(storageKey, JSON.stringify(remoteOverrides));
                }
                localStorage.setItem(metaKey, JSON.stringify({ updatedAt: remoteTs || Date.now() }));
              }
            }
          }
        }
      }
    } catch (_) {
      // Ignore malformed sync relay tokens
    }

    var defaultStyle = root.getAttribute('data-dfws-default-style') || 'standard';
    var defaultPreset = root.getAttribute('data-dfws-default-preset') || 'dark-gold';
    var defaultFont = root.getAttribute('data-dfws-default-font') || 'outfit';
    var defaultScale = root.getAttribute('data-dfws-default-scale') || 'md';
    var defaultRadius = root.getAttribute('data-dfws-default-radius') || 'default';
    var defaultDensity = root.getAttribute('data-dfws-default-density') || 'normal';
    var defaultGlass = root.getAttribute('data-dfws-default-glass-quality') || 'full';

    var raw = null;
    try {
      raw = localStorage.getItem(storageKey) || localStorage.getItem('dfws_theme_v1_shared');
    } catch (_) {}

    var saved = raw ? JSON.parse(raw) : null;
    if (!saved || typeof saved !== 'object') saved = {};

    var style = typeof saved.style === 'string' ? saved.style : defaultStyle;
    var preset = typeof saved.preset === 'string' ? saved.preset : defaultPreset;
    var font = typeof saved.font === 'string' ? saved.font : (style === 'nothing' ? 'nothing-dot' : defaultFont);
    var scale = typeof saved.scale === 'string' ? saved.scale : defaultScale;
    var radius = typeof saved.radius === 'string' ? saved.radius : defaultRadius;
    var density = typeof saved.density === 'string' ? saved.density : defaultDensity;
    var glassQuality = typeof saved.glassQuality === 'string' ? saved.glassQuality : defaultGlass;
    var motion = saved.reducedMotion === true ? 'reduced' : 'normal';
    var perf = typeof saved.perfMode === 'string' ? saved.perfMode : 'auto';

    var lightPresets = { light: true };
    var scheme = 'dark';
    if (preset === 'custom' && saved.customColors && typeof saved.customColors['--dfws-bg'] === 'string') {
      var hex = saved.customColors['--dfws-bg'].trim().replace('#', '');
      if (hex.length === 3) hex = hex[0] + hex[0] + hex[1] + hex[1] + hex[2] + hex[2];
      if (/^[0-9a-fA-F]{6}$/.test(hex)) {
        var r = parseInt(hex.slice(0, 2), 16) / 255;
        var g = parseInt(hex.slice(2, 4), 16) / 255;
        var b = parseInt(hex.slice(4, 6), 16) / 255;
        if (0.2126 * r + 0.7152 * g + 0.0722 * b > 0.55) scheme = 'light';
      }
    } else if (lightPresets[preset]) {
      scheme = 'light';
    }

    root.setAttribute('data-dfws-style', style);
    root.setAttribute('data-dfws-preset', preset);
    root.setAttribute('data-dfws-scheme', scheme);
    root.setAttribute('data-dfws-glass-quality', glassQuality);
    root.setAttribute('data-dfws-font', font);
    root.setAttribute('data-dfws-scale', scale);
    root.setAttribute('data-dfws-radius', radius);
    root.setAttribute('data-dfws-density', density);
    root.setAttribute('data-dfws-motion', motion);
    root.setAttribute('data-dfws-perf', perf);

    var scaleSizes = { sm: '92%', md: '100%', lg: '110%' };
    if (scaleSizes[scale]) {
      root.style.fontSize = scaleSizes[scale];
    }

    if (preset === 'custom' && saved.customColors && typeof saved.customColors === 'object') {
      var keys = Object.keys(saved.customColors);
      for (var i = 0; i < keys.length; i++) {
        var k = keys[i];
        if (k.indexOf('--dfws-') === 0 && typeof saved.customColors[k] === 'string') {
          root.style.setProperty(k, saved.customColors[k]);
        }
      }
    }
  } catch (_) {
    // Ignore storage or parse errors; DFWSEngine.init() will recover cleanly.
  }
})();
