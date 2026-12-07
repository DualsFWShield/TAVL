/**
 * dfws-engine.js — Standalone DFWS-Core Theme, Typography, Layout & Liquid Glass Engine.
 * Zero external dependencies. ES Module.
 *
 * Implements the "Default + Override" architecture:
 * - Reads app defaults from `init(options)` or `data-dfws-default-*` attributes on `<html>`.
 * - Persists user overrides in `localStorage` under `dfws_theme_v1_<appId>`.
 * - Embeds the dynamic Canvas 2D SDF + SVG displacement Liquid Glass refraction engine.
 * - Renders a reactive, self-contained Appearance settings panel (`renderSettingsPanel`).
 *
 * @module dfws-engine
 */

// ============================================================================
// Canonical Registries & Constants
// ============================================================================

/**
 * Available UI surface styles.
 */
export const DFWS_STYLES = {
    standard: {
        id: 'standard',
        label: 'Standard',
        description: 'Surfaces sombres ou claires classiques avec élévation douce.'
    },
    'liquid-glass': {
        id: 'liquid-glass',
        label: 'Liquid Glass (Apple)',
        description: 'Barres et modales en verre réfractif flottant au-dessus du contenu.'
    },
    nothing: {
        id: 'nothing',
        label: 'Nothing OS (Dot-Matrix)',
        description: 'Contraste pur, typographie matricielle et bordures nettes 1px.'
    },
    flat: {
        id: 'flat',
        label: 'Plat (Flat)',
        description: 'Design minimaliste sans ombres portées ni effets de profondeur.'
    },
    neon: {
        id: 'neon',
        label: 'Néon',
        description: 'Contours lumineux et lueurs d’accentuation haute visibilité.'
    }
};

/**
 * Customizable CSS variables exposed in the theme customizer and `.dfwstheme` files.
 */
export const DFWS_CUSTOMIZABLE_VARS = [
    { key: '--dfws-bg', label: 'Fond principal', group: 'background', default: '#0a0a0a' },
    { key: '--dfws-bg-elevated', label: 'Fond surélevé', group: 'background', default: '#111111' },
    { key: '--dfws-surface', label: 'Surface carte', group: 'surface', default: '#141414' },
    { key: '--dfws-surface-hover', label: 'Surface survol', group: 'surface', default: '#1f1f1f' },
    { key: '--dfws-surface-2', label: 'Surface imbriquée', group: 'surface', default: '#242424' },
    { key: '--dfws-border', label: 'Bordure', group: 'border', default: '#2d2d2d' },
    { key: '--dfws-border-strong', label: 'Bordure forte', group: 'border', default: '#424242' },
    { key: '--dfws-text', label: 'Texte principal', group: 'text', default: '#ffffff' },
    { key: '--dfws-text-secondary', label: 'Texte secondaire', group: 'text', default: '#b3b3b3' },
    { key: '--dfws-text-muted', label: 'Texte atténué', group: 'text', default: '#737373' },
    { key: '--dfws-accent', label: 'Accent principal', group: 'accent', default: '#FFC000' },
    { key: '--dfws-accent-secondary', label: 'Accent secondaire', group: 'accent', default: '#FF9900' },
    { key: '--dfws-success', label: 'Succès', group: 'status', default: '#2ecc71' },
    { key: '--dfws-warning', label: 'Avertissement', group: 'status', default: '#f59e0b' },
    { key: '--dfws-danger', label: 'Danger', group: 'status', default: '#e74c3c' }
];

/**
 * Built-in color presets (all hex values are 6-digit #rrggbb for native color inputs).
 */
export const DFWS_PRESETS = {
    'dark-gold': {
        id: 'dark-gold',
        name: 'Dark Gold',
        emoji: '🍺',
        scheme: 'dark',
        colors: {
            '--dfws-bg': '#0a0a0a',
            '--dfws-bg-elevated': '#111111',
            '--dfws-surface': '#141414',
            '--dfws-surface-hover': '#1f1f1f',
            '--dfws-surface-2': '#242424',
            '--dfws-border': '#2d2d2d',
            '--dfws-border-strong': '#424242',
            '--dfws-text': '#ffffff',
            '--dfws-text-secondary': '#b0b0b0',
            '--dfws-text-muted': '#767676',
            '--dfws-accent': '#FFC000',
            '--dfws-accent-secondary': '#FF9900',
            '--dfws-success': '#2ecc71',
            '--dfws-warning': '#f59e0b',
            '--dfws-danger': '#e74c3c'
        }
    },
    'deep-ocean': {
        id: 'deep-ocean',
        name: 'Deep Ocean',
        emoji: '🌊',
        scheme: 'dark',
        colors: {
            '--dfws-bg': '#020b14',
            '--dfws-bg-elevated': '#051220',
            '--dfws-surface': '#081828',
            '--dfws-surface-hover': '#0e2440',
            '--dfws-surface-2': '#122c4a',
            '--dfws-border': '#1a3a5c',
            '--dfws-border-strong': '#285585',
            '--dfws-text': '#cce5ff',
            '--dfws-text-secondary': '#7aaad9',
            '--dfws-text-muted': '#4d7aa8',
            '--dfws-accent': '#00bcd4',
            '--dfws-accent-secondary': '#0097a7',
            '--dfws-success': '#26a69a',
            '--dfws-warning': '#fbbf24',
            '--dfws-danger': '#ef5350'
        }
    },
    oled: {
        id: 'oled',
        name: 'OLED Pitch Black',
        emoji: '🖤',
        scheme: 'dark',
        colors: {
            '--dfws-bg': '#000000',
            '--dfws-bg-elevated': '#060608',
            '--dfws-surface': '#0a0a0c',
            '--dfws-surface-hover': '#141418',
            '--dfws-surface-2': '#1a1a20',
            '--dfws-border': '#1e1e24',
            '--dfws-border-strong': '#30303a',
            '--dfws-text': '#ffffff',
            '--dfws-text-secondary': '#a1a1aa',
            '--dfws-text-muted': '#71717a',
            '--dfws-accent': '#FFC000',
            '--dfws-accent-secondary': '#FF9900',
            '--dfws-success': '#2ecc71',
            '--dfws-warning': '#f59e0b',
            '--dfws-danger': '#e74c3c'
        }
    },
    cyberpunk: {
        id: 'cyberpunk',
        name: 'Cyberpunk Neon',
        emoji: '🌃',
        scheme: 'dark',
        colors: {
            '--dfws-bg': '#0a0014',
            '--dfws-bg-elevated': '#100020',
            '--dfws-surface': '#140028',
            '--dfws-surface-hover': '#1e003c',
            '--dfws-surface-2': '#26084a',
            '--dfws-border': '#3d1a5c',
            '--dfws-border-strong': '#5d288a',
            '--dfws-text': '#e0d0ff',
            '--dfws-text-secondary': '#a694cc',
            '--dfws-text-muted': '#78669e',
            '--dfws-accent': '#ff00ff',
            '--dfws-accent-secondary': '#00ffff',
            '--dfws-success': '#00ff88',
            '--dfws-warning': '#ffbe0b',
            '--dfws-danger': '#ff0044'
        }
    },
    forest: {
        id: 'forest',
        name: 'Forest',
        emoji: '🌲',
        scheme: 'dark',
        colors: {
            '--dfws-bg': '#0a110a',
            '--dfws-bg-elevated': '#0e170e',
            '--dfws-surface': '#111c11',
            '--dfws-surface-hover': '#1a2e1a',
            '--dfws-surface-2': '#203620',
            '--dfws-border': '#2d3d2d',
            '--dfws-border-strong': '#425c42',
            '--dfws-text': '#d4e8d4',
            '--dfws-text-secondary': '#8eb38e',
            '--dfws-text-muted': '#5e825e',
            '--dfws-accent': '#8bc34a',
            '--dfws-accent-secondary': '#4caf50',
            '--dfws-success': '#66bb6a',
            '--dfws-warning': '#fbc02d',
            '--dfws-danger': '#ef5350'
        }
    },
    blood: {
        id: 'blood',
        name: 'Blood Red',
        emoji: '🩸',
        scheme: 'dark',
        colors: {
            '--dfws-bg': '#0a0000',
            '--dfws-bg-elevated': '#120303',
            '--dfws-surface': '#1a0505',
            '--dfws-surface-hover': '#2a0a0a',
            '--dfws-surface-2': '#331010',
            '--dfws-border': '#3d1a1a',
            '--dfws-border-strong': '#5e2828',
            '--dfws-text': '#ffcccc',
            '--dfws-text-secondary': '#c28888',
            '--dfws-text-muted': '#8f5b5b',
            '--dfws-accent': '#ff3333',
            '--dfws-accent-secondary': '#cc0000',
            '--dfws-success': '#4caf50',
            '--dfws-warning': '#ff9800',
            '--dfws-danger': '#ff0000'
        }
    },
    sunset: {
        id: 'sunset',
        name: 'Sunset',
        emoji: '🌅',
        scheme: 'dark',
        colors: {
            '--dfws-bg': '#120808',
            '--dfws-bg-elevated': '#180b09',
            '--dfws-surface': '#1e0e0a',
            '--dfws-surface-hover': '#2d1810',
            '--dfws-surface-2': '#381e15',
            '--dfws-border': '#3d2219',
            '--dfws-border-strong': '#5e3527',
            '--dfws-text': '#ffe0cc',
            '--dfws-text-secondary': '#c49678',
            '--dfws-text-muted': '#8f6950',
            '--dfws-accent': '#ff6b35',
            '--dfws-accent-secondary': '#e64a19',
            '--dfws-success': '#66bb6a',
            '--dfws-warning': '#ffb300',
            '--dfws-danger': '#d32f2f'
        }
    },
    light: {
        id: 'light',
        name: 'Mousse Claire',
        emoji: '☀️',
        scheme: 'light',
        colors: {
            '--dfws-bg': '#f5f2eb',
            '--dfws-bg-elevated': '#faf8f4',
            '--dfws-surface': '#ffffff',
            '--dfws-surface-hover': '#ebe5d8',
            '--dfws-surface-2': '#f0ece1',
            '--dfws-border': '#ddd5c5',
            '--dfws-border-strong': '#bfb39d',
            '--dfws-text': '#1c1917',
            '--dfws-text-secondary': '#57534e',
            '--dfws-text-muted': '#78716c',
            '--dfws-accent': '#d97706',
            '--dfws-accent-secondary': '#b45309',
            '--dfws-success': '#16a34a',
            '--dfws-warning': '#d97706',
            '--dfws-danger': '#dc2626'
        }
    },
    trappist: {
        id: 'trappist',
        name: 'Abbaye Trappiste',
        emoji: '⛪',
        scheme: 'dark',
        colors: {
            '--dfws-bg': '#120d0a',
            '--dfws-bg-elevated': '#17110d',
            '--dfws-surface': '#1d1510',
            '--dfws-surface-hover': '#2a1e16',
            '--dfws-surface-2': '#33251b',
            '--dfws-border': '#3a2a1e',
            '--dfws-border-strong': '#573f2d',
            '--dfws-text': '#f7ede2',
            '--dfws-text-secondary': '#b8a089',
            '--dfws-text-muted': '#8a745f',
            '--dfws-accent': '#d4a843',
            '--dfws-accent-secondary': '#b8860b',
            '--dfws-success': '#4caf50',
            '--dfws-warning': '#e6a23c',
            '--dfws-danger': '#e05252'
        }
    },
    ipa: {
        id: 'ipa',
        name: 'Houblon IPA',
        emoji: '🌿',
        scheme: 'dark',
        colors: {
            '--dfws-bg': '#09120c',
            '--dfws-bg-elevated': '#0d1911',
            '--dfws-surface': '#122016',
            '--dfws-surface-hover': '#1a2f20',
            '--dfws-surface-2': '#213a28',
            '--dfws-border': '#233d2b',
            '--dfws-border-strong': '#345c40',
            '--dfws-text': '#ecfdf5',
            '--dfws-text-secondary': '#94b8a0',
            '--dfws-text-muted': '#648570',
            '--dfws-accent': '#a3e635',
            '--dfws-accent-secondary': '#65a30d',
            '--dfws-success': '#22c55e',
            '--dfws-warning': '#eab308',
            '--dfws-danger': '#ef4444'
        }
    },
    nord: {
        id: 'nord',
        name: 'Nordic Frost',
        emoji: '❄️',
        scheme: 'dark',
        colors: {
            '--dfws-bg': '#2e3440',
            '--dfws-bg-elevated': '#353c4a',
            '--dfws-surface': '#3b4252',
            '--dfws-surface-hover': '#434c5e',
            '--dfws-surface-2': '#4c566a',
            '--dfws-border': '#4c566a',
            '--dfws-border-strong': '#616e88',
            '--dfws-text': '#eceff4',
            '--dfws-text-secondary': '#d8dee9',
            '--dfws-text-muted': '#9aa5b8',
            '--dfws-accent': '#88c0d0',
            '--dfws-accent-secondary': '#81a1c1',
            '--dfws-success': '#a3be8c',
            '--dfws-warning': '#ebcb8b',
            '--dfws-danger': '#bf616a'
        }
    },
    stout: {
        id: 'stout',
        name: 'Imperial Stout',
        emoji: '☕',
        scheme: 'dark',
        colors: {
            '--dfws-bg': '#0e0907',
            '--dfws-bg-elevated': '#140e0b',
            '--dfws-surface': '#1a120e',
            '--dfws-surface-hover': '#281b15',
            '--dfws-surface-2': '#33231b',
            '--dfws-border': '#38251d',
            '--dfws-border-strong': '#54382c',
            '--dfws-text': '#f5ebe0',
            '--dfws-text-secondary': '#b59d8d',
            '--dfws-text-muted': '#856e60',
            '--dfws-accent': '#e09f3e',
            '--dfws-accent-secondary': '#9e2a2b',
            '--dfws-success': '#52b788',
            '--dfws-warning': '#f4a261',
            '--dfws-danger': '#e63946'
        }
    },
    nothing: {
        id: 'nothing',
        name: 'Nothing OS',
        emoji: '●',
        scheme: 'dark',
        colors: {
            '--dfws-bg': '#000000',
            '--dfws-bg-elevated': '#0a0a0a',
            '--dfws-surface': '#121212',
            '--dfws-surface-hover': '#1f1f1f',
            '--dfws-surface-2': '#1a1a1a',
            '--dfws-border': '#262626',
            '--dfws-border-strong': '#333333',
            '--dfws-text': '#ffffff',
            '--dfws-text-secondary': '#b3b3b3',
            '--dfws-text-muted': '#666666',
            '--dfws-accent': '#D71920',
            '--dfws-accent-secondary': '#ffffff',
            '--dfws-success': '#ffffff',
            '--dfws-warning': '#D71920',
            '--dfws-danger': '#D71920'
        }
    },
    'iris-void': {
        id: 'iris-void',
        name: 'Iris Void',
        emoji: '🔮',
        scheme: 'dark',
        colors: {
            '--dfws-bg': '#08080f',
            '--dfws-bg-elevated': '#0e0e18',
            '--dfws-surface': '#13131f',
            '--dfws-surface-hover': '#1a1a28',
            '--dfws-surface-2': '#222233',
            '--dfws-border': '#26263a',
            '--dfws-border-strong': '#383854',
            '--dfws-text': '#f0f0f5',
            '--dfws-text-secondary': '#a1a1b8',
            '--dfws-text-muted': '#8b8ba7',
            '--dfws-accent': '#8b5cf6',
            '--dfws-accent-secondary': '#22d3ee',
            '--dfws-success': '#34d399',
            '--dfws-warning': '#fbbf24',
            '--dfws-danger': '#ef4444'
        }
    }
};

/**
 * Available font families with automatic Google Fonts stylesheet injection.
 */
export const DFWS_FONTS = {
    outfit: {
        id: 'outfit',
        label: 'Outfit (Défaut)',
        main: '"Outfit", system-ui, -apple-system, sans-serif',
        display: '"Outfit", system-ui, -apple-system, sans-serif',
        mono: '"JetBrains Mono", ui-monospace, SFMono-Regular, monospace',
        url: 'https://fonts.googleapis.com/css2?family=Outfit:wght@300;400;500;600;700&display=swap'
    },
    inter: {
        id: 'inter',
        label: 'Inter',
        main: '"Inter", system-ui, -apple-system, sans-serif',
        display: '"Inter", system-ui, -apple-system, sans-serif',
        mono: '"JetBrains Mono", ui-monospace, SFMono-Regular, monospace',
        url: 'https://fonts.googleapis.com/css2?family=Inter:wght@300;400;500;600;700&display=swap'
    },
    system: {
        id: 'system',
        label: 'Police Système',
        main: 'system-ui, -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif',
        display: 'system-ui, -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif',
        mono: 'ui-monospace, SFMono-Regular, Menlo, Consolas, monospace',
        url: null
    },
    roboto: {
        id: 'roboto',
        label: 'Roboto',
        main: '"Roboto", system-ui, -apple-system, sans-serif',
        display: '"Roboto", system-ui, -apple-system, sans-serif',
        mono: '"JetBrains Mono", ui-monospace, SFMono-Regular, monospace',
        url: 'https://fonts.googleapis.com/css2?family=Roboto:wght@300;400;500;700&display=swap'
    },
    poppins: {
        id: 'poppins',
        label: 'Poppins',
        main: '"Poppins", system-ui, -apple-system, sans-serif',
        display: '"Poppins", system-ui, -apple-system, sans-serif',
        mono: '"JetBrains Mono", ui-monospace, SFMono-Regular, monospace',
        url: 'https://fonts.googleapis.com/css2?family=Poppins:wght@300;400;500;600;700&display=swap'
    },
    'space-grotesk': {
        id: 'space-grotesk',
        label: 'Space Grotesk',
        main: '"Space Grotesk", system-ui, -apple-system, sans-serif',
        display: '"Space Grotesk", system-ui, -apple-system, sans-serif',
        mono: '"JetBrains Mono", ui-monospace, SFMono-Regular, monospace',
        url: 'https://fonts.googleapis.com/css2?family=Space+Grotesk:wght@400;500;600;700&display=swap'
    },
    montserrat: {
        id: 'montserrat',
        label: 'Montserrat',
        main: '"Montserrat", system-ui, -apple-system, sans-serif',
        display: '"Montserrat", system-ui, -apple-system, sans-serif',
        mono: '"JetBrains Mono", ui-monospace, SFMono-Regular, monospace',
        url: 'https://fonts.googleapis.com/css2?family=Montserrat:wght@400;500;600;700&display=swap'
    },
    'jetbrains-mono': {
        id: 'jetbrains-mono',
        label: 'JetBrains Mono',
        main: '"JetBrains Mono", ui-monospace, SFMono-Regular, monospace',
        display: '"JetBrains Mono", ui-monospace, SFMono-Regular, monospace',
        mono: '"JetBrains Mono", ui-monospace, SFMono-Regular, monospace',
        url: 'https://fonts.googleapis.com/css2?family=JetBrains+Mono:wght@400;500;600;700&display=swap'
    },
    'nothing-dot': {
        id: 'nothing-dot',
        label: 'Doto / Space Grotesk (Nothing OS)',
        main: '"NType82", "NType 82", "Space Grotesk", "Inter", system-ui, -apple-system, sans-serif',
        display: '"NDot55", "NDot57", "Doto", "Space Mono", ui-monospace, monospace',
        mono: '"NType 82 Mono", "JetBrains Mono", "Space Mono", ui-monospace, monospace',
        url: 'https://fonts.googleapis.com/css2?family=Doto:wght@500;700;900&family=JetBrains+Mono:wght@400;500;700&family=Space+Grotesk:wght@400;500;700&display=swap'
    }
};

/**
 * Typography scale options.
 */
export const DFWS_SCALES = {
    sm: { id: 'sm', label: 'Petite (92%)', size: '92%', scale: 0.92 },
    md: { id: 'md', label: 'Normale (100%)', size: '100%', scale: 1 },
    lg: { id: 'lg', label: 'Grande (110%)', size: '110%', scale: 1.1 }
};

/**
 * Card & container corner radius options.
 */
export const DFWS_RADII = {
    sharp: { id: 'sharp', label: 'Carré (8px)', radius: '8px', sm: '4px', md: '8px', lg: '12px' },
    default: { id: 'default', label: 'Standard (16px)', radius: '16px', sm: '8px', md: '12px', lg: '20px' },
    round: { id: 'round', label: 'Arrondi (24px)', radius: '24px', sm: '12px', md: '16px', lg: '28px' }
};

/**
 * Responsive grid density options.
 */
export const DFWS_DENSITIES = {
    compact: { id: 'compact', label: 'Compact (plus de cartes)', minWidth: '145px', gap: '10px' },
    normal: { id: 'normal', label: 'Standard', minWidth: '175px', gap: '14px' },
    comfortable: { id: 'comfortable', label: 'Confort (grandes cartes)', minWidth: '220px', gap: '18px' }
};

/**
 * Liquid Glass quality presets.
 */
export const DFWS_GLASS_QUALITIES = {
    full: { id: 'full', label: 'Complet (Réfraction SVG)' },
    light: { id: 'light', label: 'Allégé (Performance)' }
};

const DFWS_PERF_MODES = {
    auto: { id: 'auto', label: 'Auto' },
    low: { id: 'low', label: 'Fluide (Effets réduits)' },
    high: { id: 'high', label: 'Max (FX complets)' }
};

const STORAGE_PREFIX = 'dfws_theme_v1_';
const META_STORAGE_PREFIX = 'dfws_theme_meta_v1_';
const SYNC_PREF_PREFIX = 'dfws_sync_pref_v1_';
const SHARED_STORAGE_KEY = 'dfws_theme_v1_shared';
const DEFAULT_SYNC_HUB_URL = 'https://ui.dualsfwshield.be/DFWS-Core/sync-hub.html';
const SYNC_CHANNEL = 'dfws-sync-v1';
const SYNC_BC_NAME = 'dfws-theme-sync-v1';
const SVG_CONTAINER_ID = 'dfws-liquid-glass-svg';
const SVG_FILTER_ID = 'dfws-lg-refract';

const LEGACY_COLOR_MAP = {
    '--bg-dark': '--dfws-bg',
    '--bg-card': '--dfws-surface',
    '--bg-card-hover': '--dfws-surface-hover',
    '--text-primary': '--dfws-text',
    '--text-secondary': '--dfws-text-secondary',
    '--accent-gold': '--dfws-accent',
    '--accent-amber': '--dfws-accent-secondary',
    '--border-color': '--dfws-border',
    '--success': '--dfws-success',
    '--danger': '--dfws-danger'
};

const LEGACY_STYLE_MAP = {
    'default': 'standard',
    'glass': 'liquid-glass',
    'nothing': 'nothing',
    'flat': 'flat',
    'neon': 'neon'
};

const LEGACY_FONT_MAP = {
    'default': 'outfit',
    'space_grotesk': 'space-grotesk',
    'jetbrains': 'jetbrains-mono',
    'dotgothic': 'nothing-dot'
};

const LEGACY_PRESET_MAP = {
    'default': 'dark-gold',
    'ocean': 'deep-ocean'
};

// ============================================================================
// Color & Utility Helpers
// ============================================================================

/**
 * Normalize a 3-digit or 6-digit hex color to lowercase `#rrggbb`.
 * Returns null if invalid.
 * @param {string} hex
 * @returns {string|null}
 */
function _normalizeHex(hex) {
    if (typeof hex !== 'string') return null;
    let clean = hex.trim();
    if (!clean.startsWith('#')) clean = `#${clean}`;
    if (/^#[0-9a-fA-F]{3}$/.test(clean)) {
        clean = `#${clean[1]}${clean[1]}${clean[2]}${clean[2]}${clean[3]}${clean[3]}`;
    }
    if (!/^#[0-9a-fA-F]{6}$/.test(clean)) return null;
    return clean.toLowerCase();
}

/**
 * Parse `#rrggbb` into RGB components [0..255].
 * @param {string} hex
 * @returns {{ r: number, g: number, b: number }|null}
 */
function _hexToRgb(hex) {
    const norm = _normalizeHex(hex);
    if (!norm) return null;
    return {
        r: parseInt(norm.slice(1, 3), 16),
        g: parseInt(norm.slice(3, 5), 16),
        b: parseInt(norm.slice(5, 7), 16)
    };
}

/**
 * Compute relative luminance (0..1) of a hex color.
 * @param {string} hex
 * @returns {number}
 */
function _relativeLuminance(hex) {
    const rgb = _hexToRgb(hex);
    if (!rgb) return 0;
    return (0.2126 * (rgb.r / 255)) + (0.7152 * (rgb.g / 255)) + (0.0722 * (rgb.b / 255));
}

/**
 * Determine whether a hex color is perceived as light (luminance > 0.55).
 * @param {string} hex
 * @returns {boolean}
 */
function _isLightColor(hex) {
    return _relativeLuminance(hex) > 0.55;
}

/**
 * Compute accessible foreground contrast color (`#0a0a0a` or `#ffffff`) for a background hex.
 * @param {string} hex
 * @returns {string}
 */
function _computeContrastColor(hex) {
    return _relativeLuminance(hex) > 0.52 ? '#0a0a0a' : '#ffffff';
}

/**
 * Convert a hex color to `rgba(r, g, b, alpha)`.
 * @param {string} hex
 * @param {number} alpha
 * @param {string} fallback
 * @returns {string}
 */
function _hexToRgba(hex, alpha, fallback) {
    const rgb = _hexToRgb(hex);
    if (!rgb) return fallback;
    return `rgba(${rgb.r}, ${rgb.g}, ${rgb.b}, ${alpha})`;
}

/**
 * Shift a hex color brightness by delta (-255..255).
 * @param {string} hex
 * @param {number} delta
 * @returns {string}
 */
function _adjustHex(hex, delta) {
    const rgb = _hexToRgb(hex);
    if (!rgb) return hex;
    const clamp = (v) => Math.max(0, Math.min(255, Math.round(v)));
    const toHex = (v) => clamp(v).toString(16).padStart(2, '0');
    return `#${toHex(rgb.r + delta)}${toHex(rgb.g + delta)}${toHex(rgb.b + delta)}`;
}

/**
 * Safely escape HTML text for template interpolation.
 * @param {string} value
 * @returns {string}
 */
function _escapeHtml(value) {
    return String(value ?? '')
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;')
        .replace(/'/g, '&#39;');
}

/**
 * Ensure a `<link rel="stylesheet">` is injected once in `<head>`.
 * @param {string} id
 * @param {string} href
 */
function _ensureStylesheetLink(id, href) {
    if (typeof document === 'undefined' || !href) return;
    if (document.getElementById(id)) return;
    const target = document.head || document.documentElement;
    if (!target) return;
    const link = document.createElement('link');
    link.id = id;
    link.rel = 'stylesheet';
    link.href = href;
    target.appendChild(link);
}

/**
 * Decode UTF-8 base64 string safely across browsers.
 * @param {string} b64
 * @returns {string}
 */
function _decodeBase64Utf8(b64) {
    const binary = atob(b64);
    if (typeof TextDecoder === 'function') {
        const bytes = new Uint8Array(binary.length);
        for (let i = 0; i < binary.length; i++) {
            bytes[i] = binary.charCodeAt(i);
        }
        return new TextDecoder().decode(bytes);
    }
    return decodeURIComponent(escape(binary));
}

function _encodeBase64UrlUtf8(str) {
    let binary = '';
    if (typeof TextEncoder === 'function') {
        const bytes = new TextEncoder().encode(str);
        for (let i = 0; i < bytes.length; i++) {
            binary += String.fromCharCode(bytes[i]);
        }
    } else {
        binary = unescape(encodeURIComponent(str));
    }
    return btoa(binary).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
}

function _decodeBase64UrlUtf8(token) {
    let b64 = String(token || '').replace(/-/g, '+').replace(/_/g, '/');
    while (b64.length % 4) b64 += '=';
    return _decodeBase64Utf8(b64);
}

// ============================================================================
// Embedded Dynamic Liquid Glass Engine
// Adapted from nikdelvin/liquid-glass (MIT License) & rustdex/js/liquid-glass.js
// ============================================================================

const LG_FILTER_CACHE_MAX = 64;
const LG_MAX_MAP_DIM = 240;
const LG_LARGE_SURFACE_AREA = 140000;

const _lgMapCache = new Map();
const _lgFilterCache = new Map();

let _lgMapCanvas = null;
let _lgMapCtx = null;
let _lgMapImageData = null;

let _lgActive = false;
let _lgQuality = 'full';
let _lgRafId = 0;
let _lgResizeObserver = null;
let _lgMutationObserver = null;
let _lgWindowResizeBound = false;
const _lgObservedEls = new Set();
const _lgStyledEls = new Set();
const _lgCustomTargets = [];

let _supportsRefraction = null;
let _lgPointerBound = false;
let _lgPointerRafId = 0;
let _lgLastPointerX = 50;
let _lgLastPointerY = 18;

const LG_TARGETS_FULL = [
    {
        selector: '.dfws-bottombar, [data-dfws-glass="bar"], [data-dfws-glass="bottombar"]',
        depth: 11,
        strength: 58,
        chromaticAberration: 3,
        blur: 2.5,
        saturate: 1.78,
        brightness: 1.06
    },
    {
        selector: '.dfws-topbar, [data-dfws-glass="topbar"], [data-dfws-glass="header"]',
        depth: 11,
        strength: 60,
        chromaticAberration: 3,
        blur: 2.5,
        saturate: 1.8,
        brightness: 1.06
    },
    {
        selector: '.dfws-search--floating:not([hidden]), [data-dfws-glass="floating"]',
        depth: 9,
        strength: 46,
        chromaticAberration: 2,
        blur: 3,
        saturate: 1.68,
        brightness: 1.05
    },
    {
        selector: '.dfws-toast, [data-dfws-glass="toast"]',
        depth: 10,
        strength: 48,
        chromaticAberration: 2,
        blur: 2.5,
        saturate: 1.75,
        brightness: 1.05
    },
    {
        selector: '.dfws-modal, .dfws-switcher, [data-dfws-glass="modal"]',
        depth: 14,
        strength: 66,
        chromaticAberration: 3,
        blur: 3.5,
        saturate: 1.8,
        brightness: 1.05
    }
];

const LG_TARGETS_LIGHT = [
    {
        selector: '.dfws-bottombar, [data-dfws-glass="bar"], [data-dfws-glass="bottombar"]',
        depth: 11,
        strength: 52,
        chromaticAberration: 0,
        blur: 2.5,
        saturate: 1.72,
        brightness: 1.05
    },
    {
        selector: '.dfws-topbar, [data-dfws-glass="topbar"], [data-dfws-glass="header"]',
        depth: 11,
        strength: 52,
        chromaticAberration: 0,
        blur: 2.5,
        saturate: 1.72,
        brightness: 1.05
    },
    {
        selector: '.dfws-search--floating:not([hidden]), [data-dfws-glass="floating"]',
        depth: 9,
        strength: 44,
        chromaticAberration: 0,
        blur: 3,
        saturate: 1.65,
        brightness: 1.05
    },
    {
        selector: '.dfws-toast, [data-dfws-glass="toast"]',
        depth: 9,
        strength: 40,
        chromaticAberration: 0,
        blur: 2.5,
        saturate: 1.68,
        brightness: 1.05
    }
];

/**
 * Dynamically inject the hidden base SVG filter container (`#dfws-liquid-glass-svg`)
 * so host applications never have to duplicate Liquid Glass SVG markup in HTML.
 */
function _ensureLiquidGlassSvg() {
    if (typeof document === 'undefined') return null;
    let svg = document.getElementById(SVG_CONTAINER_ID);
    const parent = document.body || document.documentElement;
    if (!parent) return null;

    if (!svg) {
        const NS = 'http://www.w3.org/2000/svg';
        svg = document.createElementNS(NS, 'svg');
        svg.id = SVG_CONTAINER_ID;
        svg.setAttribute('aria-hidden', 'true');
        svg.setAttribute('style', 'position:fixed;width:0;height:0;pointer-events:none;opacity:0');

        const defs = document.createElementNS(NS, 'defs');
        const filter = document.createElementNS(NS, 'filter');
        filter.id = SVG_FILTER_ID;
        filter.setAttribute('color-interpolation-filters', 'sRGB');

        const blur = document.createElementNS(NS, 'feGaussianBlur');
        blur.setAttribute('in', 'SourceGraphic');
        blur.setAttribute('stdDeviation', '2.5');
        blur.setAttribute('result', 'blur');

        const matrix = document.createElementNS(NS, 'feColorMatrix');
        matrix.setAttribute('in', 'blur');
        matrix.setAttribute('type', 'saturate');
        matrix.setAttribute('values', '1.75');

        filter.appendChild(blur);
        filter.appendChild(matrix);
        defs.appendChild(filter);
        svg.appendChild(defs);
        parent.appendChild(svg);
    } else if (document.body && svg.parentElement !== document.body) {
        document.body.appendChild(svg);
    }
    return svg;
}

/**
 * Check whether the browser supports SVG filter URLs inside CSS `backdrop-filter` (Chromium/Blink).
 * @returns {boolean}
 */
function supportsLiquidGlassRefraction() {
    if (_supportsRefraction !== null) return _supportsRefraction;
    if (typeof document === 'undefined') {
        _supportsRefraction = false;
        return false;
    }
    const testEl = document.createElement('div');
    testEl.style.cssText = 'backdrop-filter: url(#dfws-lg-refract)';
    _supportsRefraction =
        testEl.style.backdropFilter === 'url(#dfws-lg-refract)' ||
        testEl.style.backdropFilter === 'url("#dfws-lg-refract")';
    return _supportsRefraction;
}

function _lgNormalizeGeometry(height, width, radius, depth) {
    const w = Math.max(16, Math.round(Number(width) || 16));
    const h = Math.max(16, Math.round(Number(height) || 16));
    const d = Math.max(2, Math.min(Math.round(Number(depth) || 8), Math.floor(Math.min(w, h) / 3)));
    const r = Math.max(0, Math.min(Math.round(Number(radius) || 0), Math.floor(Math.min(w, h) / 2)));
    return { w, h, d, r };
}

function _lgCacheSet(map, key, value) {
    if (map.size >= LG_FILTER_CACHE_MAX) {
        const firstKey = map.keys().next().value;
        if (firstKey !== undefined) map.delete(firstKey);
    }
    map.set(key, value);
}

function _lgEnsureMapCanvas(mapW, mapH) {
    if (typeof document === 'undefined') return false;
    if (!_lgMapCanvas) {
        _lgMapCanvas = document.createElement('canvas');
        _lgMapCtx = _lgMapCanvas.getContext('2d');
    }
    if (!_lgMapCtx) return false;
    if (_lgMapCanvas.width !== mapW || _lgMapCanvas.height !== mapH || !_lgMapImageData) {
        _lgMapCanvas.width = mapW;
        _lgMapCanvas.height = mapH;
        _lgMapImageData = _lgMapCtx.createImageData(mapW, mapH);
    }
    return true;
}

/**
 * Generate a cached PNG convex-bezel normal displacement map using a rounded-rect SDF.
 * Keeps the central plateau strictly neutral (#808080) so interior typography stays sharp.
 * @param {{ height: number, width: number, radius: number, depth: number }} opts
 * @returns {string}
 */
function getDisplacementMap({ height, width, radius, depth }) {
    const { w, h, d, r } = _lgNormalizeGeometry(height, width, radius, depth);
    const maxDim = Math.max(w, h);
    const scale = maxDim > LG_MAX_MAP_DIM ? LG_MAX_MAP_DIM / maxDim : 1;
    const mapW = Math.max(16, Math.round(w * scale));
    const mapH = Math.max(16, Math.round(h * scale));
    const mapD = Math.max(2, Math.min(Math.round(d * scale), Math.floor(Math.min(mapW, mapH) / 3)));
    const mapR = Math.max(0, Math.min(Math.round(r * scale), Math.floor(Math.min(mapW, mapH) / 2)));

    const mapKey = `${mapW}x${mapH}:${mapR}:${mapD}`;
    const cached = _lgMapCache.get(mapKey);
    if (cached) return cached;

    if (_lgEnsureMapCanvas(mapW, mapH)) {
        const data = _lgMapImageData.data;
        const hx = mapW * 0.5;
        const hy = mapH * 0.5;
        const rc = Math.min(mapR, hx, hy);
        const bx = hx - rc;
        const by = hy - rc;
        const invD = 1 / mapD;

        for (let y = 0; y < mapH; y++) {
            const cy = (y + 0.5) - hy;
            const ay = cy < 0 ? -cy : cy;
            const qy = ay - by;
            const outY = qy > 0 ? qy : 0;
            const sy = cy >= 0 ? 1 : -1;

            for (let x = 0; x < mapW; x++) {
                const idx = (y * mapW + x) << 2;
                const cx = (x + 0.5) - hx;
                const ax = cx < 0 ? -cx : cx;
                const qx = ax - bx;
                const outX = qx > 0 ? qx : 0;

                const outsideDist = (outX > 0 || outY > 0) ? Math.hypot(outX, outY) : 0;
                const insideDist = Math.min(qx > qy ? qx : qy, 0);
                const distFromEdge = -(outsideDist + insideDist - rc);

                if (distFromEdge >= mapD || distFromEdge < -1.5) {
                    data[idx] = 128;
                    data[idx + 1] = 128;
                    data[idx + 2] = 128;
                    data[idx + 3] = 255;
                    continue;
                }

                let gx = 0;
                let gy = 0;
                if (outX > 0 || outY > 0) {
                    const invLen = outsideDist > 1e-6 ? 1 / outsideDist : 0;
                    gx = (cx >= 0 ? 1 : -1) * outX * invLen;
                    gy = sy * outY * invLen;
                } else if (qx > qy) {
                    gx = cx >= 0 ? 1 : -1;
                } else {
                    gy = sy;
                }

                const t = distFromEdge <= 0 ? 0 : distFromEdge * invD;
                const curvedT = Math.pow(t, 0.78);
                const mag = Math.pow(0.5 * (1 + Math.cos(Math.PI * curvedT)), 1.15);

                const rVal = Math.round(128 - gx * mag * 127);
                const gVal = Math.round(128 - gy * mag * 127);
                data[idx] = rVal < 0 ? 0 : (rVal > 255 ? 255 : rVal);
                data[idx + 1] = gVal < 0 ? 0 : (gVal > 255 ? 255 : gVal);
                data[idx + 2] = 128;
                data[idx + 3] = 255;
            }
        }

        _lgMapCtx.putImageData(_lgMapImageData, 0, 0);
        const pngUri = _lgMapCanvas.toDataURL('image/png');
        _lgCacheSet(_lgMapCache, mapKey, pngUri);
        return pngUri;
    }

    const svg = `<svg height="${mapH}" width="${mapW}" viewBox="0 0 ${mapW} ${mapH}" xmlns="http://www.w3.org/2000/svg">
    <rect x="0" y="0" height="${mapH}" width="${mapW}" rx="${mapR}" ry="${mapR}" fill="#808080" />
</svg>`;
    const fallbackUri = 'data:image/svg+xml;utf8,' + encodeURIComponent(svg);
    _lgCacheSet(_lgMapCache, mapKey, fallbackUri);
    return fallbackUri;
}

function _lgBuildColorMatrixValues(saturate, brightness) {
    const s = Number.isFinite(saturate) ? saturate : 1;
    const b = Number.isFinite(brightness) ? brightness : 1;
    const r0 = ((0.2126 + 0.7874 * s) * b).toFixed(4);
    const r1 = ((0.7152 - 0.7152 * s) * b).toFixed(4);
    const r2 = ((0.0722 - 0.0722 * s) * b).toFixed(4);
    const g0 = ((0.2126 - 0.2126 * s) * b).toFixed(4);
    const g1 = ((0.7152 + 0.2848 * s) * b).toFixed(4);
    const g2 = ((0.0722 - 0.0722 * s) * b).toFixed(4);
    const b0 = ((0.2126 - 0.2126 * s) * b).toFixed(4);
    const b1 = ((0.7152 - 0.7152 * s) * b).toFixed(4);
    const b2 = ((0.0722 + 0.9278 * s) * b).toFixed(4);
    return `${r0} ${r1} ${r2} 0 0  ${g0} ${g1} ${g2} 0 0  ${b0} ${b1} ${b2} 0 0  0 0 0 1 0`;
}

/**
 * Generate a cached SVG displacement filter data URI.
 * Uses 3-channel chromatic dispersion on compact chrome bars and 1-pass refraction
 * on large surfaces (> 140000px²) for smooth frame rates.
 * @param {object} opts
 * @returns {string}
 */
function getDisplacementFilter({
    height,
    width,
    radius,
    depth,
    strength = 100,
    chromaticAberration = 0,
    blur = 0,
    saturate = 1,
    brightness = 1
}) {
    const qW = Math.max(16, Math.round((Number(width) || 16) / 8) * 8);
    const qH = Math.max(16, Math.round((Number(height) || 16) / 8) * 8);
    const { w, h, d, r } = _lgNormalizeGeometry(qH, qW, radius, depth);
    const str = Math.max(0, Math.round(Number(strength) || 0));
    const cab = Math.max(0, Math.round(Number(chromaticAberration) || 0));
    const blr = Math.max(0, Number(blur) || 0);
    const sat = Number.isFinite(Number(saturate)) ? Number(saturate) : 1;
    const brt = Number.isFinite(Number(brightness)) ? Number(brightness) : 1;
    const isLargeSurface = w * h > LG_LARGE_SURFACE_AREA;

    const cacheKey = `${w}x${h}:${r}:${d}:${str}:${cab}:${blr}:${sat}:${brt}:${isLargeSurface ? 1 : 0}`;
    const cached = _lgFilterCache.get(cacheKey);
    if (cached) return cached;

    const mapHref = getDisplacementMap({ height: h, width: w, radius: r, depth: d });
    const useDispersion = cab > 0 && !isLargeSurface;

    const displacementStage = useDispersion
        ? `<feImage x="0" y="0" height="${h}" width="${w}" preserveAspectRatio="none" href="${mapHref}" result="displacementMap" />
            <feDisplacementMap in="SourceGraphic" in2="displacementMap" scale="${str + cab}" xChannelSelector="R" yChannelSelector="G" />
            <feColorMatrix type="matrix" values="1 0 0 0 0  0 0 0 0 0  0 0 0 0 0  0 0 0 1 0" result="displacedR" />
            <feDisplacementMap in="SourceGraphic" in2="displacementMap" scale="${str}" xChannelSelector="R" yChannelSelector="G" />
            <feColorMatrix type="matrix" values="0 0 0 0 0  0 1 0 0 0  0 0 0 0 0  0 0 0 1 0" result="displacedG" />
            <feDisplacementMap in="SourceGraphic" in2="displacementMap" scale="${Math.max(0, str - cab)}" xChannelSelector="R" yChannelSelector="G" />
            <feColorMatrix type="matrix" values="0 0 0 0 0  0 0 0 0 0  0 0 1 0 0  0 0 0 1 0" result="displacedB" />
            <feBlend in="displacedR" in2="displacedG" mode="screen" result="displacedRG" />
            <feBlend in="displacedRG" in2="displacedB" mode="screen" />`
        : `<feImage x="0" y="0" height="${h}" width="${w}" preserveAspectRatio="none" href="${mapHref}" result="displacementMap" />
            <feDisplacementMap in="SourceGraphic" in2="displacementMap" scale="${str}" xChannelSelector="R" yChannelSelector="G" />`;

    const blurStage = blr > 0
        ? `\n            <feGaussianBlur stdDeviation="${blr}" edgeMode="duplicate" />`
        : '';

    const needsColorMatrix = sat !== 1 || brt !== 1;
    const colorStage = needsColorMatrix
        ? `\n            <feColorMatrix type="matrix" values="${_lgBuildColorMatrixValues(sat, brt)}" />`
        : '';

    const svg = `<svg height="${h}" width="${w}" viewBox="0 0 ${w} ${h}" xmlns="http://www.w3.org/2000/svg">
    <defs>
        <filter id="displace" color-interpolation-filters="sRGB">
            ${displacementStage}${blurStage}${colorStage}
        </filter>
    </defs>
</svg>`;

    const result = 'data:image/svg+xml;utf8,' + encodeURIComponent(svg) + '#displace';
    _lgCacheSet(_lgFilterCache, cacheKey, result);
    return result;
}

function _lgCleanupModalBackdrop(el) {
    if (!el) return;
    el.classList.remove('dfws-lg-has-backdrop');
    if (el.__dfwsLgBackdrop) {
        el.__dfwsLgBackdrop.remove();
        delete el.__dfwsLgBackdrop;
    }
}

function _lgSyncModalBackdrop(el, rect, cs, backdropVal) {
    const parent = el.parentElement;
    if (!parent) return;

    let backdrop = el.__dfwsLgBackdrop;
    if (!backdrop || !backdrop.isConnected || backdrop.parentElement !== parent) {
        if (backdrop) backdrop.remove();
        backdrop = document.createElement('div');
        backdrop.className = 'dfws-lg-modal-backdrop';
        backdrop.setAttribute('aria-hidden', 'true');
        parent.insertBefore(backdrop, el);
        el.__dfwsLgBackdrop = backdrop;
    }

    const width = Math.round(rect.width);
    const height = Math.round(rect.height);
    const left = Math.round(rect.left);
    const top = Math.round(rect.top);
    const borderRadius = cs.borderRadius || `${parseFloat(cs.borderTopLeftRadius) || 24}px`;
    const rectKey = `${left},${top},${width},${height},${borderRadius}`;

    if (backdrop.__dfwsLgRectKey !== rectKey) {
        backdrop.style.left = `${left}px`;
        backdrop.style.top = `${top}px`;
        backdrop.style.width = `${width}px`;
        backdrop.style.height = `${height}px`;
        backdrop.style.borderRadius = borderRadius;
        backdrop.__dfwsLgRectKey = rectKey;
    }

    if (backdrop.__dfwsLgFilter !== backdropVal) {
        backdrop.style.setProperty('--dfws-lg-backdrop-filter', backdropVal);
        backdrop.__dfwsLgFilter = backdropVal;
    }

    el.classList.add('dfws-lg-has-backdrop');
    el.style.removeProperty('--dfws-lg-backdrop-filter');
}

function _lgIsScrollableModal(el, cs) {
    if (!el || !el.classList) return false;
    if (el.classList.contains('dfws-modal') || el.classList.contains('dfws-switcher')) return true;
    if (el.getAttribute('data-dfws-glass') === 'modal') {
        return cs.overflowY === 'auto' || cs.overflowY === 'scroll' || el.hasAttribute('data-dfws-glass-backdrop');
    }
    return false;
}

function _lgApplyToElement(el, cfg) {
    if (!el || !el.isConnected) return;
    if (el.closest('[hidden]')) return;

    if (_lgResizeObserver && !_lgObservedEls.has(el)) {
        _lgResizeObserver.observe(el);
        _lgObservedEls.add(el);
    }

    const rect = el.getBoundingClientRect();
    const width = Math.round(rect.width);
    const height = Math.round(rect.height);
    if (width < 16 || height < 16) return;

    const cs = getComputedStyle(el);
    if (cs.display === 'none' || cs.visibility === 'hidden') return;
    const parsedRadius = parseFloat(cs.borderTopLeftRadius);
    const radius = Number.isFinite(parsedRadius) ? Math.round(parsedRadius) : 16;
    const isLight = document.documentElement?.getAttribute('data-dfws-scheme') === 'light';
    const brightness = isLight ? Math.min(cfg.brightness, 1.05) : cfg.brightness;
    const isScrollableOverlay = _lgIsScrollableModal(el, cs);

    const qW = Math.round(width / 8) * 8;
    const qH = Math.round(height / 8) * 8;
    const posKey = isScrollableOverlay ? `:${Math.round(rect.left)}:${Math.round(rect.top)}` : '';
    const elemKey = `${qW}x${qH}:${radius}:${cfg.depth}:${cfg.strength}:${cfg.chromaticAberration}:${cfg.blur}:${cfg.saturate}:${brightness}${posKey}`;
    if (el.__dfwsLgKey === elemKey && (!isScrollableOverlay || (el.__dfwsLgBackdrop && el.__dfwsLgBackdrop.isConnected))) {
        return;
    }

    let backdropVal;
    if (supportsLiquidGlassRefraction()) {
        const filterUrl = getDisplacementFilter({
            height,
            width,
            radius,
            depth: cfg.depth,
            strength: cfg.strength,
            chromaticAberration: cfg.chromaticAberration,
            blur: cfg.blur,
            saturate: cfg.saturate,
            brightness
        });
        backdropVal = `url('${filterUrl}')`;
    } else {
        const fallbackBlur = Math.max(16, Math.round(cfg.blur * 4));
        backdropVal = `blur(${fallbackBlur}px) saturate(${Math.max(1.8, cfg.saturate)}) brightness(${brightness})`;
    }

    if (isScrollableOverlay) {
        _lgSyncModalBackdrop(el, rect, cs, backdropVal);
    } else {
        el.style.setProperty('--dfws-lg-backdrop-filter', backdropVal);
    }

    el.__dfwsLgKey = elemKey;
    _lgStyledEls.add(el);
}

function _lgResolvedTargets() {
    const base = _lgQuality === 'light' ? LG_TARGETS_LIGHT : LG_TARGETS_FULL;
    if (_lgCustomTargets.length === 0) return base;
    const extra = _lgQuality === 'light'
        ? _lgCustomTargets
            .filter((t) => t.kind !== 'modal' && t.kind !== 'pill')
            .map((t) => ({ ...t, chromaticAberration: 0 }))
        : _lgCustomTargets;
    return [...base, ...extra];
}

function _lgUpdateAllElements() {
    if (!_lgActive || typeof document === 'undefined') return;
    _ensureLiquidGlassSvg();

    const targets = _lgResolvedTargets();
    const handled = new Set();

    for (const cfg of targets) {
        if (!cfg || !cfg.selector) continue;
        let nodes;
        try {
            nodes = document.querySelectorAll(cfg.selector);
        } catch {
            continue;
        }
        for (let i = 0; i < nodes.length; i++) {
            const el = nodes[i];
            if (handled.has(el) || el.closest('[hidden]')) continue;
            handled.add(el);
            _lgApplyToElement(el, cfg);
        }
    }

    for (const el of _lgStyledEls) {
        if (!el.isConnected || !handled.has(el)) {
            if (el.isConnected) {
                el.style.removeProperty('--dfws-lg-backdrop-filter');
                _lgCleanupModalBackdrop(el);
                delete el.__dfwsLgKey;
            } else {
                _lgCleanupModalBackdrop(el);
            }
            _lgStyledEls.delete(el);
            _lgObservedEls.delete(el);
        }
    }
}

function _lgScheduleUpdate() {
    if (!_lgActive || _lgRafId || typeof requestAnimationFrame !== 'function') return;
    _lgRafId = requestAnimationFrame(() => {
        _lgRafId = 0;
        _lgUpdateAllElements();
    });
}

function _lgIsTargetNode(node) {
    if (!node || node.nodeType !== 1) return false;
    const cls = node.classList;
    if (!cls) return false;
    if (
        cls.contains('dfws-lg-modal-backdrop') ||
        cls.contains('dfws-nav-item')
    ) {
        return false;
    }
    if (
        cls.contains('dfws-topbar') ||
        cls.contains('dfws-bottombar') ||
        cls.contains('dfws-nav-pill') ||
        cls.contains('dfws-sliding-pill') ||
        cls.contains('dfws-search--floating') ||
        cls.contains('dfws-modal') ||
        cls.contains('dfws-switcher') ||
        cls.contains('dfws-toast') ||
        cls.contains('dfws-modal-overlay') ||
        cls.contains('dfws-switcher-overlay') ||
        node.hasAttribute('data-dfws-glass')
    ) {
        return true;
    }
    return Boolean(
        node.querySelector?.(
            '.dfws-topbar, .dfws-bottombar, .dfws-nav-pill, .dfws-sliding-pill, .dfws-search--floating, .dfws-modal, .dfws-switcher, .dfws-toast, [data-dfws-glass]'
        )
    );
}

function _lgOnPointerMove(event) {
    if (!_lgActive || typeof document === 'undefined') return;
    if (document.documentElement.getAttribute('data-dfws-motion') === 'reduced') return;
    if (document.documentElement.getAttribute('data-dfws-perf') === 'low') return;
    const vw = window.innerWidth || 1;
    const vh = window.innerHeight || 1;
    _lgLastPointerX = Math.max(0, Math.min(100, (event.clientX / vw) * 100));
    _lgLastPointerY = Math.max(0, Math.min(100, (event.clientY / vh) * 100));
    if (_lgPointerRafId || typeof requestAnimationFrame !== 'function') return;
    _lgPointerRafId = requestAnimationFrame(() => {
        _lgPointerRafId = 0;
        const root = document.documentElement;
        root.style.setProperty('--dfws-lg-px', `${_lgLastPointerX.toFixed(1)}%`);
        root.style.setProperty('--dfws-lg-py', `${_lgLastPointerY.toFixed(1)}%`);
    });
}

function _lgEnsureObservers() {
    if (!_lgResizeObserver && typeof ResizeObserver === 'function') {
        _lgResizeObserver = new ResizeObserver(() => _lgScheduleUpdate());
    }
    if (!_lgWindowResizeBound && typeof window !== 'undefined') {
        window.addEventListener('resize', _lgScheduleUpdate, { passive: true });
        _lgWindowResizeBound = true;
    }
    if (!_lgPointerBound && typeof window !== 'undefined') {
        window.addEventListener('pointermove', _lgOnPointerMove, { passive: true });
        _lgPointerBound = true;
    }
    if (!_lgMutationObserver && typeof MutationObserver === 'function') {
        _lgMutationObserver = new MutationObserver((mutations) => {
            const relevant = mutations.some((m) => {
                if (m.target === document.documentElement) {
                    return m.attributeName === 'data-dfws-modal-open';
                }
                if (m.type === 'childList') {
                    for (let i = 0; i < m.addedNodes.length; i++) {
                        if (_lgIsTargetNode(m.addedNodes[i])) return true;
                    }
                    for (let i = 0; i < m.removedNodes.length; i++) {
                        if (_lgIsTargetNode(m.removedNodes[i])) return true;
                    }
                    return false;
                }
                return _lgIsTargetNode(m.target);
            });
            if (relevant) _lgScheduleUpdate();
        });

        _lgMutationObserver.observe(document.documentElement, {
            attributes: true,
            attributeFilter: ['data-dfws-modal-open']
        });

        if (document.body) {
            _lgMutationObserver.observe(document.body, {
                childList: true,
                subtree: true,
                attributes: true,
                attributeFilter: ['hidden', 'class', 'data-dfws-glass']
            });
        }
    }
}

function _lgEnable(quality) {
    if (typeof document === 'undefined') return;
    _lgQuality = quality === 'light' ? 'light' : 'full';
    _lgActive = true;
    _ensureLiquidGlassSvg();
    _lgEnsureObservers();
    _lgUpdateAllElements();
    _lgScheduleUpdate();
}

function _lgDisable() {
    _lgActive = false;
    if (_lgRafId && typeof cancelAnimationFrame === 'function') {
        cancelAnimationFrame(_lgRafId);
        _lgRafId = 0;
    }
    if (_lgPointerRafId && typeof cancelAnimationFrame === 'function') {
        cancelAnimationFrame(_lgPointerRafId);
        _lgPointerRafId = 0;
    }
    if (_lgResizeObserver) {
        _lgResizeObserver.disconnect();
        _lgResizeObserver = null;
    }
    if (_lgMutationObserver) {
        _lgMutationObserver.disconnect();
        _lgMutationObserver = null;
    }
    if (_lgWindowResizeBound && typeof window !== 'undefined') {
        window.removeEventListener('resize', _lgScheduleUpdate);
        _lgWindowResizeBound = false;
    }
    if (_lgPointerBound && typeof window !== 'undefined') {
        window.removeEventListener('pointermove', _lgOnPointerMove);
        _lgPointerBound = false;
    }
    if (typeof document !== 'undefined') {
        document.documentElement.style.removeProperty('--dfws-lg-px');
        document.documentElement.style.removeProperty('--dfws-lg-py');
    }
    _lgObservedEls.clear();
    for (const el of _lgStyledEls) {
        el.style.removeProperty('--dfws-lg-backdrop-filter');
        _lgCleanupModalBackdrop(el);
        delete el.__dfwsLgKey;
    }
    _lgStyledEls.clear();
}

function _lgRefresh() {
    if (!_lgActive) return;
    for (const el of _lgStyledEls) {
        delete el.__dfwsLgKey;
    }
    _lgUpdateAllElements();
    _lgScheduleUpdate();
}

// ============================================================================
// Engine State & Default + Override Management
// ============================================================================

let _initialized = false;
let _mediaListenersBound = false;

const _defaults = {
    appId: 'dfws-app',
    style: 'standard',
    preset: 'dark-gold',
    accentColor: null,
    font: 'outfit',
    scale: 'md',
    radius: 'default',
    density: 'normal',
    glassQuality: 'full',
    reducedMotion: false,
    perfMode: 'auto'
};

/**
 * User overrides persisted in `localStorage`.
 * Only keys explicitly changed by the user (or imported) are stored here.
 */
let _overrides = {};

/**
 * Subscribers registered via `DFWSEngine.onChange(fn)`.
 * @type {Set<Function>}
 */
const _listeners = new Set();

function _storageKey(appId = _defaults.appId) {
    return `${STORAGE_PREFIX}${appId}`;
}

function _metaStorageKey(appId = _defaults.appId) {
    return `${META_STORAGE_PREFIX}${appId}`;
}

function _syncPrefKey(appId = _defaults.appId) {
    return `${SYNC_PREF_PREFIX}${appId}`;
}

function _readStorage(key) {
    if (typeof localStorage === 'undefined') return null;
    try {
        const raw = localStorage.getItem(key);
        if (!raw) return null;
        const parsed = JSON.parse(raw);
        return parsed && typeof parsed === 'object' ? parsed : null;
    } catch {
        return null;
    }
}

function _getLocalUpdatedAt() {
    const meta = _readStorage(_metaStorageKey());
    return Number(meta?.updatedAt) || 0;
}

function _writeLocalMeta(updatedAt) {
    if (typeof localStorage === 'undefined') return;
    try {
        localStorage.setItem(_metaStorageKey(), JSON.stringify({ updatedAt }));
    } catch {
        // Ignore storage quota or private mode failures
    }
}

function _writeStorage(overrides, { updatedAt = Date.now(), fromSync = false } = {}) {
    if (typeof localStorage !== 'undefined') {
        try {
            if (!overrides || Object.keys(overrides).length === 0) {
                localStorage.removeItem(_storageKey());
            } else {
                localStorage.setItem(_storageKey(), JSON.stringify(overrides));
            }
            _writeLocalMeta(updatedAt);
        } catch {
            // Ignore storage quota or private mode failures
        }
    }
    if (!fromSync && _syncState.enabled && !_isApplyingRemoteSync) {
        _pushOverridesToSync(overrides, updatedAt);
    }
}

function _sanitizeOverrides(raw) {
    if (!raw || typeof raw !== 'object') return {};
    const out = {};

    if (typeof raw.style === 'string' && DFWS_STYLES[raw.style]) {
        out.style = raw.style;
    }
    if (typeof raw.preset === 'string' && (raw.preset === 'custom' || DFWS_PRESETS[raw.preset])) {
        out.preset = raw.preset;
    }
    if (raw.customColors && typeof raw.customColors === 'object') {
        const cleanColors = {};
        for (const v of DFWS_CUSTOMIZABLE_VARS) {
            const hex = _normalizeHex(raw.customColors[v.key]);
            if (hex) cleanColors[v.key] = hex;
        }
        if (Object.keys(cleanColors).length > 0) {
            out.customColors = cleanColors;
        }
    }
    if (typeof raw.font === 'string' && DFWS_FONTS[raw.font]) {
        out.font = raw.font;
    }
    if (typeof raw.scale === 'string' && DFWS_SCALES[raw.scale]) {
        out.scale = raw.scale;
    }
    if (typeof raw.radius === 'string' && DFWS_RADII[raw.radius]) {
        out.radius = raw.radius;
    }
    if (typeof raw.density === 'string' && DFWS_DENSITIES[raw.density]) {
        out.density = raw.density;
    }
    if (typeof raw.glassQuality === 'string' && DFWS_GLASS_QUALITIES[raw.glassQuality]) {
        out.glassQuality = raw.glassQuality;
    }
    if (typeof raw.reducedMotion === 'boolean') {
        out.reducedMotion = raw.reducedMotion;
    }
    if (typeof raw.perfMode === 'string' && DFWS_PERF_MODES[raw.perfMode]) {
        out.perfMode = raw.perfMode;
    }

    return out;
}

function _detectLowEndHardware() {
    if (typeof navigator === 'undefined') return false;
    try {
        if (typeof navigator.deviceMemory === 'number' && navigator.deviceMemory > 0 && navigator.deviceMemory <= 4) {
            return true;
        }
        if (typeof navigator.hardwareConcurrency === 'number' && navigator.hardwareConcurrency > 0 && navigator.hardwareConcurrency <= 4) {
            return true;
        }
        if (navigator.connection && navigator.connection.saveData) {
            return true;
        }
    } catch {
        // Ignore browser privacy restrictions
    }
    return false;
}

function _matchesMedia(query) {
    if (typeof window === 'undefined' || typeof window.matchMedia !== 'function') return false;
    try {
        return window.matchMedia(query).matches;
    } catch {
        return false;
    }
}

/**
 * Resolve effective color palette, scheme, and whether inline color overrides are active.
 */
function _resolveColorsAndScheme() {
    const presetId = _overrides.preset ?? _defaults.preset;
    const basePreset = DFWS_PRESETS[presetId] || DFWS_PRESETS[_defaults.preset] || DFWS_PRESETS['dark-gold'];
    const colors = { ...basePreset.colors };

    const hasUserPreset = Boolean(_overrides.preset);
    const hasCustomColors = presetId === 'custom' && _overrides.customColors;

    if (hasCustomColors) {
        const fallbackBase = DFWS_PRESETS[_defaults.preset]?.colors || DFWS_PRESETS['dark-gold'].colors;
        Object.assign(colors, fallbackBase, _overrides.customColors);
    } else if (!hasUserPreset && _defaults.accentColor) {
        colors['--dfws-accent'] = _defaults.accentColor;
    }

    let scheme;
    if (presetId !== 'custom' && DFWS_PRESETS[presetId]?.scheme) {
        scheme = DFWS_PRESETS[presetId].scheme;
    } else {
        scheme = _isLightColor(colors['--dfws-bg']) ? 'light' : 'dark';
    }

    return { presetId, colors, scheme, applyAppAccent: !hasUserPreset && Boolean(_defaults.accentColor) };
}

/**
 * Compute full resolved runtime snapshot.
 * @returns {object}
 */
function _computeState() {
    const style = _overrides.style ?? _defaults.style;
    const { presetId, colors, scheme, applyAppAccent } = _resolveColorsAndScheme();
    const font = _overrides.font ?? (style === 'nothing' ? 'nothing-dot' : _defaults.font);
    const scale = _overrides.scale ?? _defaults.scale;
    const radius = _overrides.radius ?? _defaults.radius;
    const density = _overrides.density ?? _defaults.density;
    const glassQuality = _overrides.glassQuality ?? _defaults.glassQuality;
    const reducedMotion = _overrides.reducedMotion ?? _defaults.reducedMotion;
    const perfMode = _overrides.perfMode ?? _defaults.perfMode;

    const detectedLowEnd = _detectLowEndHardware();
    const reducedTransparency = _matchesMedia('(prefers-reduced-transparency: reduce)');
    const highContrast = _matchesMedia('(prefers-contrast: more)');
    const osReducedMotion = _matchesMedia('(prefers-reduced-motion: reduce)');

    const effectiveGlassQuality =
        perfMode === 'auto' && detectedLowEnd ? 'light' : glassQuality;

    return {
        appId: _defaults.appId,
        style,
        preset: presetId,
        scheme,
        font,
        scale,
        radius,
        density,
        glassQuality,
        effectiveGlassQuality,
        reducedMotion: Boolean(reducedMotion),
        osReducedMotion,
        perfMode,
        detectedLowEnd,
        reducedTransparency,
        highContrast,
        supportsRefraction: supportsLiquidGlassRefraction(),
        applyAppAccent,
        colors,
        defaults: { ..._defaults }
    };
}

/**
 * Apply resolved state to `document.documentElement`, CSS variables, fonts,
 * `<meta name="theme-color">`, and the embedded Liquid Glass engine.
 * @param {{ notify?: boolean }} [options]
 */
function _applyStateToDOM({ notify = true } = {}) {
    const state = _computeState();
    if (typeof document === 'undefined') {
        if (notify) _notifyListeners(state);
        return state;
    }

    const root = document.documentElement;

    // 1. Root attributes
    root.setAttribute('data-dfws-app', state.appId);
    root.setAttribute('data-dfws-style', state.style);
    root.setAttribute('data-dfws-preset', state.preset);
    root.setAttribute('data-dfws-scheme', state.scheme);
    root.setAttribute('data-dfws-glass-quality', state.effectiveGlassQuality);
    root.setAttribute('data-dfws-font', state.font);
    root.setAttribute('data-dfws-scale', state.scale);
    root.setAttribute('data-dfws-radius', state.radius);
    root.setAttribute('data-dfws-density', state.density);
    root.setAttribute('data-dfws-motion', state.reducedMotion ? 'reduced' : 'normal');
    root.setAttribute('data-dfws-perf', state.perfMode);

    // 2. Colors: clear inline overrides when using a named preset (let presets.css govern)
    //    except when custom preset or app default accentColor override is active.
    const derivedVars = ['--dfws-accent-contrast', '--dfws-accent-soft', '--dfws-surface-glass'];
    if (state.preset === 'custom') {
        for (const v of DFWS_CUSTOMIZABLE_VARS) {
            const val = state.colors[v.key];
            if (val) root.style.setProperty(v.key, val);
        }
        root.style.setProperty('--dfws-accent-contrast', _computeContrastColor(state.colors['--dfws-accent']));
        root.style.setProperty('--dfws-accent-soft', _hexToRgba(state.colors['--dfws-accent'], 0.14, 'rgba(255, 192, 0, 0.14)'));
        root.style.setProperty('--dfws-surface-glass', _hexToRgba(state.colors['--dfws-surface'], 0.72, 'rgba(20, 20, 20, 0.72)'));
    } else {
        for (const v of DFWS_CUSTOMIZABLE_VARS) {
            root.style.removeProperty(v.key);
        }
        for (const dv of derivedVars) {
            root.style.removeProperty(dv);
        }
        if (state.applyAppAccent && _defaults.accentColor) {
            root.style.setProperty('--dfws-accent', _defaults.accentColor);
            root.style.setProperty('--dfws-accent-contrast', _computeContrastColor(_defaults.accentColor));
            root.style.setProperty('--dfws-accent-soft', _hexToRgba(_defaults.accentColor, 0.14, 'rgba(255, 192, 0, 0.14)'));
        }
    }

    // 3. Fonts (inject Google Fonts + set CSS variables)
    const fontCfg = DFWS_FONTS[state.font] || DFWS_FONTS.outfit;
    if (fontCfg.url) {
        _ensureStylesheetLink(`dfws-font-${fontCfg.id}`, fontCfg.url);
    }
    if (state.style === 'nothing' && DFWS_FONTS['nothing-dot']?.url) {
        _ensureStylesheetLink('dfws-font-nothing-dot', DFWS_FONTS['nothing-dot'].url);
    }
    root.style.setProperty('--dfws-font-main', fontCfg.main);
    root.style.setProperty('--dfws-font-display', fontCfg.display);
    root.style.setProperty('--dfws-font-mono', fontCfg.mono);

    // 4. Text Scale
    const scaleCfg = DFWS_SCALES[state.scale] || DFWS_SCALES.md;
    root.style.setProperty('--dfws-scale', String(scaleCfg.scale));
    root.style.fontSize = scaleCfg.size;

    // 5. Card & Component Radius
    const radiusCfg = DFWS_RADII[state.radius] || DFWS_RADII.default;
    root.style.setProperty('--dfws-radius-card', radiusCfg.radius);
    root.style.setProperty('--dfws-radius-sm', radiusCfg.sm);
    root.style.setProperty('--dfws-radius-md', radiusCfg.md);
    root.style.setProperty('--dfws-radius-lg', radiusCfg.lg);

    // 6. Grid Density
    const densityCfg = DFWS_DENSITIES[state.density] || DFWS_DENSITIES.normal;
    root.style.setProperty('--dfws-grid-min', densityCfg.minWidth);
    root.style.setProperty('--dfws-grid-gap', densityCfg.gap);

    // 7. Mobile browser chrome / PWA status bar color
    const themeMeta = document.querySelector('meta[name="theme-color"]');
    if (themeMeta) {
        themeMeta.setAttribute('content', state.colors['--dfws-bg'] || state.colors['--dfws-accent'] || '#0a0a0a');
    }

    // 8. Embedded Liquid Glass Engine synchronization
    _ensureLiquidGlassSvg();
    // Honor explicit Liquid Glass selection unless the user switched perfMode to 'low'
    // ("Don't make choices for the user that cannot be changed").
    const shouldEnableGlass =
        state.style === 'liquid-glass' &&
        state.perfMode !== 'low';

    if (shouldEnableGlass) {
        _lgEnable(state.effectiveGlassQuality);
        _lgRefresh();
    } else {
        _lgDisable();
    }

    if (notify) {
        _notifyListeners(state);
    }

    return state;
}

function _notifyListeners(state) {
    for (const fn of _listeners) {
        try {
            fn(state);
        } catch (err) {
            console.error('[DFWSEngine] onChange listener error:', err);
        }
    }
    if (typeof document !== 'undefined' && typeof CustomEvent === 'function') {
        document.dispatchEvent(new CustomEvent('dfws:themechange', { detail: state }));
    }
}

function _bindMediaWatchers() {
    if (_mediaListenersBound || typeof window === 'undefined') return;
    _mediaListenersBound = true;

    const handleChange = () => {
        if (_initialized) _applyStateToDOM({ notify: true });
    };

    for (const query of [
        '(prefers-reduced-transparency: reduce)',
        '(prefers-contrast: more)',
        '(prefers-reduced-motion: reduce)'
    ]) {
        try {
            const mql = window.matchMedia(query);
            if (typeof mql.addEventListener === 'function') {
                mql.addEventListener('change', handleChange);
            } else if (typeof mql.addListener === 'function') {
                mql.addListener(handleChange);
            }
        } catch {
            // Ignore unsupported media queries
        }
    }

    if (typeof document !== 'undefined' && document.fonts?.ready) {
        document.fonts.ready.then(() => {
            if (_lgActive) _lgRefresh();
        }).catch(() => {});
    }
}

// ============================================================================
// Cross-App Theme Sync (`ui.dualsfwshield.be/DFWS-Core/sync-hub.html`)
// ============================================================================

const SYNC_INSTANCE_ID = (typeof crypto !== 'undefined' && typeof crypto.randomUUID === 'function')
    ? crypto.randomUUID()
    : `inst_${Math.random().toString(36).slice(2)}_${Date.now().toString(36)}`;

const _syncState = {
    enabled: true,
    connected: false,
    partitioned: false,
    mode: 'off', // 'off' | 'connecting' | 'hub' | 'local-channel' | 'offline'
    hubUrl: DEFAULT_SYNC_HUB_URL,
    lastSyncAt: 0
};

let _syncHubOrigin = '';
let _syncIframe = null;
let _syncBc = null;
let _syncMessageBound = false;
let _syncLifecycleBound = false;
let _syncReadyTimer = 0;
let _syncReqCounter = 0;
const _syncPending = new Map();
let _isApplyingRemoteSync = false;

function _emitSyncStatus() {
    if (typeof document !== 'undefined' && typeof CustomEvent === 'function') {
        document.dispatchEvent(new CustomEvent('dfws:syncstatus', { detail: { ..._syncState } }));
    }
}

function _readSyncEnabledPref() {
    if (typeof localStorage === 'undefined') return true;
    try {
        return localStorage.getItem(_syncPrefKey()) !== '0';
    } catch {
        return true;
    }
}

function _writeSyncEnabledPref(enabled) {
    if (typeof localStorage === 'undefined') return;
    try {
        localStorage.setItem(_syncPrefKey(), enabled ? '1' : '0');
    } catch {
        // Ignore storage errors
    }
}

function _applyRemotePayload(payload) {
    if (!payload || typeof payload !== 'object') return false;
    if (payload.sourceInstance && payload.sourceInstance === SYNC_INSTANCE_ID) return false;
    const remoteTs = Number(payload.updatedAt) || 0;
    const localTs = _getLocalUpdatedAt();
    if (remoteTs && localTs && remoteTs <= localTs) return false;

    const nextOverrides = _sanitizeOverrides(payload.overrides || {});
    _isApplyingRemoteSync = true;
    try {
        _overrides = nextOverrides;
        _writeStorage(_overrides, { updatedAt: remoteTs || Date.now(), fromSync: true });
        _syncState.lastSyncAt = Date.now();
        _applyStateToDOM({ notify: true });
    } finally {
        _isApplyingRemoteSync = false;
    }
    _emitSyncStatus();
    return true;
}

function _postToSyncHub(msg, expectReply = false) {
    if (!_syncIframe || !_syncIframe.contentWindow || !_syncHubOrigin) {
        return expectReply ? Promise.resolve(null) : undefined;
    }
    const requestId = expectReply ? `req_${++_syncReqCounter}` : null;
    const packet = { ...msg, channel: SYNC_CHANNEL, requestId };

    if (!expectReply) {
        try {
            _syncIframe.contentWindow.postMessage(packet, _syncHubOrigin);
        } catch {
            // Ignore cross-origin post failures
        }
        return undefined;
    }

    return new Promise((resolve) => {
        const timer = setTimeout(() => {
            _syncPending.delete(requestId);
            resolve(null);
        }, 2500);
        _syncPending.set(requestId, (response) => {
            clearTimeout(timer);
            resolve(response);
        });
        try {
            _syncIframe.contentWindow.postMessage(packet, _syncHubOrigin);
        } catch {
            clearTimeout(timer);
            _syncPending.delete(requestId);
            resolve(null);
        }
    });
}

function _pushOverridesToSync(overrides, updatedAt) {
    const payload = {
        overrides: _sanitizeOverrides(overrides || {}),
        updatedAt: Number(updatedAt) || Date.now(),
        sourceApp: _defaults.appId,
        sourceInstance: SYNC_INSTANCE_ID
    };
    if (_syncBc) {
        try {
            _syncBc.postMessage({ type: 'remote-update', payload });
        } catch {
            // Ignore channel errors
        }
    }
    if (_syncState.connected && _syncState.mode === 'hub') {
        _postToSyncHub({ type: 'set', payload }, false);
        _syncState.lastSyncAt = Date.now();
        _emitSyncStatus();
    }
}

async function _reconcileWithSyncHub() {
    if (!_syncState.enabled) {
        return { success: false, message: 'Synchronisation désactivée.', status: { ..._syncState } };
    }
    if (!_syncState.connected || _syncState.mode !== 'hub') {
        if (_syncState.mode !== 'connecting') {
            _connectSyncHub();
        }
        await new Promise((resolve) => {
            const start = Date.now();
            const tick = () => {
                if ((_syncState.connected && _syncState.mode === 'hub') || Date.now() - start >= 1200) {
                    resolve();
                    return;
                }
                setTimeout(tick, 60);
            };
            tick();
        });
    }
    if (!_syncState.connected || _syncState.mode !== 'hub') {
        return {
            success: false,
            message: _syncState.mode === 'local-channel'
                ? 'Hub distant hors-ligne ; canal local + relai App Switcher actifs.'
                : 'Hub de synchronisation indisponible (relai App Switcher actif).',
            status: { ..._syncState }
        };
    }

    const res = await _postToSyncHub({ type: 'get' }, true);
    if (!res) {
        return { success: false, message: 'Délai dépassé lors de la synchronisation.', status: { ..._syncState } };
    }

    if (typeof res.partitioned === 'boolean') {
        _syncState.partitioned = res.partitioned;
    }

    const remotePayload = res.payload;
    const remoteTs = Number(remotePayload?.updatedAt) || 0;
    const localTs = _getLocalUpdatedAt();
    const hasLocal = Object.keys(_overrides).length > 0;

    if (remotePayload && remoteTs > localTs) {
        _applyRemotePayload(remotePayload);
        return { success: true, message: 'Thème synchronisé depuis la suite DFWApps.', status: { ..._syncState } };
    }

    if (hasLocal && (!remotePayload || localTs >= remoteTs)) {
        const ts = localTs || Date.now();
        _writeLocalMeta(ts);
        await _postToSyncHub({
            type: 'set',
            payload: {
                overrides: _overrides,
                updatedAt: ts,
                sourceApp: _defaults.appId,
                sourceInstance: SYNC_INSTANCE_ID
            }
        }, true);
        _syncState.lastSyncAt = Date.now();
        _emitSyncStatus();
        return { success: true, message: 'Thème local envoyé vers le hub DFWApps.', status: { ..._syncState } };
    }

    _syncState.lastSyncAt = Date.now();
    _emitSyncStatus();
    return { success: true, message: 'Thème déjà à jour.', status: { ..._syncState } };
}

function _onSyncWindowMessage(event) {
    if (!_syncState.enabled || event.origin !== _syncHubOrigin) return;
    const data = event.data;
    if (!data || typeof data !== 'object' || data.channel !== SYNC_CHANNEL) return;

    if (typeof data.partitioned === 'boolean') {
        _syncState.partitioned = data.partitioned;
    }

    if (data.type === 'ready') {
        clearTimeout(_syncReadyTimer);
        _syncState.connected = true;
        _syncState.mode = 'hub';
        _emitSyncStatus();
        _reconcileWithSyncHub();
        return;
    }

    if (data.requestId && _syncPending.has(data.requestId)) {
        const resolver = _syncPending.get(data.requestId);
        _syncPending.delete(data.requestId);
        resolver(data);
        return;
    }

    if (data.type === 'remote-update' && data.payload) {
        if (data.payload.sourceInstance && data.payload.sourceInstance === SYNC_INSTANCE_ID) return;
        _applyRemotePayload(data.payload);
    } else if (data.type === 'remote-clear') {
        _applyRemotePayload({ overrides: {}, updatedAt: Date.now() });
    }
}

function _bindSyncLifecycle() {
    if (_syncLifecycleBound || typeof window === 'undefined' || typeof document === 'undefined') return;
    _syncLifecycleBound = true;

    const handleReturn = () => {
        if (!_syncState.enabled) return;
        if (document.visibilityState === 'visible') {
            _reconcileWithSyncHub();
        }
    };

    document.addEventListener('visibilitychange', handleReturn);
    window.addEventListener('focus', () => {
        if (_syncState.enabled) _reconcileWithSyncHub();
    });

    window.addEventListener('storage', (ev) => {
        if (!_syncState.enabled) return;
        if (ev.key === _storageKey(_defaults.appId)) {
            const stored = _readStorage(_storageKey(_defaults.appId));
            _overrides = _sanitizeOverrides(stored || {});
            _applyStateToDOM({ notify: true });
            _syncState.lastSyncAt = Date.now();
            _emitSyncStatus();
        }
    });
}

function _connectSyncHub() {
    if (typeof window === 'undefined' || typeof document === 'undefined') return;

    _syncState.enabled = true;
    _syncState.connected = false;
    _syncState.mode = 'connecting';
    _emitSyncStatus();
    _bindSyncLifecycle();

    if (typeof BroadcastChannel === 'function' && !_syncBc) {
        try {
            _syncBc = new BroadcastChannel(SYNC_BC_NAME);
            _syncBc.onmessage = (ev) => {
                if (!_syncState.enabled || !ev?.data) return;
                if (ev.data.type === 'remote-update' && ev.data.payload) {
                    if (ev.data.payload.sourceInstance && ev.data.payload.sourceInstance === SYNC_INSTANCE_ID) return;
                    _applyRemotePayload(ev.data.payload);
                }
            };
        } catch {
            _syncBc = null;
        }
    }

    if (!_syncMessageBound) {
        window.addEventListener('message', _onSyncWindowMessage);
        _syncMessageBound = true;
    }

    try {
        _syncHubOrigin = new URL(_syncState.hubUrl, window.location.href).origin;
    } catch {
        _syncState.mode = _syncBc ? 'local-channel' : 'offline';
        _emitSyncStatus();
        return;
    }

    if (_syncIframe && _syncIframe.isConnected) {
        clearTimeout(_syncReadyTimer);
        _syncReadyTimer = setTimeout(() => {
            if (_syncState.enabled && !_syncState.connected) {
                _syncState.mode = _syncBc ? 'local-channel' : 'offline';
                _emitSyncStatus();
            }
        }, 3000);
        _postToSyncHub({ type: 'ping' }, true).then((res) => {
            if (res) {
                clearTimeout(_syncReadyTimer);
                _syncState.connected = true;
                _syncState.mode = 'hub';
                if (typeof res.partitioned === 'boolean') _syncState.partitioned = res.partitioned;
                _emitSyncStatus();
                _reconcileWithSyncHub();
            }
        });
        return;
    }

    const mountIframe = () => {
        if (!_syncState.enabled || _syncIframe || !document.body) return;
        const iframe = document.createElement('iframe');
        iframe.id = 'dfws-sync-hub-frame';
        iframe.src = _syncState.hubUrl;
        iframe.setAttribute('aria-hidden', 'true');
        iframe.tabIndex = -1;
        iframe.style.cssText = 'position:fixed;width:0;height:0;border:0;opacity:0;pointer-events:none;';
        _syncIframe = iframe;

        iframe.addEventListener('load', () => {
            if (!_syncState.enabled || _syncState.connected) return;
            _postToSyncHub({ type: 'ping' }, true).then((res) => {
                if (res && !_syncState.connected) {
                    clearTimeout(_syncReadyTimer);
                    _syncState.connected = true;
                    _syncState.mode = 'hub';
                    if (typeof res.partitioned === 'boolean') _syncState.partitioned = res.partitioned;
                    _emitSyncStatus();
                    _reconcileWithSyncHub();
                }
            });
        });

        document.body.appendChild(iframe);

        clearTimeout(_syncReadyTimer);
        _syncReadyTimer = setTimeout(() => {
            if (_syncState.enabled && !_syncState.connected) {
                _syncState.mode = _syncBc ? 'local-channel' : 'offline';
                _emitSyncStatus();
            }
        }, 3000);
    };

    if (document.body) {
        mountIframe();
    } else {
        document.addEventListener('DOMContentLoaded', mountIframe, { once: true });
    }
}

function _disconnectSyncHub() {
    clearTimeout(_syncReadyTimer);
    _syncState.enabled = false;
    _syncState.connected = false;
    _syncState.partitioned = false;
    _syncState.mode = 'off';
    if (_syncIframe) {
        _syncIframe.remove();
        _syncIframe = null;
    }
    if (_syncBc) {
        try {
            _syncBc.close();
        } catch {
            // Ignore close errors
        }
        _syncBc = null;
    }
    _syncPending.clear();
    _emitSyncStatus();
}

function _ensureInitialized() {
    if (!_initialized) {
        DFWSEngine.init();
    }
}

// ============================================================================
// Import / Export & Clipboard Helpers
// ============================================================================

/**
 * Convert a legacy Beerdex `THEME_<base64>` payload into DFWS `.dfwstheme` fields.
 * @param {object} legacy
 * @returns {object}
 */
function _normalizeImportedPayload(input) {
    let data = input;

    if (typeof input === 'string') {
        const trimmed = input.trim();
        if (!trimmed) {
            throw new Error('Contenu vide.');
        }
        if (trimmed.startsWith('THEME_')) {
            const b64 = trimmed.slice(6).trim();
            const jsonStr = _decodeBase64Utf8(b64);
            data = JSON.parse(jsonStr);
        } else {
            data = JSON.parse(trimmed);
        }
    }

    if (!data || typeof data !== 'object' || Array.isArray(data)) {
        throw new Error('Format de thème invalide.');
    }

    const mapped = {};

    // Style
    const rawStyle = data.style || data.cardStyle;
    if (rawStyle) {
        const styleId = LEGACY_STYLE_MAP[rawStyle] || rawStyle;
        if (DFWS_STYLES[styleId]) mapped.style = styleId;
    }

    // Glass quality
    if (data.glassQuality && DFWS_GLASS_QUALITIES[data.glassQuality]) {
        mapped.glassQuality = data.glassQuality;
    }

    // Font
    if (data.font) {
        const fontId = LEGACY_FONT_MAP[data.font] || data.font;
        if (DFWS_FONTS[fontId]) mapped.font = fontId;
    }

    // Scale
    const rawScale = data.scale || data.fontScale;
    if (rawScale && DFWS_SCALES[rawScale]) {
        mapped.scale = rawScale;
    }

    // Radius
    if (data.radius && DFWS_RADII[data.radius]) {
        mapped.radius = data.radius;
    }

    // Density
    const rawDensity = data.density || data.gridDensity;
    if (rawDensity && DFWS_DENSITIES[rawDensity]) {
        mapped.density = rawDensity;
    }

    // Reduced motion & perf mode
    if (typeof data.reducedMotion === 'boolean') {
        mapped.reducedMotion = data.reducedMotion;
    }
    if (data.perfMode && DFWS_PERF_MODES[data.perfMode]) {
        mapped.perfMode = data.perfMode;
    }

    // Colors (DFWS `--dfws-*` or legacy Beerdex `--bg-dark`, etc.)
    const importedColors = {};
    if (data.colors && typeof data.colors === 'object') {
        for (const [k, val] of Object.entries(data.colors)) {
            const targetKey = LEGACY_COLOR_MAP[k] || k;
            if (DFWS_CUSTOMIZABLE_VARS.some((v) => v.key === targetKey)) {
                const hex = _normalizeHex(val);
                if (hex) importedColors[targetKey] = hex;
            }
        }
        // Derive missing extended tokens for legacy Beerdex imports
        if (importedColors['--dfws-bg'] && !importedColors['--dfws-bg-elevated']) {
            const light = _isLightColor(importedColors['--dfws-bg']);
            importedColors['--dfws-bg-elevated'] = _adjustHex(importedColors['--dfws-bg'], light ? -6 : 7);
        }
        if (importedColors['--dfws-surface'] && !importedColors['--dfws-surface-2']) {
            const light = _isLightColor(importedColors['--dfws-surface']);
            importedColors['--dfws-surface-2'] = _adjustHex(importedColors['--dfws-surface'], light ? -10 : 14);
        }
        if (importedColors['--dfws-border'] && !importedColors['--dfws-border-strong']) {
            const light = _isLightColor(importedColors['--dfws-bg'] || '#0a0a0a');
            importedColors['--dfws-border-strong'] = _adjustHex(importedColors['--dfws-border'], light ? -20 : 20);
        }
        if (importedColors['--dfws-text-secondary'] && !importedColors['--dfws-text-muted']) {
            const light = _isLightColor(importedColors['--dfws-bg'] || '#0a0a0a');
            importedColors['--dfws-text-muted'] = _adjustHex(importedColors['--dfws-text-secondary'], light ? 28 : -40);
        }
        if (!importedColors['--dfws-warning']) {
            importedColors['--dfws-warning'] = '#f59e0b';
        }
    }

    const rawPreset = data.preset ? (LEGACY_PRESET_MAP[data.preset] || data.preset) : null;
    if (rawPreset && rawPreset !== 'custom' && DFWS_PRESETS[rawPreset]) {
        const presetColors = DFWS_PRESETS[rawPreset].colors;
        const colorKeys = Object.keys(importedColors);
        const matchesPreset = colorKeys.length === 0 || colorKeys.every(
            (k) => importedColors[k] === presetColors[k]?.toLowerCase()
        );
        if (matchesPreset) {
            mapped.preset = rawPreset;
        } else {
            mapped.preset = 'custom';
            mapped.customColors = importedColors;
        }
    } else if (Object.keys(importedColors).length > 0) {
        mapped.preset = 'custom';
        mapped.customColors = importedColors;
    } else if (rawPreset === 'custom') {
        mapped.preset = 'custom';
    }

    if (Object.keys(mapped).length === 0) {
        throw new Error('Aucun paramètre de thème valide trouvé.');
    }

    return mapped;
}

// ============================================================================
// Settings Panel Renderer
// ============================================================================

const DEFAULT_LABELS = {
    section_style: 'Style & Thème',
    section_layout: 'Typographie & Mise en page',
    section_effects: 'Effets & Performance',
    section_portability: 'Import / Export & Réinitialisation',
    style_title: "Style de l'interface",
    style_desc: 'Choisissez le rendu visuel des cartes et barres flottantes',
    preset_title: 'Palette de couleurs',
    preset_desc: 'Thèmes prédéfinis ou palette personnalisée',
    preset_custom: 'Personnalisé',
    custom_colors_title: 'Couleurs personnalisées',
    font_title: "Police d'écriture",
    font_desc: 'Typographie principale et affichage des titres',
    scale_title: 'Taille du texte',
    scale_desc: "Échelle globale de la typographie de l'interface",
    radius_title: 'Arrondi des cartes',
    radius_desc: 'Rayon de courbure des conteneurs et cartes',
    density_title: 'Densité de la grille',
    density_desc: 'Ajuste la largeur minimale et l’espacement des cartes',
    glass_quality_title: 'Qualité Liquid Glass',
    glass_quality_desc: 'Réfraction SVG complète ou rendu GPU allégé (60 FPS)',
    motion_title: 'Réduire les animations',
    motion_desc: 'Désactive les transitions rapides et les mouvements dynamiques',
    perf_title: 'Mode Performance',
    perf_desc_auto: 'Détection matérielle automatique',
    perf_desc_low: 'Effets lourds et réfraction désactivés pour plus de fluidité',
    perf_desc_high: 'Tous les effets visuels et filtres sont activés',
    btn_export_file: 'Exporter (.dfwstheme)',
    btn_import_file: 'Importer un fichier',
    btn_copy_json: 'Copier JSON',
    btn_paste_json: 'Coller JSON / THEME_',
    btn_reset: 'Réinitialiser',
    sync_title: 'Synchronisation inter-apps (ui.dualsfwshield.be)',
    sync_desc_off: 'Désactivée : votre thème reste strictement local à cette application.',
    sync_btn_now: 'Synchroniser',
    paste_prompt: 'Collez votre JSON .dfwstheme ou code THEME_... :'
};

/**
 * WeakMap storing cleanup functions for active settings panels so repeated renders
 * never leak `onChange` listeners.
 */
const _panelCleanups = new WeakMap();

// ============================================================================
// Public API (`DFWSEngine`)
// ============================================================================

export const DFWSEngine = {
    /**
     * Initialize the DFWS engine with app defaults and restore any user overrides.
     * @param {object} [config]
     * @param {string} [config.appId]
     * @param {string} [config.defaultStyle]
     * @param {string} [config.defaultPreset]
     * @param {string} [config.accentColor]
     * @param {string} [config.defaultFont]
     * @param {string} [config.defaultScale]
     * @param {string} [config.defaultRadius]
     * @param {string} [config.defaultDensity]
     * @param {string} [config.defaultGlassQuality]
     * @returns {object} Resolved current state snapshot
     */
    init(config = {}) {
        const root = typeof document !== 'undefined' ? document.documentElement : null;

        const htmlAppId = root?.getAttribute('data-dfws-app');
        const htmlStyle = root?.getAttribute('data-dfws-default-style');
        const htmlPreset = root?.getAttribute('data-dfws-default-preset');
        const htmlAccent = root?.getAttribute('data-dfws-default-accent');
        const htmlFont = root?.getAttribute('data-dfws-default-font');
        const htmlScale = root?.getAttribute('data-dfws-default-scale');
        const htmlRadius = root?.getAttribute('data-dfws-default-radius');
        const htmlDensity = root?.getAttribute('data-dfws-default-density');
        const htmlGlassQuality = root?.getAttribute('data-dfws-default-glass-quality');

        _defaults.appId = (config.appId || htmlAppId || 'dfws-app').trim();

        const resolvedStyle = config.defaultStyle || htmlStyle || 'standard';
        _defaults.style = DFWS_STYLES[resolvedStyle] ? resolvedStyle : 'standard';

        const resolvedPreset = config.defaultPreset || htmlPreset || 'dark-gold';
        _defaults.preset = DFWS_PRESETS[resolvedPreset] ? resolvedPreset : 'dark-gold';

        _defaults.accentColor = _normalizeHex(config.accentColor || htmlAccent || '') || null;

        const resolvedFont = config.defaultFont || htmlFont || 'outfit';
        _defaults.font = DFWS_FONTS[resolvedFont] ? resolvedFont : 'outfit';

        const resolvedScale = config.defaultScale || htmlScale || 'md';
        _defaults.scale = DFWS_SCALES[resolvedScale] ? resolvedScale : 'md';

        const resolvedRadius = config.defaultRadius || htmlRadius || 'default';
        _defaults.radius = DFWS_RADII[resolvedRadius] ? resolvedRadius : 'default';

        const resolvedDensity = config.defaultDensity || htmlDensity || 'normal';
        _defaults.density = DFWS_DENSITIES[resolvedDensity] ? resolvedDensity : 'normal';

        const resolvedGlass = config.defaultGlassQuality || htmlGlassQuality || 'full';
        _defaults.glassQuality = DFWS_GLASS_QUALITIES[resolvedGlass] ? resolvedGlass : 'full';

        // Consume optional ?dfws_sync=<base64url> relay token from App Switcher
        this.applySyncTokenFromUrl({ applyDom: false });

        // Load app-scoped overrides, falling back to optional shared key if empty
        const appStored = _readStorage(_storageKey(_defaults.appId));
        const sharedStored = appStored ? null : _readStorage(SHARED_STORAGE_KEY);
        _overrides = _sanitizeOverrides(appStored || sharedStored);

        const htmlSyncHub = root?.getAttribute('data-dfws-sync-hub');
        _syncState.hubUrl = (config.syncHubUrl || htmlSyncHub || DEFAULT_SYNC_HUB_URL).trim();

        _initialized = true;
        _bindMediaWatchers();

        const resolvedState = _applyStateToDOM({ notify: true });

        const syncWanted = config.crossAppSync === false ? false : _readSyncEnabledPref();
        if (syncWanted) {
            _connectSyncHub();
        } else {
            _syncState.enabled = false;
            _syncState.mode = 'off';
            _emitSyncStatus();
        }

        return resolvedState;
    },

    /**
     * Encode current overrides + timestamp into a compact base64url token for App Switcher URL relay.
     * Returns null if cross-app sync is disabled.
     * @returns {string|null}
     */
    encodeSyncToken() {
        _ensureInitialized();
        if (!_syncState.enabled) return null;
        try {
            const payload = {
                o: _sanitizeOverrides(_overrides),
                t: _getLocalUpdatedAt() || Date.now()
            };
            return _encodeBase64UrlUtf8(JSON.stringify(payload));
        } catch {
            return null;
        }
    },

    /**
     * Decode and apply a base64url sync token directly (e.g., from Android deep-links).
     * @param {string} token
     * @param {{ applyDom?: boolean }} [opts]
     * @returns {boolean}
     */
    applySyncToken(token, { applyDom = true } = {}) {
        if (!token || typeof token !== 'string') return false;
        try {
            if (!_readSyncEnabledPref()) return false;
            const parsed = JSON.parse(_decodeBase64UrlUtf8(token.trim()));
            if (!parsed || typeof parsed !== 'object') return false;
            const remoteTs = Number(parsed.t) || 0;
            const localTs = _getLocalUpdatedAt();
            if (localTs && remoteTs && remoteTs <= localTs) return false;

            const nextOverrides = _sanitizeOverrides(parsed.o || {});
            _isApplyingRemoteSync = true;
            try {
                _overrides = nextOverrides;
                _writeStorage(_overrides, { updatedAt: remoteTs || Date.now(), fromSync: true });
                _syncState.lastSyncAt = Date.now();
                if (applyDom && _initialized) {
                    _applyStateToDOM({ notify: true });
                }
            } finally {
                _isApplyingRemoteSync = false;
            }
            return true;
        } catch {
            return false;
        }
    },

    /**
     * Read and apply `?dfws_sync=<token>` from the current URL, then clean the query parameter.
     * @param {{ applyDom?: boolean }} [opts]
     * @returns {boolean}
     */
    applySyncTokenFromUrl({ applyDom = true } = {}) {
        if (typeof window === 'undefined' || !window.location?.search?.includes('dfws_sync=')) {
            return false;
        }
        try {
            const url = new URL(window.location.href);
            const token = url.searchParams.get('dfws_sync');
            if (!token) return false;
            url.searchParams.delete('dfws_sync');
            window.history?.replaceState?.(null, '', url.pathname + (url.search || '') + (url.hash || ''));

            if (!_readSyncEnabledPref()) return false;

            const parsed = JSON.parse(_decodeBase64UrlUtf8(token));
            if (!parsed || typeof parsed !== 'object') return false;
            const remoteTs = Number(parsed.t) || 0;
            const localTs = _getLocalUpdatedAt();
            if (localTs && remoteTs && remoteTs <= localTs) return false;

            const nextOverrides = _sanitizeOverrides(parsed.o || {});
            _isApplyingRemoteSync = true;
            try {
                _overrides = nextOverrides;
                _writeStorage(_overrides, { updatedAt: remoteTs || Date.now(), fromSync: true });
                _syncState.lastSyncAt = Date.now();
                if (applyDom && _initialized) {
                    _applyStateToDOM({ notify: true });
                }
            } finally {
                _isApplyingRemoteSync = false;
            }
            return true;
        } catch {
            return false;
        }
    },

    /**
     * Return whether cross-app theme sync via `ui.dualsfwshield.be` is enabled.
     * @returns {boolean}
     */
    isCrossAppSyncEnabled() {
        _ensureInitialized();
        return _syncState.enabled;
    },

    /**
     * Get the current cross-app sync connection status.
     * @returns {{ enabled: boolean, connected: boolean, mode: string, hubUrl: string, lastSyncAt: number }}
     */
    getCrossAppSyncStatus() {
        _ensureInitialized();
        return { ..._syncState };
    },

    /**
     * Enable or disable opt-in cross-app theme synchronization.
     * @param {boolean} enabled
     * @returns {object} Sync status snapshot
     */
    setCrossAppSync(enabled) {
        _ensureInitialized();
        const next = Boolean(enabled);
        _writeSyncEnabledPref(next);
        if (next) {
            _connectSyncHub();
        } else {
            _disconnectSyncHub();
        }
        return { ..._syncState };
    },

    /**
     * Trigger an immediate sync handshake with `sync-hub.html`.
     * @returns {Promise<{ success: boolean, message: string, status: object }>}
     */
    async syncNow() {
        _ensureInitialized();
        return _reconcileWithSyncHub();
    },

    /**
     * Get the current resolved theme state, active colors, and app defaults.
     * @returns {object}
     */
    getState() {
        _ensureInitialized();
        return _computeState();
    },

    /**
     * Set the active UI style (`standard` | `liquid-glass` | `nothing` | `flat` | `neon`).
     * @param {string} id
     * @returns {object}
     */
    setStyle(id) {
        _ensureInitialized();
        if (!DFWS_STYLES[id]) {
            console.warn(`[DFWSEngine] Unknown style "${id}"`);
            return _computeState();
        }
        _overrides.style = id;
        _writeStorage(_overrides);
        return _applyStateToDOM({ notify: true });
    },

    /**
     * Set the active color preset (or `'custom'`).
     * Clears inline color overrides when switching to a named preset.
     * @param {string} id
     * @returns {object}
     */
    setPreset(id) {
        _ensureInitialized();
        if (id !== 'custom' && !DFWS_PRESETS[id]) {
            console.warn(`[DFWSEngine] Unknown preset "${id}"`);
            return _computeState();
        }
        _overrides.preset = id;
        if (id === 'custom' && !_overrides.customColors) {
            const base = DFWS_PRESETS[_defaults.preset]?.colors || DFWS_PRESETS['dark-gold'].colors;
            _overrides.customColors = { ...base };
        }
        _writeStorage(_overrides);
        return _applyStateToDOM({ notify: true });
    },

    /**
     * Set a single custom color variable (`--dfws-*`) and activate the `'custom'` preset.
     * @param {string} varName
     * @param {string} hex
     * @returns {object}
     */
    setCustomColor(varName, hex) {
        _ensureInitialized();
        if (!DFWS_CUSTOMIZABLE_VARS.some((v) => v.key === varName)) {
            console.warn(`[DFWSEngine] Unknown customizable color variable "${varName}"`);
            return _computeState();
        }
        const normalized = _normalizeHex(hex);
        if (!normalized) {
            console.warn(`[DFWSEngine] Invalid hex color "${hex}"`);
            return _computeState();
        }
        if (!_overrides.customColors) {
            const current = _computeState().colors;
            _overrides.customColors = { ...current };
        }
        _overrides.customColors[varName] = normalized;
        _overrides.preset = 'custom';
        _writeStorage(_overrides);
        return _applyStateToDOM({ notify: true });
    },

    /**
     * Set the active font family (`outfit`, `inter`, `system`, ..., `nothing-dot`).
     * @param {string} id
     * @returns {object}
     */
    setFont(id) {
        _ensureInitialized();
        if (!DFWS_FONTS[id]) {
            console.warn(`[DFWSEngine] Unknown font "${id}"`);
            return _computeState();
        }
        _overrides.font = id;
        _writeStorage(_overrides);
        return _applyStateToDOM({ notify: true });
    },

    /**
     * Set global typography scale (`sm` | `md` | `lg`).
     * @param {string} id
     * @returns {object}
     */
    setScale(id) {
        _ensureInitialized();
        if (!DFWS_SCALES[id]) {
            console.warn(`[DFWSEngine] Unknown scale "${id}"`);
            return _computeState();
        }
        _overrides.scale = id;
        _writeStorage(_overrides);
        return _applyStateToDOM({ notify: true });
    },

    /**
     * Set card & component corner radius (`sharp` | `default` | `round`).
     * @param {string} id
     * @returns {object}
     */
    setRadius(id) {
        _ensureInitialized();
        if (!DFWS_RADII[id]) {
            console.warn(`[DFWSEngine] Unknown radius "${id}"`);
            return _computeState();
        }
        _overrides.radius = id;
        _writeStorage(_overrides);
        return _applyStateToDOM({ notify: true });
    },

    /**
     * Set grid layout density (`compact` | `normal` | `comfortable`).
     * @param {string} id
     * @returns {object}
     */
    setDensity(id) {
        _ensureInitialized();
        if (!DFWS_DENSITIES[id]) {
            console.warn(`[DFWSEngine] Unknown density "${id}"`);
            return _computeState();
        }
        _overrides.density = id;
        _writeStorage(_overrides);
        return _applyStateToDOM({ notify: true });
    },

    /**
     * Set Liquid Glass rendering quality (`full` | `light`).
     * @param {string} id
     * @returns {object}
     */
    setGlassQuality(id) {
        _ensureInitialized();
        if (!DFWS_GLASS_QUALITIES[id]) {
            console.warn(`[DFWSEngine] Unknown glass quality "${id}"`);
            return _computeState();
        }
        _overrides.glassQuality = id;
        _writeStorage(_overrides);
        return _applyStateToDOM({ notify: true });
    },

    /**
     * Enable or disable reduced motion.
     * @param {boolean} enabled
     * @returns {object}
     */
    setReducedMotion(enabled) {
        _ensureInitialized();
        _overrides.reducedMotion = Boolean(enabled);
        _writeStorage(_overrides);
        return _applyStateToDOM({ notify: true });
    },

    /**
     * Set performance mode (`auto` | `low` | `high`).
     * @param {string} mode
     * @returns {object}
     */
    setPerfMode(mode) {
        _ensureInitialized();
        if (!DFWS_PERF_MODES[mode]) {
            console.warn(`[DFWSEngine] Unknown perf mode "${mode}"`);
            return _computeState();
        }
        _overrides.perfMode = mode;
        _writeStorage(_overrides);
        return _applyStateToDOM({ notify: true });
    },

    /**
     * Clear all user overrides and restore the host application's defaults.
     * @returns {object}
     */
    reset() {
        _ensureInitialized();
        _overrides = {};
        _writeStorage(_overrides);
        return _applyStateToDOM({ notify: true });
    },

    /**
     * Export the current theme configuration as a formatted `.dfwstheme` JSON string.
     * @returns {string}
     */
    exportThemeJSON() {
        _ensureInitialized();
        const state = _computeState();
        const payload = {
            format: 'dfws-theme',
            version: 1,
            appId: state.appId,
            exportedAt: new Date().toISOString(),
            style: state.style,
            preset: state.preset,
            glassQuality: state.glassQuality,
            font: state.font,
            scale: state.scale,
            radius: state.radius,
            density: state.density,
            reducedMotion: state.reducedMotion,
            perfMode: state.perfMode,
            colors: { ...state.colors }
        };
        return JSON.stringify(payload, null, 2);
    },

    /**
     * Download the current theme as a `<appId>.dfwstheme` file.
     * @param {string} [filename]
     */
    downloadThemeFile(filename) {
        _ensureInitialized();
        if (typeof document === 'undefined') return;
        const json = this.exportThemeJSON();
        const safeName = (filename || `${_defaults.appId}.dfwstheme`).trim();
        const finalName = safeName.endsWith('.dfwstheme') || safeName.endsWith('.json')
            ? safeName
            : `${safeName}.dfwstheme`;

        const blob = new Blob([json], { type: 'application/json;charset=utf-8' });
        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = finalName;
        a.style.display = 'none';
        document.body.appendChild(a);
        a.click();
        a.remove();
        setTimeout(() => URL.revokeObjectURL(url), 1000);
    },

    /**
     * Import a `.dfwstheme` JSON string, parsed object, or legacy Beerdex `THEME_<base64>` string.
     * @param {string|object} input
     * @returns {{ success: boolean, message: string, state: object }}
     */
    importThemeJSON(input) {
        _ensureInitialized();
        try {
            const imported = _normalizeImportedPayload(input);
            _overrides = { ..._overrides, ...imported };
            if (imported.preset && imported.preset !== 'custom') {
                delete _overrides.customColors;
            }
            _overrides = _sanitizeOverrides(_overrides);
            _writeStorage(_overrides);
            const state = _applyStateToDOM({ notify: true });
            return {
                success: true,
                message: 'Thème importé avec succès !',
                state
            };
        } catch (err) {
            return {
                success: false,
                message: `Erreur d'import : ${err?.message || 'format invalide'}`,
                state: _computeState()
            };
        }
    },

    /**
     * Copy `.dfwstheme` JSON to the system clipboard (with execCommand fallback).
     * @returns {Promise<{ success: boolean, message: string, json: string }>}
     */
    async copyThemeToClipboard() {
        _ensureInitialized();
        const json = this.exportThemeJSON();
        try {
            if (typeof navigator !== 'undefined' && navigator.clipboard?.writeText) {
                await navigator.clipboard.writeText(json);
                return { success: true, message: 'Thème JSON copié dans le presse-papiers !', json };
            }
        } catch {
            // Fall through to legacy textarea fallback
        }

        if (typeof document !== 'undefined') {
            try {
                const ta = document.createElement('textarea');
                ta.value = json;
                ta.setAttribute('readonly', '');
                ta.style.cssText = 'position:fixed;left:-9999px;opacity:0';
                document.body.appendChild(ta);
                ta.select();
                const ok = document.execCommand('copy');
                ta.remove();
                if (ok) {
                    return { success: true, message: 'Thème JSON copié dans le presse-papiers !', json };
                }
            } catch {
                // Ignore fallback failure
            }
        }

        return {
            success: false,
            message: 'Impossible de copier automatiquement dans le presse-papiers.',
            json
        };
    },

    /**
     * Read clipboard text (or fall back to `window.prompt`) and import the theme.
     * @param {string} [promptMessage]
     * @returns {Promise<{ success: boolean, message: string, state: object }>}
     */
    async pasteThemeFromClipboard(promptMessage = DEFAULT_LABELS.paste_prompt) {
        _ensureInitialized();
        let text = '';
        try {
            if (typeof navigator !== 'undefined' && navigator.clipboard?.readText) {
                text = await navigator.clipboard.readText();
            }
        } catch {
            text = '';
        }

        if (!text && typeof window !== 'undefined' && typeof window.prompt === 'function') {
            text = window.prompt(promptMessage, '') || '';
        }

        if (!text.trim()) {
            return {
                success: false,
                message: 'Import annulé ou presse-papiers vide.',
                state: _computeState()
            };
        }

        return this.importThemeJSON(text);
    },

    /**
     * Force recalculation of dynamic Liquid Glass displacement maps and backdrops.
     */
    refreshLiquidGlass() {
        _lgRefresh();
    },

    /**
     * Register custom app selectors for SVG Liquid Glass optical refraction.
     * @param {Array<{ selector: string, kind?: 'bar'|'topbar'|'modal'|'pill'|'floating', depth?: number, strength?: number, chromaticAberration?: number, blur?: number, saturate?: number, brightness?: number }>} targets
     */
    registerGlassTargets(targets = []) {
        if (!Array.isArray(targets)) return;
        for (const item of targets) {
            if (!item || typeof item.selector !== 'string' || !item.selector.trim()) continue;
            const cfg = {
                selector: item.selector.trim(),
                kind: item.kind || 'bar',
                depth: Number.isFinite(item.depth) ? item.depth : 11,
                strength: Number.isFinite(item.strength) ? item.strength : 56,
                chromaticAberration: Number.isFinite(item.chromaticAberration) ? item.chromaticAberration : 3,
                blur: Number.isFinite(item.blur) ? item.blur : 2.5,
                saturate: Number.isFinite(item.saturate) ? item.saturate : 1.78,
                brightness: Number.isFinite(item.brightness) ? item.brightness : 1.06
            };
            const existingIdx = _lgCustomTargets.findIndex((t) => t.selector === cfg.selector);
            if (existingIdx >= 0) {
                _lgCustomTargets[existingIdx] = cfg;
            } else {
                _lgCustomTargets.push(cfg);
            }
        }
        _lgRefresh();
    },

    /**
     * Subscribe to theme/appearance state changes.
     * @param {Function} fn
     * @returns {Function} Unsubscribe callback
     */
    onChange(fn) {
        if (typeof fn !== 'function') return () => {};
        _listeners.add(fn);
        return () => _listeners.delete(fn);
    },

    /**
     * Check whether the current browser supports SVG filters inside CSS `backdrop-filter`.
     * @returns {boolean}
     */
    supportsLiquidGlassRefraction,

    /**
     * Render a complete, reactive, self-contained appearance settings panel into `containerSelector`.
     * Automatically stays synchronized when state is changed externally.
     *
     * @param {string|HTMLElement} containerSelector
     * @param {object} [options]
     * @param {object} [options.labels] Custom label overrides
     * @param {Function} [options.t] Optional i18n translator `(key, fallback) => string`
     * @param {Function} [options.onToast] Optional toast notifier `(message, type) => void`
     * @returns {Function|null} Cleanup function
     */
    renderSettingsPanel(containerSelector, options = {}) {
        _ensureInitialized();
        if (typeof document === 'undefined') return null;

        const container = typeof containerSelector === 'string'
            ? document.querySelector(containerSelector)
            : containerSelector;
        if (!container) {
            console.warn('[DFWSEngine] renderSettingsPanel: container not found:', containerSelector);
            return null;
        }

        // Clean up any previous panel instance attached to this container
        const prevCleanup = _panelCleanups.get(container);
        if (prevCleanup) prevCleanup();

        const label = (key) => {
            const custom = options.labels?.[key];
            const fallback = custom ?? DEFAULT_LABELS[key] ?? key;
            return typeof options.t === 'function' ? options.t(key, fallback) : fallback;
        };

        const notifyToast = (message, type = 'info') => {
            if (typeof options.onToast === 'function') {
                options.onToast(message, type);
            } else if (typeof window !== 'undefined' && typeof window.DFWSShell?.toast === 'function') {
                window.DFWSShell.toast(message, { type });
            }
        };

        const state = _computeState();

        const styleOptionsHtml = Object.values(DFWS_STYLES).map((s) =>
            `<option value="${_escapeHtml(s.id)}">${_escapeHtml(s.label)}</option>`
        ).join('');

        const presetButtonsHtml = Object.values(DFWS_PRESETS).map((p) => `
            <button type="button" class="dfws-preset-btn" data-dfws-preset-btn="${_escapeHtml(p.id)}" title="${_escapeHtml(p.name)}">
                <span class="dfws-preset-swatch" style="background:${_escapeHtml(p.colors['--dfws-accent'])};"></span>
                <span class="dfws-preset-emoji" aria-hidden="true">${_escapeHtml(p.emoji)}</span>
                <span class="dfws-preset-name">${_escapeHtml(p.name)}</span>
            </button>
        `).join('') + `
            <button type="button" class="dfws-preset-btn" data-dfws-preset-btn="custom" title="${_escapeHtml(label('preset_custom'))}">
                <span class="dfws-preset-swatch" style="background:conic-gradient(#ff00cc,#ffc000,#00bcd4,#ff00cc);"></span>
                <span class="dfws-preset-emoji" aria-hidden="true">✏️</span>
                <span class="dfws-preset-name">${_escapeHtml(label('preset_custom'))}</span>
            </button>
        `;

        const colorChipsHtml = DFWS_CUSTOMIZABLE_VARS.map((v) => `
            <label class="dfws-color-chip">
                <input type="color" class="dfws-color-input" data-dfws-color-var="${_escapeHtml(v.key)}" value="${_escapeHtml(state.colors[v.key] || v.default)}">
                <span>${_escapeHtml(v.label)}</span>
            </label>
        `).join('');

        const fontOptionsHtml = Object.values(DFWS_FONTS).map((f) =>
            `<option value="${_escapeHtml(f.id)}">${_escapeHtml(f.label)}</option>`
        ).join('');

        const scaleOptionsHtml = Object.values(DFWS_SCALES).map((s) =>
            `<option value="${_escapeHtml(s.id)}">${_escapeHtml(s.label)}</option>`
        ).join('');

        const radiusOptionsHtml = Object.values(DFWS_RADII).map((r) =>
            `<option value="${_escapeHtml(r.id)}">${_escapeHtml(r.label)}</option>`
        ).join('');

        const densityOptionsHtml = Object.values(DFWS_DENSITIES).map((d) =>
            `<option value="${_escapeHtml(d.id)}">${_escapeHtml(d.label)}</option>`
        ).join('');

        const glassQualityOptionsHtml = Object.values(DFWS_GLASS_QUALITIES).map((g) =>
            `<option value="${_escapeHtml(g.id)}">${_escapeHtml(g.label)}</option>`
        ).join('');

        const perfOptionsHtml = Object.values(DFWS_PERF_MODES).map((m) =>
            `<option value="${_escapeHtml(m.id)}">${_escapeHtml(m.label)}</option>`
        ).join('');

        container.innerHTML = `
            <div class="dfws-settings">
                <section class="dfws-settings-section">
                    <h3 class="dfws-settings-section-title">${_escapeHtml(label('section_style'))}</h3>

                    <div class="dfws-settings-row">
                        <div class="dfws-settings-info">
                            <span class="dfws-settings-label">${_escapeHtml(label('style_title'))}</span>
                            <span class="dfws-settings-desc">${_escapeHtml(label('style_desc'))}</span>
                        </div>
                        <div class="dfws-settings-control">
                            <select class="dfws-select" data-dfws-control="style">${styleOptionsHtml}</select>
                        </div>
                    </div>

                    <div class="dfws-settings-row dfws-settings-row--stack">
                        <div class="dfws-settings-info" style="flex:1 1 100%;">
                            <span class="dfws-settings-label">${_escapeHtml(label('preset_title'))}</span>
                            <span class="dfws-settings-desc">${_escapeHtml(label('preset_desc'))}</span>
                        </div>
                        <div class="dfws-preset-grid" data-dfws-control="preset-grid" style="width:100%;">
                            ${presetButtonsHtml}
                        </div>
                        <div class="dfws-custom-colors-wrap" data-dfws-control="custom-colors-wrap" style="display:none;width:100%;">
                            <div class="dfws-settings-desc" style="margin-bottom:8px;font-weight:600;">${_escapeHtml(label('custom_colors_title'))}</div>
                            <div class="dfws-color-grid">
                                ${colorChipsHtml}
                            </div>
                        </div>
                    </div>
                </section>

                <section class="dfws-settings-section">
                    <h3 class="dfws-settings-section-title">${_escapeHtml(label('section_layout'))}</h3>

                    <div class="dfws-settings-row">
                        <div class="dfws-settings-info">
                            <span class="dfws-settings-label">${_escapeHtml(label('font_title'))}</span>
                            <span class="dfws-settings-desc">${_escapeHtml(label('font_desc'))}</span>
                        </div>
                        <div class="dfws-settings-control">
                            <select class="dfws-select" data-dfws-control="font">${fontOptionsHtml}</select>
                        </div>
                    </div>

                    <div class="dfws-settings-row">
                        <div class="dfws-settings-info">
                            <span class="dfws-settings-label">${_escapeHtml(label('scale_title'))}</span>
                            <span class="dfws-settings-desc">${_escapeHtml(label('scale_desc'))}</span>
                        </div>
                        <div class="dfws-settings-control">
                            <select class="dfws-select" data-dfws-control="scale">${scaleOptionsHtml}</select>
                        </div>
                    </div>

                    <div class="dfws-settings-row">
                        <div class="dfws-settings-info">
                            <span class="dfws-settings-label">${_escapeHtml(label('radius_title'))}</span>
                            <span class="dfws-settings-desc">${_escapeHtml(label('radius_desc'))}</span>
                        </div>
                        <div class="dfws-settings-control">
                            <select class="dfws-select" data-dfws-control="radius">${radiusOptionsHtml}</select>
                        </div>
                    </div>

                    <div class="dfws-settings-row">
                        <div class="dfws-settings-info">
                            <span class="dfws-settings-label">${_escapeHtml(label('density_title'))}</span>
                            <span class="dfws-settings-desc">${_escapeHtml(label('density_desc'))}</span>
                        </div>
                        <div class="dfws-settings-control">
                            <select class="dfws-select" data-dfws-control="density">${densityOptionsHtml}</select>
                        </div>
                    </div>
                </section>

                <section class="dfws-settings-section">
                    <h3 class="dfws-settings-section-title">${_escapeHtml(label('section_effects'))}</h3>

                    <div class="dfws-settings-row" data-dfws-row="glass-quality" style="display:none;">
                        <div class="dfws-settings-info">
                            <span class="dfws-settings-label">${_escapeHtml(label('glass_quality_title'))}</span>
                            <span class="dfws-settings-desc">${_escapeHtml(label('glass_quality_desc'))}</span>
                        </div>
                        <div class="dfws-settings-control">
                            <select class="dfws-select" data-dfws-control="glassQuality">${glassQualityOptionsHtml}</select>
                        </div>
                    </div>

                    <div class="dfws-settings-row">
                        <div class="dfws-settings-info">
                            <span class="dfws-settings-label">${_escapeHtml(label('motion_title'))}</span>
                            <span class="dfws-settings-desc">${_escapeHtml(label('motion_desc'))}</span>
                        </div>
                        <div class="dfws-settings-control">
                            <input type="checkbox" class="dfws-toggle" data-dfws-control="reducedMotion" aria-label="${_escapeHtml(label('motion_title'))}">
                        </div>
                    </div>

                    <div class="dfws-settings-row">
                        <div class="dfws-settings-info">
                            <span class="dfws-settings-label">${_escapeHtml(label('perf_title'))}</span>
                            <span class="dfws-settings-desc" data-dfws-perf-status>${_escapeHtml(label('perf_desc_auto'))}</span>
                        </div>
                        <div class="dfws-settings-control">
                            <select class="dfws-select" data-dfws-control="perfMode">${perfOptionsHtml}</select>
                        </div>
                    </div>
                </section>

                <section class="dfws-settings-section">
                    <h3 class="dfws-settings-section-title">${_escapeHtml(label('section_portability'))}</h3>

                    <div class="dfws-settings-row">
                        <div class="dfws-settings-info">
                            <span class="dfws-settings-label">${_escapeHtml(label('sync_title'))}</span>
                            <span class="dfws-settings-desc" data-dfws-sync-status>${_escapeHtml(label('sync_desc_off'))}</span>
                        </div>
                        <div class="dfws-settings-control" style="display:flex;align-items:center;gap:8px;">
                            <button type="button" class="dfws-btn dfws-btn--ghost dfws-btn--sm" data-dfws-action="sync-now" style="display:none;">🔄 ${_escapeHtml(label('sync_btn_now'))}</button>
                            <input type="checkbox" class="dfws-toggle" data-dfws-control="crossAppSync" aria-label="${_escapeHtml(label('sync_title'))}">
                        </div>
                    </div>

                    <div class="dfws-settings-actions">
                        <button type="button" class="dfws-btn dfws-btn--secondary dfws-btn--sm" data-dfws-action="export-file">📤 ${_escapeHtml(label('btn_export_file'))}</button>
                        <label class="dfws-btn dfws-btn--secondary dfws-btn--sm" style="cursor:pointer;">
                            📥 ${_escapeHtml(label('btn_import_file'))}
                            <input type="file" accept=".dfwstheme,.json,application/json" data-dfws-action="import-file" style="display:none;">
                        </label>
                        <button type="button" class="dfws-btn dfws-btn--secondary dfws-btn--sm" data-dfws-action="copy-json">📋 ${_escapeHtml(label('btn_copy_json'))}</button>
                        <button type="button" class="dfws-btn dfws-btn--secondary dfws-btn--sm" data-dfws-action="paste-json">📌 ${_escapeHtml(label('btn_paste_json'))}</button>
                        <button type="button" class="dfws-btn dfws-btn--danger dfws-btn--sm" data-dfws-action="reset">↩️ ${_escapeHtml(label('btn_reset'))}</button>
                    </div>
                </section>
            </div>
        `;

        const rootEl = container.querySelector('.dfws-settings');
        const styleSel = rootEl.querySelector('[data-dfws-control="style"]');
        const presetBtns = rootEl.querySelectorAll('[data-dfws-preset-btn]');
        const customColorsWrap = rootEl.querySelector('[data-dfws-control="custom-colors-wrap"]');
        const colorInputs = rootEl.querySelectorAll('[data-dfws-color-var]');
        const fontSel = rootEl.querySelector('[data-dfws-control="font"]');
        const scaleSel = rootEl.querySelector('[data-dfws-control="scale"]');
        const radiusSel = rootEl.querySelector('[data-dfws-control="radius"]');
        const densitySel = rootEl.querySelector('[data-dfws-control="density"]');
        const glassRow = rootEl.querySelector('[data-dfws-row="glass-quality"]');
        const glassSel = rootEl.querySelector('[data-dfws-control="glassQuality"]');
        const motionToggle = rootEl.querySelector('[data-dfws-control="reducedMotion"]');
        const perfSel = rootEl.querySelector('[data-dfws-control="perfMode"]');
        const perfStatusEl = rootEl.querySelector('[data-dfws-perf-status]');
        const syncToggle = rootEl.querySelector('[data-dfws-control="crossAppSync"]');
        const syncStatusEl = rootEl.querySelector('[data-dfws-sync-status]');
        const syncNowBtn = rootEl.querySelector('[data-dfws-action="sync-now"]');
        const fileInput = rootEl.querySelector('[data-dfws-action="import-file"]');

        const syncStatusUI = () => {
            if (!rootEl.isConnected) return;
            const st = this.getCrossAppSyncStatus();
            if (syncToggle) syncToggle.checked = st.enabled;
            if (syncNowBtn) syncNowBtn.style.display = st.enabled ? '' : 'none';
            if (syncStatusEl) {
                const timeNote = st.lastSyncAt
                    ? ` · Dernière synchro ${new Date(st.lastSyncAt).toLocaleTimeString('fr-FR', { hour: '2-digit', minute: '2-digit', second: '2-digit' })}`
                    : '';
                if (!st.enabled) {
                    syncStatusEl.textContent = label('sync_desc_off');
                } else if (st.mode === 'hub') {
                    const partNote = st.partitioned ? ' (relai App Switcher actif pour domaines tiers)' : '';
                    syncStatusEl.textContent = `Connectée au hub ui.dualsfwshield.be${partNote}${timeNote}`;
                } else if (st.mode === 'connecting') {
                    syncStatusEl.textContent = 'Connexion au hub ui.dualsfwshield.be…';
                } else if (st.mode === 'local-channel') {
                    syncStatusEl.textContent = `Canal local + relai App Switcher actifs${timeNote}`;
                } else {
                    syncStatusEl.textContent = 'Relai App Switcher actif (hub distant hors-ligne).';
                }
            }
        };

        const syncUI = (snapshot) => {
            if (!rootEl.isConnected) return;
            styleSel.value = snapshot.style;
            fontSel.value = snapshot.font;
            scaleSel.value = snapshot.scale;
            radiusSel.value = snapshot.radius;
            densitySel.value = snapshot.density;
            glassSel.value = snapshot.glassQuality;
            motionToggle.checked = snapshot.reducedMotion;
            perfSel.value = snapshot.perfMode;

            glassRow.style.display = snapshot.style === 'liquid-glass' ? '' : 'none';
            customColorsWrap.style.display = snapshot.preset === 'custom' ? '' : 'none';

            presetBtns.forEach((btn) => {
                btn.classList.toggle('is-active', btn.dataset.dfwsPresetBtn === snapshot.preset);
            });

            colorInputs.forEach((inp) => {
                const varName = inp.dataset.dfwsColorVar;
                const val = snapshot.colors[varName];
                if (val && inp.value.toLowerCase() !== val.toLowerCase()) {
                    inp.value = val;
                }
            });

            if (perfStatusEl) {
                if (snapshot.perfMode === 'low') {
                    perfStatusEl.textContent = label('perf_desc_low');
                } else if (snapshot.perfMode === 'high') {
                    perfStatusEl.textContent = label('perf_desc_high');
                } else {
                    const hw = snapshot.detectedLowEnd ? 'appareil modeste détecté' : 'appareil standard/rapide';
                    perfStatusEl.textContent = `${label('perf_desc_auto')} (${hw})`;
                }
            }

            syncStatusUI();
        };

        // Initial UI sync
        syncUI(state);

        // Bind DOM events
        styleSel.addEventListener('change', (e) => {
            this.setStyle(e.target.value);
            notifyToast('Style mis à jour', 'success');
        });

        presetBtns.forEach((btn) => {
            btn.addEventListener('click', () => {
                this.setPreset(btn.dataset.dfwsPresetBtn);
                notifyToast('Palette appliquée', 'success');
            });
        });

        colorInputs.forEach((inp) => {
            inp.addEventListener('input', (e) => {
                this.setCustomColor(e.target.dataset.dfwsColorVar, e.target.value);
            });
        });

        fontSel.addEventListener('change', (e) => {
            this.setFont(e.target.value);
            notifyToast('Police mise à jour', 'success');
        });

        scaleSel.addEventListener('change', (e) => {
            this.setScale(e.target.value);
            notifyToast('Taille du texte mise à jour', 'success');
        });

        radiusSel.addEventListener('change', (e) => {
            this.setRadius(e.target.value);
            notifyToast('Arrondi des cartes mis à jour', 'success');
        });

        densitySel.addEventListener('change', (e) => {
            this.setDensity(e.target.value);
            notifyToast('Densité de grille mise à jour', 'success');
        });

        glassSel.addEventListener('change', (e) => {
            this.setGlassQuality(e.target.value);
            notifyToast('Qualité Liquid Glass mise à jour', 'success');
        });

        motionToggle.addEventListener('change', (e) => {
            this.setReducedMotion(e.target.checked);
            notifyToast('Préférence d’animation enregistrée', 'info');
        });

        perfSel.addEventListener('change', (e) => {
            this.setPerfMode(e.target.value);
            notifyToast('Mode performance mis à jour', 'info');
        });

        rootEl.querySelector('[data-dfws-action="export-file"]')?.addEventListener('click', () => {
            this.downloadThemeFile();
            notifyToast('Fichier .dfwstheme téléchargé', 'success');
        });

        fileInput?.addEventListener('change', async (e) => {
            const file = e.target.files?.[0];
            if (!file) return;
            try {
                const text = await file.text();
                const res = this.importThemeJSON(text);
                notifyToast(res.message, res.success ? 'success' : 'danger');
            } catch (err) {
                notifyToast(`Erreur lecture fichier : ${err?.message || 'inconnue'}`, 'danger');
            } finally {
                e.target.value = '';
            }
        });

        rootEl.querySelector('[data-dfws-action="copy-json"]')?.addEventListener('click', async () => {
            const res = await this.copyThemeToClipboard();
            notifyToast(res.message, res.success ? 'success' : 'danger');
        });

        rootEl.querySelector('[data-dfws-action="paste-json"]')?.addEventListener('click', async () => {
            const res = await this.pasteThemeFromClipboard(label('paste_prompt'));
            notifyToast(res.message, res.success ? 'success' : 'danger');
        });

        rootEl.querySelector('[data-dfws-action="reset"]')?.addEventListener('click', () => {
            this.reset();
            notifyToast('Thème réinitialisé aux valeurs par défaut', 'info');
        });

        syncToggle?.addEventListener('change', (e) => {
            this.setCrossAppSync(e.target.checked);
            notifyToast(
                e.target.checked ? 'Synchronisation inter-apps activée' : 'Synchronisation inter-apps désactivée',
                'info'
            );
        });

        syncNowBtn?.addEventListener('click', async () => {
            const res = await this.syncNow();
            notifyToast(res.message, res.success ? 'success' : 'info');
        });

        const onSyncStatusEvt = () => syncStatusUI();
        document.addEventListener('dfws:syncstatus', onSyncStatusEvt);

        const unsubscribe = this.onChange(syncUI);
        const cleanup = () => {
            unsubscribe();
            document.removeEventListener('dfws:syncstatus', onSyncStatusEvt);
            _panelCleanups.delete(container);
        };
        _panelCleanups.set(container, cleanup);
        return cleanup;
    }
};

export default DFWSEngine;

if (typeof window !== 'undefined') {
    window.DFWSEngine = DFWSEngine;
}
