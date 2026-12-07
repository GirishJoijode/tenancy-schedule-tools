/**
 * Top-level application tools. The segmented switcher renders from this list.
 * `compare` remains the original Argus Enterprise comparison.
 */
export const APP_TOOLS = [
  {
    id: 'standardiser',
    mode: 'standardiser',
    buttonId: 'mode-standardiser-btn',
    viewId: 'view-standardiser',
    label: 'Standardiser',
    description: 'Create standardised valuation schedules',
  },
  {
    id: 'client-compare',
    mode: 'client-compare',
    buttonId: 'mode-client-compare-btn',
    viewId: 'view-client-compare',
    label: 'TS Compare',
    description: 'Compare client tenancy schedules',
  },
  {
    id: 'compare',
    mode: 'compare',
    buttonId: 'mode-compare-btn',
    viewId: 'view-compare',
    label: 'AE Valuation Change',
    description: 'Compare AE valuation periods',
  },
];

export const DEFAULT_APP_TOOL_MODE = 'standardiser';
