import { describe, it, expect } from 'vitest';
import { bnpBrand, bnpDarkTheme, bnpLightTheme } from '../src/taskpane/theme';

describe('bnp theme', () => {
  it('BnpBrand_PrimaryShade_IsBnpGreen', () => {
    // The brand seed color (#00965E) must appear in the ramp.
    const values = Object.values(bnpBrand).map(v => v.toLowerCase());
    expect(values).toContain('#00965e');
  });

  it('BnpLightTheme_BrandBackground_IsDefined', () => {
    expect(bnpLightTheme.colorBrandBackground).toBeTruthy();
  });
});

describe('bnpDarkTheme (Axis 12: dark mode)', () => {
  it('BnpDarkTheme_BrandBackground_IsDefined', () => {
    expect(bnpDarkTheme.colorBrandBackground).toBeTruthy();
  });

  it('BnpDarkTheme_NeutralBackground_DiffersFromLightTheme', () => {
    // Sanity check the derived tokens actually inverted — a dark theme
    // whose background token matches the light theme's would indicate
    // createDarkTheme silently failed to produce a usable dark variant.
    expect(bnpDarkTheme.colorNeutralBackground1).not.toBe(bnpLightTheme.colorNeutralBackground1);
  });

  it('BnpDarkTheme_NeutralForeground_DiffersFromLightTheme', () => {
    expect(bnpDarkTheme.colorNeutralForeground1).not.toBe(bnpLightTheme.colorNeutralForeground1);
  });

  it('BnpDarkTheme_ForegroundAndBackground_HaveReasonableContrast', () => {
    // Not a full WCAG contrast computation, but a cheap sanity check that
    // createDarkTheme produced a dark background paired with a light
    // foreground (and not, say, two near-identical dark colors) — the
    // failure mode a human reviewer should be alerted to on first sideload.
    const toLuminanceProxy = (hex: string): number => {
      const clean = hex.replace('#', '');
      const r = parseInt(clean.slice(0, 2), 16);
      const g = parseInt(clean.slice(2, 4), 16);
      const b = parseInt(clean.slice(4, 6), 16);
      return (r + g + b) / 3;
    };
    const bg = toLuminanceProxy(bnpDarkTheme.colorNeutralBackground1 as string);
    const fg = toLuminanceProxy(bnpDarkTheme.colorNeutralForeground1 as string);
    expect(Math.abs(fg - bg)).toBeGreaterThan(150);
  });
});
