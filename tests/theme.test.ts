import { describe, it, expect } from 'vitest';
import { bnpBrand, bnpLightTheme } from '../src/taskpane/theme';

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
