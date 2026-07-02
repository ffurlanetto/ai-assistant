import { describe, it, expect } from 'vitest';
import { bnpBrand, bnpLightTheme } from '../src/taskpane/theme';

describe('bnp theme', () => {
  it('BnpBrand_PrimaryShade_IsBnpGreen', () => {
    // La graine de marque (#00965E) doit apparaître dans la rampe.
    const values = Object.values(bnpBrand).map(v => v.toLowerCase());
    expect(values).toContain('#00965e');
  });

  it('BnpLightTheme_BrandBackground_IsDefined', () => {
    expect(bnpLightTheme.colorBrandBackground).toBeTruthy();
  });
});
