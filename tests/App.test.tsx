import { describe, it, expect } from 'vitest';
import { resolveTheme } from '../src/taskpane/App';
import { bnpDarkTheme, bnpLightTheme } from '../src/taskpane/theme';

// resolveTheme is a pure function extracted from App's render logic (Axis 12:
// dark mode) specifically so the preference -> theme mapping can be tested
// without mocking `matchMedia`/rendering the full component tree.
describe('resolveTheme', () => {
  it('ResolveTheme_WithDarkPreference_ReturnsDarkThemeRegardlessOfSystem', () => {
    expect(resolveTheme('dark', false)).toBe(bnpDarkTheme);
    expect(resolveTheme('dark', true)).toBe(bnpDarkTheme);
  });

  it('ResolveTheme_WithLightPreference_ReturnsLightThemeRegardlessOfSystem', () => {
    expect(resolveTheme('light', true)).toBe(bnpLightTheme);
    expect(resolveTheme('light', false)).toBe(bnpLightTheme);
  });

  it('ResolveTheme_WithSystemPreferenceAndSystemPrefersDark_ReturnsDarkTheme', () => {
    expect(resolveTheme('system', true)).toBe(bnpDarkTheme);
  });

  it('ResolveTheme_WithSystemPreferenceAndSystemPrefersLight_ReturnsLightTheme', () => {
    expect(resolveTheme('system', false)).toBe(bnpLightTheme);
  });
});
