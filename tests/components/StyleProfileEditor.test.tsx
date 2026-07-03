import React from 'react';
import { describe, it, expect, vi } from 'vitest';
import { render, screen, fireEvent } from '@testing-library/react';
import { FluentProvider, webLightTheme } from '@fluentui/react-components';
import { StyleProfileEditor } from '../../src/taskpane/components/StyleProfileEditor';
import type { StyleProfile } from '../../src/taskpane/settings';

const PROFILE: StyleProfile = {
  tone: 'Formal',
  length: 'Short',
  greeting: 'Hi',
  signature: 'Best',
  language: 'English',
  dosAndDonts: ['Be concise'],
};

function wrap(ui: React.ReactElement) {
  return render(<FluentProvider theme={webLightTheme}>{ui}</FluentProvider>);
}

describe('StyleProfileEditor', () => {
  it('StyleProfileEditor_WithProfile_RendersFieldValues', () => {
    wrap(<StyleProfileEditor value={PROFILE} onChange={vi.fn()} />);
    expect((screen.getByLabelText(/greeting/i) as HTMLInputElement).value).toBe('Hi');
    expect(screen.getByText('Be concise')).not.toBeNull();
  });

  it('StyleProfileEditor_WhenGreetingEdited_CallsOnChange', () => {
    const onChange = vi.fn();
    wrap(<StyleProfileEditor value={PROFILE} onChange={onChange} />);
    fireEvent.change(screen.getByLabelText(/greeting/i), { target: { value: 'Hello' } });
    expect(onChange).toHaveBeenCalledWith(expect.objectContaining({ greeting: 'Hello' }));
  });

  it('StyleProfileEditor_WhenRuleAdded_CallsOnChangeWithAppendedRule', () => {
    const onChange = vi.fn();
    wrap(<StyleProfileEditor value={PROFILE} onChange={onChange} />);
    fireEvent.change(screen.getByLabelText(/new rule/i), { target: { value: 'No jargon' } });
    fireEvent.click(screen.getByRole('button', { name: /add rule/i }));
    expect(onChange).toHaveBeenCalledWith(
      expect.objectContaining({ dosAndDonts: ['Be concise', 'No jargon'] })
    );
  });

  it('StyleProfileEditor_WhenRuleRemoved_CallsOnChangeWithoutRule', () => {
    const onChange = vi.fn();
    wrap(<StyleProfileEditor value={PROFILE} onChange={onChange} />);
    fireEvent.click(screen.getByRole('button', { name: /remove be concise/i }));
    expect(onChange).toHaveBeenCalledWith(expect.objectContaining({ dosAndDonts: [] }));
  });

  it('StyleProfileEditor_WhenOverBudget_ShowsError', () => {
    const huge: StyleProfile = { ...PROFILE, signature: 'x'.repeat(3000) };
    wrap(<StyleProfileEditor value={huge} onChange={vi.fn()} />);
    expect(screen.getByText(/too large/i)).not.toBeNull();
  });

  it('StyleProfileEditor_WithNullValue_RendersEmptyEditor', () => {
    wrap(<StyleProfileEditor value={null} onChange={vi.fn()} />);
    expect((screen.getByLabelText(/greeting/i) as HTMLInputElement).value).toBe('');
  });
});
