import React from 'react';
import { describe, it, expect, vi } from 'vitest';
import { render, screen, fireEvent } from '@testing-library/react';
import { FluentProvider } from '@fluentui/react-components';
import { Citations } from '../../src/taskpane/components/Citations';
import { bnpLightTheme } from '../../src/taskpane/theme';

function wrap(ui: React.ReactElement) {
  return render(<FluentProvider theme={bnpLightTheme}>{ui}</FluentProvider>);
}

describe('Citations', () => {
  it('Citations_WithEmptySources_RendersNothing', () => {
    const { container } = wrap(<Citations sources={[]} />);
    expect(container.textContent).toBe('');
  });

  it('Citations_WithTwoSources_RendersSubjectAndSenderForEach', () => {
    wrap(
      <Citations
        sources={[
          { id: 'msg1', subject: 'Hello', from: 'alice@example.com' },
          { id: 'msg2', subject: 'Budget', from: 'bob@example.com' },
        ]}
      />
    );
    expect(screen.queryByText('Sources')).not.toBeNull();
    expect(screen.queryByText('Hello — alice@example.com')).not.toBeNull();
    expect(screen.queryByText('Budget — bob@example.com')).not.toBeNull();
  });

  it('Citations_WithSourceMissingSender_RendersSubjectOnly', () => {
    wrap(<Citations sources={[{ id: 'msg1', subject: 'Untracked', from: '' }]} />);
    expect(screen.queryByText('Untracked')).not.toBeNull();
  });

  it('Citations_WithoutOnOpenProvided_RendersStaticTextAsBefore', () => {
    wrap(<Citations sources={[{ id: 'msg1', subject: 'Hello', from: 'alice@example.com' }]} />);
    expect(screen.queryByRole('button')).toBeNull();
    expect(screen.queryByText('Hello — alice@example.com')).not.toBeNull();
  });

  it('Citations_WithOnOpenProvided_SubjectIsClickableAndCallsOnOpenWithId', () => {
    const onOpen = vi.fn();
    wrap(
      <Citations
        sources={[{ id: 'msg1', subject: 'Hello', from: 'alice@example.com' }]}
        onOpen={onOpen}
      />
    );
    fireEvent.click(screen.getByRole('button', { name: 'Hello — alice@example.com' }));
    expect(onOpen).toHaveBeenCalledWith('msg1');
  });
});
