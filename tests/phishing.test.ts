import { describe, it, expect } from 'vitest';
import {
  hasSenderDomainMismatch,
  hasUrgencyLanguage,
  detectPhishingSignals,
  isPhishingSuspected,
  PHISHING_SIGNAL_THRESHOLD,
} from '../src/taskpane/phishing';
import type { EmailContext } from '../src/taskpane/office-mail';

describe('hasSenderDomainMismatch', () => {
  it('HasSenderDomainMismatch_WithMatchingDomain_ReturnsFalse', () => {
    expect(hasSenderDomainMismatch('Acme Support', 'support@acme.com')).toBe(false);
  });

  it('HasSenderDomainMismatch_WithNoDomainLikeTokenInDisplayName_ReturnsFalse', () => {
    expect(hasSenderDomainMismatch('Jane Doe', 'jane.doe@example.com')).toBe(false);
  });

  it('HasSenderDomainMismatch_WithEmptyDisplayName_ReturnsFalse', () => {
    expect(hasSenderDomainMismatch('', 'someone@example.com')).toBe(false);
  });

  it('HasSenderDomainMismatch_WithUnparsableFromAddress_ReturnsFalse', () => {
    expect(hasSenderDomainMismatch('PayPal Security (paypal.com)', 'not-an-email')).toBe(false);
  });

  it('HasSenderDomainMismatch_WithEmbeddedEmailDomainDiffering_ReturnsTrue', () => {
    // Classic spoof: display name shows a trusted-looking address while the
    // actual sending address is on a different (lookalike) domain.
    expect(
      hasSenderDomainMismatch('billing@paypal.com', 'billing@paypal-verify-secure.ru')
    ).toBe(true);
  });

  it('HasSenderDomainMismatch_WithBareDomainTokenDiffering_ReturnsTrue', () => {
    expect(hasSenderDomainMismatch('PayPal Security (paypal.com)', 'security@totally-fake.xyz')).toBe(
      true
    );
  });

  it('HasSenderDomainMismatch_WithDomainTokenCaseDiffering_StillMatchesAsEqual', () => {
    expect(hasSenderDomainMismatch('Support PAYPAL.COM', 'support@paypal.com')).toBe(false);
  });
});

describe('hasUrgencyLanguage', () => {
  it('HasUrgencyLanguage_WithNoPressurePhrases_ReturnsFalse', () => {
    expect(hasUrgencyLanguage('Team lunch Friday', 'Let\'s grab lunch at noon.')).toBe(false);
  });

  it('HasUrgencyLanguage_WithPhraseInSubject_ReturnsTrue', () => {
    expect(hasUrgencyLanguage('Urgent action required', 'Please see attached.')).toBe(true);
  });

  it('HasUrgencyLanguage_WithPhraseInBody_ReturnsTrue', () => {
    expect(
      hasUrgencyLanguage('Account update', 'Please verify your account within 24 hours.')
    ).toBe(true);
  });

  it('HasUrgencyLanguage_IsCaseInsensitive', () => {
    expect(hasUrgencyLanguage('URGENT ACTION REQUIRED', '')).toBe(true);
  });
});

function ctx(overrides: Partial<EmailContext> = {}): EmailContext {
  return {
    subject: 'Meeting notes',
    body: 'Here are the notes from today.',
    from: 'colleague@corp.com',
    fromDisplayName: 'Colleague',
    ...overrides,
  };
}

describe('detectPhishingSignals / isPhishingSuspected', () => {
  it('DetectPhishingSignals_WithZeroSignals_ReturnsEmptyArrayAndNotSuspected', () => {
    const signals = detectPhishingSignals(ctx());
    expect(signals).toEqual([]);
    expect(isPhishingSuspected(signals)).toBe(false);
  });

  it('DetectPhishingSignals_WithOnlyUrgencyLanguage_ReturnsOneSignalAndNotSuspected', () => {
    const signals = detectPhishingSignals(
      ctx({ subject: 'Urgent action required', body: 'Please respond.' })
    );
    expect(signals).toEqual(['urgency-language']);
    expect(isPhishingSuspected(signals)).toBe(false);
  });

  it('DetectPhishingSignals_WithOnlySenderMismatch_ReturnsOneSignalAndNotSuspected', () => {
    const signals = detectPhishingSignals(
      ctx({ fromDisplayName: 'billing@paypal.com', from: 'billing@paypal-verify.ru' })
    );
    expect(signals).toEqual(['sender-domain-mismatch']);
    expect(isPhishingSuspected(signals)).toBe(false);
  });

  it('DetectPhishingSignals_WithTwoSignals_ReturnsBothAndIsSuspected', () => {
    const signals = detectPhishingSignals(
      ctx({
        fromDisplayName: 'billing@paypal.com',
        from: 'billing@paypal-verify.ru',
        subject: 'Your account will be suspended',
        body: 'Verify your account immediately.',
      })
    );
    expect(signals).toEqual(
      expect.arrayContaining(['sender-domain-mismatch', 'urgency-language'])
    );
    expect(signals).toHaveLength(2);
    expect(isPhishingSuspected(signals)).toBe(true);
  });

  it('DetectPhishingSignals_WithMissingFromDisplayName_TreatsAsNoMismatchSignal', () => {
    const { fromDisplayName: _unused, ...rest } = ctx();
    const signals = detectPhishingSignals(rest as EmailContext);
    expect(signals).not.toContain('sender-domain-mismatch');
  });

  it('IsPhishingSuspected_RequiresAtLeastTheConfiguredThreshold', () => {
    expect(PHISHING_SIGNAL_THRESHOLD).toBe(2);
    expect(isPhishingSuspected(['urgency-language'])).toBe(false);
    expect(isPhishingSuspected(['urgency-language', 'sender-domain-mismatch'])).toBe(true);
  });
});
