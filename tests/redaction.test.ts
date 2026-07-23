import { describe, it, expect } from 'vitest';
import { redactSensitiveContent } from '../src/taskpane/redaction';

describe('redactSensitiveContent', () => {
  it('RedactSensitiveContent_WithNoMatches_LeavesTextUnchanged', () => {
    const text = 'Let\'s meet tomorrow at 10am to discuss the quarterly roadmap.';
    expect(redactSensitiveContent(text)).toBe(text);
  });

  it('RedactSensitiveContent_WithEmptyString_ReturnsEmptyString', () => {
    expect(redactSensitiveContent('')).toBe('');
  });

  it('RedactSensitiveContent_WithEmailAddress_RedactsIt', () => {
    const result = redactSensitiveContent('Reach me at jane.doe@example.com for details.');
    expect(result).toBe('Reach me at [REDACTED:EMAIL] for details.');
  });

  it('RedactSensitiveContent_WithMultipleEmailAddresses_RedactsEachOne', () => {
    const result = redactSensitiveContent('cc alice@corp.com and bob@corp.com please.');
    expect(result).toBe('cc [REDACTED:EMAIL] and [REDACTED:EMAIL] please.');
  });

  it('RedactSensitiveContent_WithPhoneNumberHyphenated_RedactsIt', () => {
    const result = redactSensitiveContent('Call me at 415-555-0182 today.');
    expect(result).toBe('Call me at [REDACTED:PHONE] today.');
  });

  it('RedactSensitiveContent_WithPhoneNumberParenthesized_RedactsIt', () => {
    const result = redactSensitiveContent('Office: (415) 555-0182.');
    expect(result).toBe('Office: [REDACTED:PHONE].');
  });

  it('RedactSensitiveContent_WithPhoneNumberWithCountryCode_RedactsIt', () => {
    const result = redactSensitiveContent('Reach me at +1 415-555-0182 anytime.');
    expect(result).toBe('Reach me at [REDACTED:PHONE] anytime.');
  });

  it('RedactSensitiveContent_WithSsnShapedString_RedactsIt', () => {
    const result = redactSensitiveContent('My SSN is 123-45-6789, please file it.');
    expect(result).toBe('My SSN is [REDACTED:SSN], please file it.');
  });

  it('RedactSensitiveContent_WithCreditCardSpaced_RedactsIt', () => {
    const result = redactSensitiveContent('Card number: 4111 1111 1111 1111 exp 12/29.');
    expect(result).toBe('Card number: [REDACTED:CREDIT_CARD] exp 12/29.');
  });

  it('RedactSensitiveContent_WithCreditCardHyphenated_RedactsIt', () => {
    const result = redactSensitiveContent('4111-1111-1111-1111 is the number.');
    expect(result).toBe('[REDACTED:CREDIT_CARD] is the number.');
  });

  it('RedactSensitiveContent_WithCreditCardNoSeparators_RedactsIt', () => {
    const result = redactSensitiveContent('Use card 4111111111111111 for this order.');
    expect(result).toBe('Use card [REDACTED:CREDIT_CARD] for this order.');
  });

  it('RedactSensitiveContent_WithJwtShapedToken_RedactsIt', () => {
    const jwt =
      'eyJhbGciOiJIUzI1NiJ9.eyJzdWIiOiIxMjM0NTY3ODkwIn0.dQw4w9WgXcQmine9834jfslkj09s8dfj';
    const result = redactSensitiveContent(`Here is the token: ${jwt}`);
    expect(result).toBe('Here is the token: [REDACTED:TOKEN]');
  });

  it('RedactSensitiveContent_WithBearerToken_RedactsIt', () => {
    const result = redactSensitiveContent(
      'Authorization: Bearer abcdefghijklmnopqrstuvwxyz0123456789'
    );
    expect(result).toBe('Authorization: [REDACTED:TOKEN]');
  });

  it('RedactSensitiveContent_WithOpenAiStyleApiKey_RedactsIt', () => {
    const result = redactSensitiveContent('key: sk-abcdefghijklmnopqrstuvwx');
    expect(result).toContain('[REDACTED:');
    expect(result).not.toContain('sk-abcdefghijklmnopqrstuvwx');
  });

  it('RedactSensitiveContent_WithGitHubStylePat_RedactsIt', () => {
    const result = redactSensitiveContent(
      'token ghp_abcdefghijklmnopqrstuvwxyz0123456789 leaked'
    );
    expect(result).not.toContain('ghp_abcdefghijklmnopqrstuvwxyz0123456789');
  });

  it('RedactSensitiveContent_WithGenericSecretAssignment_RedactsIt', () => {
    const result = redactSensitiveContent('password: SuperSecretValue123');
    expect(result).toBe('[REDACTED:SECRET]');
  });

  it('RedactSensitiveContent_WithApiKeyAssignmentEqualsSign_RedactsIt', () => {
    const result = redactSensitiveContent('api_key=abcdef1234567890');
    expect(result).toBe('[REDACTED:SECRET]');
  });

  it('RedactSensitiveContent_WithMixedSensitiveContent_RedactsEachPattern', () => {
    const result = redactSensitiveContent(
      'Contact jane@example.com or 415-555-0182. SSN 123-45-6789 on file.'
    );
    expect(result).toContain('[REDACTED:EMAIL]');
    expect(result).toContain('[REDACTED:PHONE]');
    expect(result).toContain('[REDACTED:SSN]');
    expect(result).not.toContain('jane@example.com');
    expect(result).not.toContain('415-555-0182');
    expect(result).not.toContain('123-45-6789');
  });

  it('RedactSensitiveContent_WithOrdinaryTenDigitNumberNoSeparator_DoesNotRedactAsPhone', () => {
    // No separators between digit groups and below the credit-card minimum
    // (13 digits) — an order/tracking-style number should survive untouched.
    const text = 'Tracking number 4025551234 for your package.';
    expect(redactSensitiveContent(text)).toBe(text);
  });

  it('RedactSensitiveContent_IsIdempotent_ReapplyingDoesNotChangeAlreadyRedactedText', () => {
    const once = redactSensitiveContent('Email me at jane@example.com.');
    const twice = redactSensitiveContent(once);
    expect(twice).toBe(once);
  });
});
