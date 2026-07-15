import { daysUntil, getExpiryTier, TIER_COLORS } from './expiry';

const today = new Date(2026, 6, 15); // 2026-07-15, local midnight-ish

describe('daysUntil', () => {
  it('is 0 when expiry is today', () => {
    expect(daysUntil(new Date(2026, 6, 15), today)).toBe(0);
  });
  it('is positive in the future and negative in the past', () => {
    expect(daysUntil(new Date(2026, 6, 25), today)).toBe(10);
    expect(daysUntil(new Date(2026, 6, 5), today)).toBe(-10);
  });
  it('ignores time-of-day (whole calendar days)', () => {
    expect(daysUntil(new Date(2026, 6, 16, 23, 59), new Date(2026, 6, 15, 0, 1))).toBe(1);
  });
});

describe('getExpiryTier', () => {
  it('returns none when no date', () => {
    expect(getExpiryTier(undefined, today)).toBe('none');
  });
  it('expired for any past date', () => {
    expect(getExpiryTier(new Date(2026, 6, 14), today)).toBe('expired');
  });
  it('critical from 0 through 30 days', () => {
    expect(getExpiryTier(new Date(2026, 6, 15), today)).toBe('critical'); // 0
    expect(getExpiryTier(new Date(2026, 7, 14), today)).toBe('critical'); // 30
  });
  it('warning from 31 through 90 days', () => {
    expect(getExpiryTier(new Date(2026, 7, 15), today)).toBe('warning');  // 31
    expect(getExpiryTier(new Date(2026, 9, 13), today)).toBe('warning');  // 90
  });
  it('healthy beyond 90 days', () => {
    expect(getExpiryTier(new Date(2026, 9, 14), today)).toBe('healthy');  // 91
  });
  it('exposes a color per tier', () => {
    expect(TIER_COLORS.critical).toBe('#d13438');
  });
});
