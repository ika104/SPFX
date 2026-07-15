export type ExpiryTier = 'expired' | 'critical' | 'warning' | 'healthy';

export const TIER_COLORS: Record<ExpiryTier, string> = {
  expired: '#605e5c',
  critical: '#d13438',
  warning: '#ff8c00',
  healthy: '#107c10'
};

const MS_PER_DAY = 24 * 60 * 60 * 1000;

function atMidnight(d: Date): number {
  return new Date(d.getFullYear(), d.getMonth(), d.getDate()).getTime();
}

export function daysUntil(expiry: Date, today: Date = new Date()): number {
  return Math.round((atMidnight(expiry) - atMidnight(today)) / MS_PER_DAY);
}

export function getExpiryTier(expiry: Date | undefined, today: Date = new Date()): ExpiryTier | 'none' {
  if (!expiry) { return 'none'; }
  const d = daysUntil(expiry, today);
  if (d < 0) { return 'expired'; }
  if (d <= 30) { return 'critical'; }
  if (d <= 90) { return 'warning'; }
  return 'healthy';
}
