type IUser = { displayName: string; upn: string };

const ACTIVE_STATUSES = ['scheduled', 'queued for immediate execution', 'running'];
export const initials = (user: Pick<IUser, 'displayName' | 'upn'>): string => (user.displayName || user.upn).split(/[\s@._-]+/).filter(Boolean).slice(0, 2).map(part => part[0]).join('').toUpperCase();
export const escapeOData = (value: string): string => value.replace(/'/g, "''");
export const escapeGraphSearch = (value: string): string => value.replace(/[\\"]/g, '\\$&');
export const isActive = (status: string): boolean => ACTIVE_STATUSES.indexOf(status.toLowerCase()) >= 0;
const twoDigits = (value: number): string => value < 10 ? `0${value}` : String(value);
export const formatDateTime = (value?: string): string => {
  if (!value) return '—';
  const date = new Date(value);
  return Number.isNaN(date.getTime()) ? value : new Intl.DateTimeFormat('en-NG', { day: '2-digit', month: 'short', year: 'numeric', hour: '2-digit', minute: '2-digit', timeZone: 'Africa/Lagos' }).format(date);
};
export const inputDateTime = (value?: string): string => {
  if (!value) return '';
  const date = new Date(value);
  if (Number.isNaN(date.getTime())) return '';
  const wat = new Date(date.getTime() + 60 * 60 * 1000);
  return `${wat.getUTCFullYear()}-${twoDigits(wat.getUTCMonth() + 1)}-${twoDigits(wat.getUTCDate())}T${twoDigits(wat.getUTCHours())}:${twoDigits(wat.getUTCMinutes())}`;
};
