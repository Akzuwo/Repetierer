export function isSluzEmail(value) {
  return typeof value === 'string' && /^[a-z0-9][a-z0-9._%+-]{0,63}@sluz\.ch$/i.test(value)
    && !value.includes('..') && !value.includes('.@') && value === value.trim();
}

// The original API accepted a single address without restricting the domain.
export function isLegacyEmail(value) {
  return typeof value === 'string' && value.length <= 254
    && /^[^\s@,;<>:"\\]+@[^\s@,;<>:"\\]+\.[^\s@,;<>:"\\]+$/.test(value);
}
