// Cleans a contact list: trims, fixes capitals, puts Vietnamese phone numbers in one format,
// merges duplicates, and marks the cells a person has to check. Runs in Node.js and in the browser.
export const columns = ['Name', 'Phone', 'Email'];
export function run(text) {
  const kept = new Map();
  const lines = text.split(/\r?\n/).filter((l) => l.trim() && !/^\s*name\s*;/i.test(l));
  lines.forEach((line, i) => {
    let [name = '', phone = '', email = ''] = line.split(';').map((x) => x.trim().replace(/\s+/g, ' '));
    name = name.toLowerCase().replace(/(^|\s)\p{L}/gu, (c) => c.toUpperCase());
    phone = phone.replace(/\D/g, '').replace(/^84/, '0');
    email = email.toLowerCase();
    const key = (/^0\d{9}$/.test(phone) && phone) || email || `row ${i}`, old = kept.get(key); // a phone number with missing digits must not merge two people
    if (!old) kept.set(key, [name, phone, email]);
    else if (!old[2]) old[2] = email; // a duplicate can still fill a gap
  });
  const rows = [...kept.values()];
  const check = rows.map(([, phone, email]) => [false, !/^0\d{9}$/.test(phone), !/^\S+@\S+\.\S+$/.test(email)]);
  return { columns, rows, check, stats: [[lines.length, 'rows in'], [rows.length, 'contacts out'], [check.flat().filter(Boolean).length, 'cells to check']] };
}
