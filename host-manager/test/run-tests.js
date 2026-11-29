// Offline tests for the pure logic in Code.gs.  Run:  node host-manager/test/run-tests.js
const fs = require('fs');
const path = require('path');
const vm = require('vm');
const assert = require('assert');

const ctx = {};
vm.createContext(ctx);
vm.runInContext(fs.readFileSync(path.join(__dirname, '..', 'Code.gs'), 'utf8') +
  '\n;this.api={parseICal,classifyEvent,applyUnitEvents,parseBookingEmail,applyEmail,computeReport,parseLooseDate,findAmount,matchUnit,splitUrls,unitFromRow,PENDING_GUEST};', ctx);
const A = ctx.api;
let passed = 0;
function test(name, fn) { fn(); passed++; console.log('✓ ' + name); }

const units = [
  { unit: 'A-12-3', active: true, cleaning: 80, matchWords: ['Cozy Studio KLCC', 'Sky Suites 12-3'], feeds: {} },
  { unit: 'B-08-1', active: true, cleaning: 100, matchWords: ['Ocean View Loft'], feeds: {} }
];
const settings = { 'Default commission % - Booking.com': 15, 'Default commission % - Agoda': 15, 'Default commission % - Airbnb': 0 };
const fx = c => ({ USD: 4.5, EUR: 4.9, CNY: 0.62 }[c] || '');

const AIRBNB_ICS = [
  'BEGIN:VCALENDAR', 'BEGIN:VEVENT', 'DTEND;VALUE=DATE:20261202', 'DTSTART;VALUE=DATE:20261129', 'UID:abc1@airbnb.com',
  'DESCRIPTION:Reservation URL: https://www.airbnb.com/hosting/reservations/details/HMX2K9AB12\\nPhone Number (Last 4 Digits): 4821',
  'SUMMARY:Reserved', 'END:VEVENT',
  'BEGIN:VEVENT', 'DTEND;VALUE=DATE:20261208', 'DTSTART;VALUE=DATE:20261205', 'UID:abc2@airbnb.com',
  'SUMMARY:Airbnb (Not available)', 'END:VEVENT', 'END:VCALENDAR'].join('\r\n');
const BOOKING_ICS = [
  'BEGIN:VCALENDAR', 'BEGIN:VEVENT', 'DTSTART;VALUE=DATE:20261129', 'DTEND;VALUE=DATE:20261202', 'UID:bk1', 'SUMMARY:CLOSED - Not available', 'END:VEVENT',
  'BEGIN:VEVENT', 'DTSTART;VALUE=DATE:20261205', 'DTEND;VALUE=DATE:20261208', 'UID:bk2', 'SUMMARY:CLOSED - Not available', 'END:VEVENT',
  'END:VCALENDAR'].join('\n');

function events(platform, ics) { return A.parseICal(ics).map(e => Object.assign({ platform }, e, A.classifyEvent(platform, e))); }

test('iCal parsing + Airbnb details', () => {
  const ev = events('Airbnb', AIRBNB_ICS);
  assert.strictEqual(ev.length, 2);
  assert.strictEqual(ev[0].start, '2026-11-29');
  assert.strictEqual(ev[0].bookingNo, 'HMX2K9AB12');
  assert.strictEqual(ev[0].phone, '***4821');
  assert.strictEqual(ev[1].status, 'Blocked');
});

test('same stay in two calendars → one row; Booking.com stay hidden behind Airbnb block is kept', () => {
  const bookings = [];
  const ev = events('Airbnb', AIRBNB_ICS).concat(events('Booking.com', BOOKING_ICS));
  A.applyUnitEvents(bookings, units[0], ev, true, '2026-11-29', 'now');
  assert.strictEqual(bookings.length, 2, JSON.stringify(bookings.map(b => [b.Platform, b['Check-in']])));
  assert.strictEqual(bookings[0].Platform, 'Airbnb');
  assert.strictEqual(bookings[1].Platform, 'Booking.com');
  assert.strictEqual(bookings[1].Guest, A.PENDING_GUEST);
  // Re-sync changes nothing
  bookings.forEach(b => { b._dirty = false; });
  A.applyUnitEvents(bookings, units[0], ev, true, '2026-11-29', 'now');
  assert.strictEqual(bookings.length, 2);
  assert.ok(bookings.every(b => !b._dirty));
  // Booking.com stay disappears → flagged
  A.applyUnitEvents(bookings, units[0], events('Airbnb', AIRBNB_ICS).slice(0, 1), true, '2026-11-29', 'now');
  assert.strictEqual(bookings[1].Status, 'Cancelled?');
});

test('date parsing', () => {
  assert.strictEqual(A.parseLooseDate('Sat, Nov 29', '2026-11-20'), '2026-11-29');
  assert.strictEqual(A.parseLooseDate('Fri, Jan 2', '2026-12-20'), '2027-01-02');
  assert.strictEqual(A.parseLooseDate('29 November 2026', '2026-01-01'), '2026-11-29');
  assert.strictEqual(A.parseLooseDate('2026-12-05 14:00', '2026-01-01'), '2026-12-05');
  assert.strictEqual(A.parseLooseDate('05/12/2026', '2026-01-01'), '2026-12-05');
  assert.strictEqual(A.parseLooseDate('Mark arrives', '2026-01-01'), null);
});

test('amounts & currencies', () => {
  assert.strictEqual(JSON.stringify(A.findAmount(' RM 625.65 ')), JSON.stringify({ currency: 'MYR', amount: 625.65 }));
  assert.strictEqual(JSON.stringify(A.findAmount(': € 315')), JSON.stringify({ currency: 'EUR', amount: 315 }));
  assert.strictEqual(JSON.stringify(A.findAmount(' 1,850.00 CNY')), JSON.stringify({ currency: 'CNY', amount: 1850 }));
  assert.strictEqual(JSON.stringify(A.findAmount('US$110.00')), JSON.stringify({ currency: 'USD', amount: 110 }));
});

const AIRBNB_MAIL = {
  from: 'Airbnb <automated@airbnb.com>', date: new Date('2026-11-20T10:00:00'),
  subject: 'Reservation confirmed - Tan Wei Ming arrives Nov 29',
  body: 'New booking confirmed! Tan Wei Ming arrives Nov 29.\nCozy Studio KLCC\nCheck-in\nSat, Nov 29\n3:00 PM\nCheckout\nTue, Dec 2\n11:00 AM\nGuests\n2 adults\nConfirmation code\nHMX2K9AB12\nHost payout\n3 nights room fee RM 600.00\nYou earn RM 625.65'
};
const BOOKING_MAIL = {
  from: 'Booking.com <noreply@booking.com>', date: new Date('2026-11-21T08:00:00'),
  subject: 'Booking.com - New booking! (4120385577, Saturday, 5 December 2026)',
  body: 'Ocean View Loft\nBooker name: Emma Müller\nCheck-in: Sat 5 Dec 2026\nCheck-out: Tue 8 Dec 2026\n1 room, 2 adults\nTotal price: € 315\nCommission: € 47.25'
};
const AGODA_CANCEL = {
  from: 'Agoda YCS <no-reply@agoda.com>', date: new Date('2026-11-22T08:00:00'),
  subject: 'Booking ID 1093845521 - Cancellation', body: 'Booking ID: 1093845521\nCheck-in: 10 Dec 2026\nCheck-out: 12 Dec 2026'
};

test('Airbnb email', () => {
  const p = A.parseBookingEmail(AIRBNB_MAIL);
  assert.strictEqual(p.platform, 'Airbnb');
  assert.strictEqual(p.bookingNo, 'HMX2K9AB12');
  assert.strictEqual(p.guest, 'Tan Wei Ming');
  assert.strictEqual(p.checkIn, '2026-11-29');
  assert.strictEqual(p.checkOut, '2026-12-02');
  assert.strictEqual(p.amount, 625.65);
  assert.strictEqual(p.currency, 'MYR');
  assert.strictEqual(p.pax, 2);
});

test('Booking.com email with commission', () => {
  const p = A.parseBookingEmail(BOOKING_MAIL);
  assert.strictEqual(p.bookingNo, '4120385577');
  assert.strictEqual(p.guest, 'Emma Müller');
  assert.strictEqual(p.checkIn, '2026-12-05');
  assert.strictEqual(p.checkOut, '2026-12-08');
  assert.strictEqual(p.currency, 'EUR');
  assert.strictEqual(p.amount, 315);
  assert.strictEqual(p.commission, 47.25);
});

test('non-booking emails ignored', () => {
  assert.strictEqual(A.parseBookingEmail({ from: 'x@airbnb.com', subject: 'You have a new review', body: '' }), null);
  assert.strictEqual(A.parseBookingEmail({ from: 'x@gmail.com', subject: 'Booking confirmed', body: 'Check-in: 1 Dec 2026' }), null);
});

test('email fills the calendar row; cancellation marks it', () => {
  const bookings = [];
  A.applyUnitEvents(bookings, units[0], events('Airbnb', AIRBNB_ICS), true, '2026-11-29', 'now');
  const res = A.applyEmail(bookings, A.parseBookingEmail(AIRBNB_MAIL), units, settings, fx, 'now');
  assert.strictEqual(res, 'updated');
  const b = bookings[0];
  assert.strictEqual(b.Guest, 'Tan Wei Ming');
  assert.strictEqual(b['Amount received'], 625.65);
  assert.strictEqual(b['FX rate'], 1);
  assert.strictEqual(b['Commission MYR'], 0);
  assert.strictEqual(b.Source, 'iCal + Email');

  const r2 = A.applyEmail(bookings, A.parseBookingEmail(BOOKING_MAIL), units, settings, fx, 'now');
  assert.strictEqual(r2, 'added');
  const bk = bookings.find(x => x['Booking #'] === '4120385577');
  assert.strictEqual(bk.Unit, 'B-08-1');
  assert.strictEqual(bk['FX rate'], 4.9);
  assert.strictEqual(bk['Commission MYR'], 231.53);
  assert.strictEqual(bk['Cleaning MYR'], 100);

  bookings.push({ 'Platform': 'Agoda', 'Booking #': '1093845521', 'Unit': 'A-12-3', 'Check-in': '2026-12-10', 'Check-out': '2026-12-12', 'Status': 'Confirmed', 'Source': 'Email' });
  assert.strictEqual(A.applyEmail(bookings, A.parseBookingEmail(AGODA_CANCEL), units, settings, fx, 'now'), 'cancelled');
  assert.strictEqual(bookings[bookings.length - 1].Status, 'Cancelled');
});

test('monthly report splits stays across months', () => {
  const bookings = [
    { 'Platform': 'Booking.com', 'Unit': 'A-12-3', 'Check-in': '2026-11-29', 'Check-out': '2026-12-03', 'Currency': 'USD',
      'Amount received': 400, 'FX rate': 4.5, 'Commission MYR': 270, 'Cleaning MYR': 80, 'Status': 'Confirmed' },
    { 'Platform': 'Airbnb', 'Unit': 'B-08-1', 'Check-in': '2026-11-10', 'Check-out': '2026-11-12', 'Currency': 'MYR',
      'Amount received': 500, 'FX rate': 1, 'Commission MYR': 0, 'Cleaning MYR': 100, 'Status': 'Confirmed' },
    { 'Platform': 'Agoda', 'Unit': 'B-08-1', 'Check-in': '2026-11-20', 'Check-out': '2026-11-22', 'Currency': 'MYR',
      'Amount received': 999, 'FX rate': 1, 'Status': 'Cancelled' }
  ];
  const r = A.computeReport('2026-11', bookings, units, [{ date: '2026-11-15', unit: 'A-12-3', category: 'Repairs', description: 'Tap', amount: 50 }]);
  assert.strictEqual(r.nights, 4);                 // 2 (Booking, half) + 2 (Airbnb)
  assert.strictEqual(r.availableNights, 60);
  assert.strictEqual(r.gross, 1400);               // 1800*0.5 + 500
  assert.strictEqual(r.commission, 135);
  assert.strictEqual(r.cleaning, 140);
  assert.strictEqual(r.ownerNet, 1400 - 135 - 140 - 50);
  assert.strictEqual(r.platforms['Booking.com'].received.USD, 200);
  assert.strictEqual(r.platforms['Booking.com'].bookings, 1);
  assert.strictEqual(r.cancelled, 1);
});

test('several links in one cell', () => {
  const u = A.splitUrls('https://www.airbnb.com/calendar/ical/1.ics?s=a\nhttps://www.airbnb.com/calendar/ical/2.ics?s=b');
  assert.strictEqual(u.length, 2);
  assert.strictEqual(A.splitUrls('').length, 0);
  // two Airbnb listings of the same unit: each shows the other's stay as "Not available" → still one row per stay
  const L1 = ['BEGIN:VEVENT','DTSTART;VALUE=DATE:20261201','DTEND;VALUE=DATE:20261203','UID:l1a','SUMMARY:Reserved','END:VEVENT',
    'BEGIN:VEVENT','DTSTART;VALUE=DATE:20261205','DTEND;VALUE=DATE:20261207','UID:l1b','SUMMARY:Airbnb (Not available)','END:VEVENT'].join('\n');
  const L2 = ['BEGIN:VEVENT','DTSTART;VALUE=DATE:20261205','DTEND;VALUE=DATE:20261207','UID:l2a','SUMMARY:Reserved','END:VEVENT',
    'BEGIN:VEVENT','DTSTART;VALUE=DATE:20261201','DTEND;VALUE=DATE:20261203','UID:l2b','SUMMARY:Airbnb (Not available)','END:VEVENT'].join('\n');
  const bookings = [];
  A.applyUnitEvents(bookings, units[0], events('Airbnb', L1).concat(events('Airbnb', L2)), true, '2026-11-29', 'now');
  assert.strictEqual(bookings.length, 2);
  assert.ok(bookings.every(b => b.Status === 'Confirmed'));
});

test('per-platform listing names', () => {
  const us = [
    A.unitFromRow({ 'Unit': '07-05', 'Active': 'Yes', 'Airbnb listing name': 'Full Seaview 2BR Loft | Maritime', 'Booking.com listing name': 'Maritime Suites Seaview Loft' }),
    A.unitFromRow({ 'Unit': '07-3A', 'Active': 'Yes', 'Airbnb listing name': 'Full Seaview 2BR Loft | Maritime 2', 'Email match words': 'Maritime' })
  ];
  assert.strictEqual(us[0].feeds.Airbnb.length, 0);
  assert.strictEqual(A.matchUnit(us, 'Your stay at Full Seaview 2BR Loft • Maritime 2 is confirmed', 'Airbnb').unit, '07-3A');
  assert.strictEqual(A.matchUnit(us, 'Your stay at Full Seaview 2BR Loft | Maritime is confirmed', 'Airbnb').unit, '07-05');
  assert.strictEqual(A.matchUnit(us, 'Property: Maritime Suites Seaview Loft', 'Booking.com').unit, '07-05');
  assert.strictEqual(A.matchUnit(us, 'Maritime something', 'Agoda').unit, '07-3A');
});

console.log('\nAll ' + passed + ' tests passed.');
