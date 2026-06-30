/**
 * seed-reviews.js
 * Run once: node backend/seed-reviews.js
 * - Deletes all bookings where stylist_id IS NULL
 * - Seeds realistic reviews for completed bookings (stylists: Ravi=6, Anjali=7, Priya=8, Adi=10)
 * - Adds extra seeded bookings + reviews so every stylist has rich sample data
 */

const db = require('./db');

const wait = (ms) => new Promise(r => setTimeout(r, ms));

async function run() {
  await wait(1200); // wait for DB to initialise

  // ── 1. Delete unassigned bookings (delete dependents first) ───────────────
  // Get unassigned booking IDs first
  const unassigned = await new Promise((res, rej) =>
    db.all('SELECT id FROM bookings WHERE stylist_id IS NULL', [], (err, rows) => {
      if (err) rej(err); else res(rows.map(r => r.id));
    })
  );
  console.log(`Found ${unassigned.length} unassigned bookings:`, unassigned);

  if (unassigned.length > 0) {
    const placeholders = unassigned.map(() => '?').join(',');
    // Delete dependent payments
    await new Promise(res => db.run(`DELETE FROM payments WHERE booking_id IN (${placeholders})`, unassigned, () => res()));
    // Delete dependent reviews
    await new Promise(res => db.run(`DELETE FROM reviews WHERE booking_id IN (${placeholders})`, unassigned, () => res()));
    // Delete dependent notifications linked to user (notifications don't link to booking so skip)
    // Now delete the bookings
    await new Promise((res, rej) =>
      db.run(`DELETE FROM bookings WHERE id IN (${placeholders})`, unassigned, function(err) {
        if (err) { console.error('Delete error:', err.message); rej(err); return; }
        console.log(`✅ Deleted ${this.changes} unassigned bookings.`);
        res();
      })
    );
  }

  // ── 2. Seed extra completed bookings so we have reviews for each stylist ───
  // Users: 2=Aryan, 3=sanjeevani, 4=Aryan Khanna, 5=prabhjeet, 9=Aryan
  // Stylists: 6=Ravi, 7=Anjali, 8=Priya, 10=Adi
  // Services (from default seed): 1=Men's Haircut, 2=Women's Haircut, 3=Hair Coloring

  const extraBookings = [
    // [user_id, service_id, stylist_id, date, time_slot, status, payment_status]
    [2,  1, 8,  '2026-03-10', '10:00 AM', 'completed', 'paid'],
    [3,  2, 7,  '2026-03-12', '11:00 AM', 'completed', 'paid'],
    [4,  3, 6,  '2026-03-14', '02:00 PM', 'completed', 'paid'],
    [5,  1, 10, '2026-03-16', '04:00 PM', 'completed', 'paid'],
    [9,  2, 8,  '2026-03-18', '09:00 AM', 'completed', 'paid'],
    [2,  3, 7,  '2026-03-20', '03:00 PM', 'completed', 'paid'],
    [3,  1, 6,  '2026-03-22', '10:00 AM', 'completed', 'paid'],
    [4,  2, 10, '2026-03-24', '01:00 PM', 'completed', 'paid'],
    [5,  3, 8,  '2026-03-26', '11:00 AM', 'completed', 'paid'],
    [9,  1, 7,  '2026-03-28', '04:00 PM', 'completed', 'paid'],
    [2,  2, 6,  '2026-04-01', '10:00 AM', 'completed', 'paid'],
    [3,  3, 8,  '2026-04-03', '02:00 PM', 'completed', 'paid'],
    [4,  1, 7,  '2026-04-05', '11:00 AM', 'completed', 'paid'],
    [5,  2, 6,  '2026-04-07', '03:00 PM', 'completed', 'paid'],
    [9,  3, 10, '2026-04-09', '09:00 AM', 'completed', 'paid'],
  ];

  const bookingIds = [];
  for (const b of extraBookings) {
    const id = await new Promise((res, rej) =>
      db.run(
        'INSERT INTO bookings (user_id, service_id, stylist_id, date, time_slot, status, payment_status) VALUES (?,?,?,?,?,?,?)',
        b,
        function(err) { if (err) { rej(err); return; } res(this.lastID); }
      )
    );
    bookingIds.push({ id, user_id: b[0], stylist_id: b[2] });
  }
  console.log(`✅ Inserted ${bookingIds.length} extra completed bookings.`);

  // ── 3. Seed payments for the new bookings ─────────────────────────────────
  const methods = ['card', 'upi', 'wallet', 'cash'];
  for (const bk of bookingIds) {
    await new Promise((res) =>
      db.run(
        `INSERT OR IGNORE INTO payments (booking_id, user_id, amount, tax, discount, method, status)
         VALUES (?, ?, ?, ?, ?, ?, 'success')`,
        [bk.id, bk.user_id, 4519.80, 409.20, 0, methods[Math.floor(Math.random() * methods.length)]],
        () => res()
      )
    );
  }
  console.log('✅ Seeded payments for new bookings.');

  // ── 4. Seed reviews ────────────────────────────────────────────────────────
  const reviewData = [
    // Rating 5
    { rating: 5, comment: "Absolutely fantastic! Ravi gave me the best haircut I've ever had. Will definitely be coming back!" },
    { rating: 5, comment: "Anjali is a true artist. My hair color turned out exactly as I imagined. Stunning results!" },
    { rating: 5, comment: "Priya was so attentive and professional. The color treatment was flawless — I'm obsessed!" },
    { rating: 5, comment: "Adi really listened to what I wanted and delivered perfectly. No more bad hair days!" },
    { rating: 5, comment: "The salon atmosphere is amazing and the service even better. Top-notch experience throughout." },
    // Rating 4
    { rating: 4, comment: "Great experience overall! The stylist was friendly and skilled. Just slightly long wait time." },
    { rating: 4, comment: "Very happy with my highlights. Anjali took her time to make sure everything was perfect." },
    { rating: 4, comment: "Professional and clean. Ravi knows exactly what suits my face shape. Will be back." },
    { rating: 4, comment: "Really enjoyed the session. Priya gave great hair care tips too. Loved it!" },
    { rating: 4, comment: "Smooth booking process and great results. Adi did a wonderful job with the coloring." },
    // Rating 3
    { rating: 3, comment: "Decent service, nothing extraordinary. The cut was good but could've been more creative." },
    { rating: 3, comment: "Satisfactory experience. Anjali was polite but seemed a bit rushed." },
    // Rating for existing bookings 7 & 8 (Ravi, booking_id 7, 8)
    { rating: 5, comment: "I'm so impressed! Ravi understood exactly what I wanted and nailed it." },
    { rating: 4, comment: "Second visit and still great. Consistent quality, highly recommend." },
  ];

  let reviewIdx = 0;
  for (const bk of bookingIds) {
    const rv = reviewData[reviewIdx % reviewData.length];
    await new Promise((res) =>
      db.run(
        `INSERT OR IGNORE INTO reviews (booking_id, user_id, stylist_id, rating, comment)
         VALUES (?, ?, ?, ?, ?)`,
        [bk.id, bk.user_id, bk.stylist_id, rv.rating, rv.comment],
        () => res()
      )
    );
    reviewIdx++;
  }

  // Also add reviews for already-existing completed bookings 7 and 8
  const existingCompleted = [
    { booking_id: 7, user_id: 2, stylist_id: 6, rating: 5, comment: "Ravi is phenomenal. My hair has never looked better — best cut of my life!" },
    { booking_id: 8, user_id: 5, stylist_id: 6, rating: 4, comment: "Great service from Ravi. Very professional and the results were excellent." },
  ];
  for (const rv of existingCompleted) {
    await new Promise((res) =>
      db.run(
        `INSERT OR IGNORE INTO reviews (booking_id, user_id, stylist_id, rating, comment)
         VALUES (?, ?, ?, ?, ?)`,
        [rv.booking_id, rv.user_id, rv.stylist_id, rv.rating, rv.comment],
        () => res()
      )
    );
  }

  console.log('✅ Seeded reviews for all completed bookings.');

  // ── 5. Summary ────────────────────────────────────────────────────────────
  db.all(
    `SELECT u.name as stylist, ROUND(AVG(r.rating),1) as avg, COUNT(r.id) as total
     FROM users u
     LEFT JOIN reviews r ON r.stylist_id = u.id
     WHERE u.role = 'stylist'
     GROUP BY u.id`,
    [],
    (err, rows) => {
      console.log('\n📊 Stylist Review Summary:');
      rows.forEach(row => console.log(`   ${row.stylist}: ⭐ ${row.avg} avg (${row.total} reviews)`));
      console.log('\n🎉 All done! Restart the server to pick up changes.');
      process.exit(0);
    }
  );
}

run().catch(err => { console.error(err); process.exit(1); });
