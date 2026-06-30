const sqlite3 = require('sqlite3').verbose();
const path = require('path');
const bcrypt = require('bcrypt');

const dbPath = path.resolve(__dirname, 'database.sqlite');
const db = new sqlite3.Database(dbPath, (err) => {
  if (err) {
    console.error('Error opening database', err.message);
  } else {
    console.log('Connected to the SQLite database.');
    db.run('PRAGMA foreign_keys = ON');

    db.serialize(() => {
      // ── Users ──────────────────────────────────────────────────────────────
      db.run(`CREATE TABLE IF NOT EXISTS users (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        name TEXT NOT NULL,
        email TEXT UNIQUE NOT NULL,
        phone TEXT UNIQUE NOT NULL,
        password_hash TEXT NOT NULL,
        role TEXT CHECK(role IN ('user', 'stylist', 'admin')) DEFAULT 'user',
        created_at DATETIME DEFAULT CURRENT_TIMESTAMP
      )`, () => {
        const adminEmail = 'admin@salon.com';
        db.get('SELECT id FROM users WHERE email = ?', [adminEmail], (err, row) => {
          if (!row) {
            bcrypt.hash('Admin@123', 10, (err, hash) => {
              if (!err) {
                db.run('INSERT INTO users (name, email, phone, password_hash, role) VALUES (?, ?, ?, ?, ?)',
                  ['Admin User', adminEmail, '1234567890', hash, 'admin']);
                console.log('Admin user seeded.');
              }
            });
          }
        });

        // Seed stylist accounts
        const stylists = [
          { name: 'Priya Sharma', email: 'priya@salon.com', phone: '9876543210', speciality: 'Hair Coloring & Cuts' },
          { name: 'Ravi Kumar', email: 'ravi@salon.com', phone: '9876543211', speciality: 'Beard & Grooming' },
          { name: 'Anjali Singh', email: 'anjali@salon.com', phone: '9876543212', speciality: 'Nails & Skincare' },
        ];
        stylists.forEach(s => {
          db.get('SELECT id FROM users WHERE email = ?', [s.email], (err, row) => {
            if (!row) {
              bcrypt.hash('Stylist@123', 10, (err, hash) => {
                if (!err) {
                  db.run('INSERT INTO users (name, email, phone, password_hash, role) VALUES (?, ?, ?, ?, ?)',
                    [s.name, s.email, s.phone, hash, 'stylist']);
                }
              });
            }
          });
        });
      });

      // ── Services ───────────────────────────────────────────────────────────
      db.run(`CREATE TABLE IF NOT EXISTS services (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        category TEXT NOT NULL,
        name TEXT NOT NULL,
        price REAL NOT NULL,
        duration INTEGER NOT NULL,
        description TEXT
      )`, () => {
        db.get('SELECT COUNT(*) as count FROM services', (err, row) => {
          if (row && row.count === 0) {
            const defaultServices = [
              ["Hair", "Men's Haircut", 2325.00, 30, "Classic men's haircut with wash"],
              ["Hair", "Women's Haircut", 4185.00, 45, "Includes wash and blow-dry"],
              ["Hair", "Hair Coloring", 7440.00, 120, "Full head hair color"],
              ["Nails", "Manicure", 1860.00, 30, "Classic manicure with polish"],
              ["Nails", "Pedicure", 3255.00, 45, "Spa pedicure with massage"],
              ["Skin", "Facial", 5580.00, 60, "Deep cleansing wellness facial"],
            ];
            const stmt = db.prepare('INSERT INTO services (category, name, price, duration, description) VALUES (?, ?, ?, ?, ?)');
            defaultServices.forEach(srv => stmt.run(srv));
            stmt.finalize();
            console.log('Default services seeded.');
          }
        });
      });

      // ── Bookings ───────────────────────────────────────────────────────────
      db.run(`CREATE TABLE IF NOT EXISTS bookings (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        user_id INTEGER NOT NULL,
        service_id INTEGER NOT NULL,
        stylist_id INTEGER,
        date TEXT NOT NULL,
        time_slot TEXT NOT NULL,
        status TEXT CHECK(status IN ('pending','confirmed','completed','cancelled')) DEFAULT 'pending',
        payment_status TEXT CHECK(payment_status IN ('unpaid','paid')) DEFAULT 'unpaid',
        created_at DATETIME DEFAULT CURRENT_TIMESTAMP,
        FOREIGN KEY (user_id) REFERENCES users (id),
        FOREIGN KEY (service_id) REFERENCES services (id),
        FOREIGN KEY (stylist_id) REFERENCES users (id)
      )`);

      // (Migration: add columns if old DB exists without them)
      db.run(`ALTER TABLE bookings ADD COLUMN stylist_id INTEGER REFERENCES users(id)`, () => { });
      db.run(`ALTER TABLE bookings ADD COLUMN payment_status TEXT CHECK(payment_status IN ('unpaid','paid')) DEFAULT 'unpaid'`, () => { });

      // ── Payments ───────────────────────────────────────────────────────────
      db.run(`CREATE TABLE IF NOT EXISTS payments (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        booking_id INTEGER NOT NULL UNIQUE,
        user_id INTEGER NOT NULL,
        amount REAL NOT NULL,
        tax REAL NOT NULL DEFAULT 0,
        discount REAL NOT NULL DEFAULT 0,
        method TEXT CHECK(method IN ('card','upi','wallet','cash')) NOT NULL,
        status TEXT CHECK(status IN ('pending','success','failed')) DEFAULT 'success',
        transaction_ref TEXT,
        created_at DATETIME DEFAULT CURRENT_TIMESTAMP,
        FOREIGN KEY (booking_id) REFERENCES bookings (id),
        FOREIGN KEY (user_id) REFERENCES users (id)
      )`);

      // ── Reviews ────────────────────────────────────────────────────────────
      db.run(`CREATE TABLE IF NOT EXISTS reviews (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        booking_id INTEGER NOT NULL UNIQUE,
        user_id INTEGER NOT NULL,
        stylist_id INTEGER,
        rating INTEGER CHECK(rating BETWEEN 1 AND 5) NOT NULL,
        comment TEXT,
        created_at DATETIME DEFAULT CURRENT_TIMESTAMP,
        FOREIGN KEY (booking_id) REFERENCES bookings (id),
        FOREIGN KEY (user_id) REFERENCES users (id)
      )`);

      // ── Notifications ──────────────────────────────────────────────────────
      db.run(`CREATE TABLE IF NOT EXISTS notifications (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        user_id INTEGER NOT NULL,
        title TEXT NOT NULL,
        message TEXT NOT NULL,
        type TEXT CHECK(type IN ('booking','reminder','review','system')) DEFAULT 'system',
        is_read INTEGER DEFAULT 0,
        created_at DATETIME DEFAULT CURRENT_TIMESTAMP,
        FOREIGN KEY (user_id) REFERENCES users (id)
      )`);

      // ── Inventory ──────────────────────────────────────────────────────────
      db.run(`CREATE TABLE IF NOT EXISTS inventory (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        name TEXT NOT NULL,
        category TEXT NOT NULL,
        quantity INTEGER NOT NULL DEFAULT 0,
        unit TEXT NOT NULL DEFAULT 'units',
        low_stock_threshold INTEGER NOT NULL DEFAULT 5,
        vendor TEXT,
        vendor_contact TEXT,
        unit_cost REAL DEFAULT 0,
        updated_at DATETIME DEFAULT CURRENT_TIMESTAMP
      )`, () => {
        db.get('SELECT COUNT(*) as count FROM inventory', (err, row) => {
          if (row && row.count === 0) {
            const items = [
              ['Argan Oil Shampoo', 'Haircare', 12, 'bottles', 5, 'L\'Oreal Supplies', 'vendor@loreal.com', 790.50],
              ['Colour Protect Serum', 'Haircare', 3, 'bottles', 5, 'Wella Pro', 'orders@wella.com', 1302.00],
              ['Pink Nail Polish Set', 'Nails', 20, 'units', 10, 'OPI Distributors', 'opi@dist.com', 465.00],
              ['UV Gel Top Coat', 'Nails', 4, 'units', 5, 'OPI Distributors', 'opi@dist.com', 837.00],
              ['Facial Mud Mask', 'Skincare', 8, 'units', 5, 'Dermi Co.', 'supplies@dermi.com', 1162.50],
              ['Aloe Vera Moisturiser', 'Skincare', 2, 'tubes', 5, 'Dermi Co.', 'supplies@dermi.com', 558.00],
              ['Salon Towels', 'Supplies', 50, 'units', 15, 'CleanTex', 'orders@cleantex.com', 186.00],
              ['Disinfectant Spray', 'Supplies', 6, 'bottles', 5, 'SafeClean', 'info@safeclean.com', 418.50],
            ];
            const stmt = db.prepare('INSERT INTO inventory (name, category, quantity, unit, low_stock_threshold, vendor, vendor_contact, unit_cost) VALUES (?,?,?,?,?,?,?,?)');
            items.forEach(i => stmt.run(i));
            stmt.finalize();
            console.log('Inventory seeded.');
          }
        });
      });

      // ── Stylist Roster ─────────────────────────────────────────────────────
      db.run(`CREATE TABLE IF NOT EXISTS stylist_roster (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        stylist_id INTEGER NOT NULL,
        date TEXT NOT NULL,
        status TEXT CHECK(status IN ('available','off','half-day')) DEFAULT 'available',
        shift TEXT CHECK(shift IN ('morning','afternoon','full')) DEFAULT 'full',
        UNIQUE(stylist_id, date),
        FOREIGN KEY (stylist_id) REFERENCES users (id)
      )`);
    });
  }
});

module.exports = db;
