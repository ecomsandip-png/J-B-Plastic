// =========================================================================
// StockFlow Pro — Cloudflare Pages Function + D1 Backend (/api)
// Zero Firebase, Zero CLI, 100% Free on Cloudflare Pages + D1
// Required Cloudflare Binding: D1 Database -> Variable Name: DB
// =========================================================================

const JSON_HEADERS = {
  "Content-Type": "application/json; charset=utf-8",
  "Cache-Control": "no-store"
};

function ok(data = {}, status = 200) {
  return new Response(JSON.stringify({ ok: true, ...data }), { status, headers: JSON_HEADERS });
}

function fail(message, status = 400, extra = {}) {
  return new Response(JSON.stringify({ ok: false, error: message, ...extra }), { status, headers: JSON_HEADERS });
}

// Crypto Helpers (Web Crypto API built into Cloudflare Workers)
async function sha256Hex(text) {
  const bytes = new TextEncoder().encode(text);
  const hash = await crypto.subtle.digest("SHA-256", bytes);
  return Array.from(new Uint8Array(hash)).map(b => b.toString(16).padStart(2, "0")).join("");
}

async function hashPassword(password, salt) {
  return await sha256Hex(`${salt}:${password}:stockflow_v1`);
}

function toBase64Url(str) {
  const bytes = new TextEncoder().encode(str);
  let bin = "";
  bytes.forEach(b => (bin += String.fromCharCode(b)));
  return btoa(bin).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");
}

function fromBase64Url(b64) {
  const norm = b64.replace(/-/g, "+").replace(/_/g, "/") + "==".slice(0, (4 - (b64.length % 4)) % 4);
  const bin = atob(norm);
  const bytes = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
  return new TextDecoder().decode(bytes);
}

async function signToken(payloadObj, secret) {
  const body = toBase64Url(JSON.stringify(payloadObj));
  const sig = await sha256Hex(`${body}.${secret}`);
  return `${body}.${sig}`;
}

async function verifyToken(token, secret) {
  if (!token || !token.includes(".")) return null;
  const [body, sig] = token.split(".");
  const expected = await sha256Hex(`${body}.${secret}`);
  if (sig !== expected) return null;
  try {
    const payload = JSON.parse(fromBase64Url(body));
    if (payload.exp && Date.now() > payload.exp) return null;
    return payload;
  } catch {
    return null;
  }
}

function nowIST() {
  const d = new Date(Date.now() + 5.5 * 60 * 60 * 1000);
  const p = n => String(n).padStart(2, "0");
  return {
    dateTime: `${p(d.getUTCDate())}-${p(d.getUTCMonth() + 1)}-${d.getUTCFullYear()} ${p(d.getUTCHours())}:${p(d.getUTCMinutes())}`,
    dateISO: `${d.getUTCFullYear()}-${p(d.getUTCMonth() + 1)}-${p(d.getUTCDate())}`,
    ts: Date.now()
  };
}

function slugId(prefix, text) {
  const clean = String(text || "").toLowerCase().replace(/[^a-z0-9]+/g, "_").replace(/^_|_$/g, "").slice(0, 64);
  return `${prefix}_${clean || "item"}_${Math.floor(Math.random() * 10000)}`;
}

// Auto-initialize all SQLite tables on first request
let SCHEMA_READY = false;
async function ensureSchema(db) {
  if (SCHEMA_READY) return;
  await db.batch([
    db.prepare(`CREATE TABLE IF NOT EXISTS settings (
      key TEXT PRIMARY KEY,
      value TEXT NOT NULL
    )`),
    db.prepare(`CREATE TABLE IF NOT EXISTS users (
      uid TEXT PRIMARY KEY,
      email TEXT UNIQUE NOT NULL,
      name TEXT NOT NULL,
      password_hash TEXT NOT NULL,
      salt TEXT NOT NULL,
      role TEXT NOT NULL DEFAULT 'Staff',
      status TEXT NOT NULL DEFAULT 'Active',
      created_at INTEGER NOT NULL
    )`),
    db.prepare(`CREATE TABLE IF NOT EXISTS skus (
      id TEXT PRIMARY KEY,
      sr_no TEXT NOT NULL,
      item_name TEXT UNIQUE NOT NULL,
      category TEXT NOT NULL DEFAULT 'General',
      opening INTEGER NOT NULL DEFAULT 0,
      total_in INTEGER NOT NULL DEFAULT 0,
      total_out INTEGER NOT NULL DEFAULT 0,
      current_stock INTEGER NOT NULL DEFAULT 0 CHECK(current_stock >= 0),
      min_alert INTEGER NOT NULL DEFAULT 20,
      rate REAL NOT NULL DEFAULT 0,
      updated_at TEXT NOT NULL,
      updated_ts INTEGER NOT NULL
    )`),
    db.prepare(`CREATE TABLE IF NOT EXISTS customers (
      id TEXT PRIMARY KEY,
      name TEXT UNIQUE NOT NULL,
      mobile TEXT DEFAULT '',
      city TEXT DEFAULT '',
      created_by TEXT DEFAULT '',
      updated_at TEXT NOT NULL
    )`),
    db.prepare(`CREATE TABLE IF NOT EXISTS sales (
      id TEXT PRIMARY KEY,
      date_time TEXT NOT NULL,
      date_iso TEXT NOT NULL,
      timestamp INTEGER NOT NULL,
      customer_name TEXT NOT NULL,
      mobile TEXT DEFAULT '',
      city TEXT DEFAULT '',
      sr_no TEXT DEFAULT '',
      item_name TEXT NOT NULL,
      qty INTEGER NOT NULL,
      rate REAL NOT NULL DEFAULT 0,
      total REAL NOT NULL DEFAULT 0,
      remark TEXT DEFAULT '-',
      entry_by TEXT NOT NULL
    )`),
    db.prepare(`CREATE TABLE IF NOT EXISTS stock_logs (
      id TEXT PRIMARY KEY,
      date_time TEXT NOT NULL,
      date_iso TEXT NOT NULL,
      timestamp INTEGER NOT NULL,
      sr_no TEXT DEFAULT '',
      item_name TEXT NOT NULL,
      type TEXT NOT NULL,
      qty INTEGER NOT NULL,
      balance_after INTEGER NOT NULL,
      remark TEXT DEFAULT '-',
      entry_by TEXT NOT NULL
    )`)
  ]);
  SCHEMA_READY = true;
}

async function getSetting(db, key, fallback = null) {
  const row = await db.prepare("SELECT value FROM settings WHERE key = ?").bind(key).first();
  return row ? row.value : fallback;
}

async function getSecret(db) {
  let sec = await getSetting(db, "auth_secret");
  if (!sec) {
    sec = crypto.randomUUID() + "-" + crypto.randomUUID();
    await db.prepare("INSERT OR IGNORE INTO settings (key, value) VALUES (?, ?)").bind("auth_secret", sec).run();
    sec = await getSetting(db, "auth_secret");
  }
  return sec;
}

async function getAuthUser(request, db) {
  const auth = request.headers.get("Authorization") || "";
  if (!auth.startsWith("Bearer ")) return null;
  const token = auth.slice(7).trim();
  const secret = await getSecret(db);
  const payload = await verifyToken(token, secret);
  if (!payload || !payload.uid) return null;
  const user = await db.prepare("SELECT uid, email, name, role, status FROM users WHERE uid = ?").bind(payload.uid).first();
  if (!user || user.status === "Inactive") return null;
  return user;
}

export async function onRequest(context) {
  const { request, env } = context;

  if (request.method === "OPTIONS") {
    return new Response(null, { status: 204, headers: JSON_HEADERS });
  }

  const db = env.DB;
  if (!db) {
    return fail(
      "Cloudflare D1 database binding 'DB' set nahi hai. Cloudflare Pages -> Settings -> Bindings me D1 variable name 'DB' add karke Retry deployment karein.",
      503,
      { code: "NO_DB_BINDING" }
    );
  }

  try {
    await ensureSchema(db);
  } catch (err) {
    return fail("Database init error: " + err.message, 500);
  }

  const url = new URL(request.url);
  const action = url.searchParams.get("action") || "";

  // Health / Public status endpoint
  if (request.method === "GET" && action === "health") {
    const signupLocked = (await getSetting(db, "signup_locked", "0")) === "1";
    const userCountRow = await db.prepare("SELECT COUNT(*) AS cnt FROM users").first();
    return ok({
      connected: true,
      signupLocked,
      hasAdmin: Number(userCountRow?.cnt || 0) > 0
    });
  }

  let body = {};
  if (request.method === "POST") {
    try {
      body = await request.json();
    } catch {
      return fail("Invalid JSON request body.");
    }
  }

  const act = action || body.action || "";

  // ==================== PUBLIC AUTH ROUTES ====================
  if (act === "signup") {
    const email = String(body.email || "").trim().toLowerCase();
    const password = String(body.password || "");
    const name = String(body.name || "").trim() || email.split("@")[0];

    if (!email || !email.includes("@")) return fail("Sahi Email ID dalein.");
    if (password.length < 6) return fail("Password kam se kam 6 characters ka hona chahiye.");

    const locked = (await getSetting(db, "signup_locked", "0")) === "1";
    const countRow = await db.prepare("SELECT COUNT(*) AS cnt FROM users").first();
    const isFirstUser = Number(countRow?.cnt || 0) === 0;

    if (locked && !isFirstUser) {
      return fail("Admin ne naya Sign-Up lock kar rakha hai.", 403);
    }

    const exists = await db.prepare("SELECT uid FROM users WHERE email = ?").bind(email).first();
    if (exists) return fail("Ye Email ID pehle se registered hai.");

    const uid = "u_" + crypto.randomUUID().replace(/-/g, "").slice(0, 16);
    const salt = crypto.randomUUID();
    const pwHash = await hashPassword(password, salt);
    const role = isFirstUser ? "Admin" : "Staff";

    await db.prepare(
      "INSERT INTO users (uid, email, name, password_hash, salt, role, status, created_at) VALUES (?, ?, ?, ?, ?, ?, 'Active', ?)"
    ).bind(uid, email, name, pwHash, salt, role, Date.now()).run();

    const secret = await getSecret(db);
    const token = await signToken({ uid, exp: Date.now() + 1000 * 60 * 60 * 24 * 14 }, secret);
    return ok({ token, user: { uid, email, name, role, status: "Active" } });
  }

  if (act === "login") {
    const email = String(body.email || "").trim().toLowerCase();
    const password = String(body.password || "");
    const u = await db.prepare("SELECT * FROM users WHERE email = ?").bind(email).first();
    if (!u) return fail("Galat Email ID ya Password!", 401);
    if (u.status === "Inactive") return fail("Aapka account Inactive hai. Admin se sampark karein.", 403);

    const pwHash = await hashPassword(password, u.salt);
    if (pwHash !== u.password_hash) return fail("Galat Email ID ya Password!", 401);

    const secret = await getSecret(db);
    const token = await signToken({ uid: u.uid, exp: Date.now() + 1000 * 60 * 60 * 24 * 14 }, secret);
    return ok({
      token,
      user: { uid: u.uid, email: u.email, name: u.name, role: u.role, status: u.status }
    });
  }

  // ==================== PROTECTED ROUTES ====================
  const user = await getAuthUser(request, db);
  if (!user) return fail("Session expire ho gaya. Dubara login karein.", 401, { code: "UNAUTHORIZED" });

  const isAdmin = user.role === "Admin";
  const canWrite = user.role === "Admin" || user.role === "Staff";
  const entryBy = `${user.name} (${user.email})`;

  // 1. FETCH ALL DATA
  if (act === "sync") {
    const [skusRes, custRes, salesRes, logsRes, signupLocked] = await Promise.all([
      db.prepare("SELECT * FROM skus").all(),
      db.prepare("SELECT * FROM customers ORDER BY name ASC").all(),
      db.prepare("SELECT * FROM sales ORDER BY timestamp DESC LIMIT 1000").all(),
      db.prepare("SELECT * FROM stock_logs ORDER BY timestamp DESC LIMIT 500").all(),
      getSetting(db, "signup_locked", "0")
    ]);

    let users = [];
    if (isAdmin) {
      const uRes = await db.prepare("SELECT uid, email, name, role, status, created_at FROM users ORDER BY created_at ASC").all();
      users = uRes.results || [];
    }

    return ok({
      user,
      settings: { signupLocked: signupLocked === "1" },
      skus: (skusRes.results || []).map(r => ({
        id: r.id, srNo: r.sr_no, itemName: r.item_name, category: r.category,
        opening: r.opening, totalIn: r.total_in, totalOut: r.total_out,
        current: r.current_stock, minAlert: r.min_alert, rate: r.rate,
        updatedAt: r.updated_at, updatedTs: r.updated_ts
      })),
      customers: (custRes.results || []).map(r => ({
        id: r.id, name: r.name, mobile: r.mobile, city: r.city, updatedAt: r.updated_at
      })),
      sales: (salesRes.results || []).map(r => ({
        id: r.id, dateTime: r.date_time, dateISO: r.date_iso, timestamp: r.timestamp,
        customerName: r.customer_name, mobile: r.mobile, city: r.city,
        srNo: r.sr_no, itemName: r.item_name, qty: r.qty, rate: r.rate,
        total: r.total, remark: r.remark, entryBy: r.entry_by
      })),
      logs: (logsRes.results || []).map(r => ({
        id: r.id, dateTime: r.date_time, dateISO: r.date_iso, timestamp: r.timestamp,
        srNo: r.sr_no, itemName: r.item_name, type: r.type, qty: r.qty,
        balanceAfter: r.balance_after, remark: r.remark, entryBy: r.entry_by
      })),
      users
    });
  }

  // 2. ADD SINGLE OR BULK SKUS
  if (act === "add_skus") {
    if (!canWrite) return fail("Viewer role ko edit permission nahi hai.", 403);
    const items = Array.isArray(body.items) ? body.items : [];
    if (!items.length) return fail("Koi SKU data nahi mila.");

    const existingRows = await db.prepare("SELECT item_name FROM skus").all();
    const existingSet = new Set((existingRows.results || []).map(r => String(r.item_name).trim().toLowerCase()));
    let nextSr = existingSet.size + 1;

    const { dateTime, dateISO, ts } = nowIST();
    const stmts = [];
    let added = 0, skipped = 0;

    for (const raw of items) {
      const name = String(raw.itemName || "").trim();
      if (!name) continue;
      if (existingSet.has(name.toLowerCase())) { skipped++; continue; }
      existingSet.add(name.toLowerCase());

      const id = slugId("sku", name);
      const srNo = String(raw.srNo || nextSr++).trim();
      const cat = String(raw.category || "General").trim();
      const opening = Math.max(0, Math.round(Number(raw.opening) || 0));
      const minAlert = Math.max(0, Math.round(Number(raw.minAlert) || 20));
      const rate = Math.max(0, Number(raw.rate) || 0);

      stmts.push(
        db.prepare(
          `INSERT INTO skus (id, sr_no, item_name, category, opening, total_in, total_out, current_stock, min_alert, rate, updated_at, updated_ts)
           VALUES (?, ?, ?, ?, ?, 0, 0, ?, ?, ?, ?, ?)`
        ).bind(id, srNo, name, cat, opening, opening, minAlert, rate, dateTime, ts)
      );
      if (opening > 0) {
        stmts.push(
          db.prepare(
            `INSERT INTO stock_logs (id, date_time, date_iso, timestamp, sr_no, item_name, type, qty, balance_after, remark, entry_by)
             VALUES (?, ?, ?, ?, ?, ?, 'OPENING', ?, ?, 'Initial Opening Stock', ?)`
          ).bind("log_" + crypto.randomUUID().slice(0, 12), dateTime, dateISO, ts, srNo, name, opening, opening, entryBy)
        );
      }
      added++;
    }

    if (added === 0) return fail(`Koi naya SKU add nahi hua (${skipped} duplicate skip).`);

    // Execute in chunks of 50 statements
    for (let i = 0; i < stmts.length; i += 50) {
      await db.batch(stmts.slice(i, i + 50));
    }

    return ok({ added, skipped, message: `${added} naye SKUs add ho gaye! (${skipped} duplicate skip)` });
  }

  // 3. ATOMIC PLUS / MINUS STOCK
  if (act === "adjust_stock") {
    if (!canWrite) return fail("Viewer role ko stock update permission nahi hai.", 403);
    const skuId = String(body.skuId || "").trim();
    const type = body.type === "MINUS" ? "MINUS" : "PLUS";
    const qty = Math.round(Number(body.qty));
    const remark = String(body.remark || "-").trim() || "-";

    if (!skuId || !qty || qty <= 0) return fail("Valid SKU aur Quantity (> 0) dalein.");

    const sku = await db.prepare("SELECT * FROM skus WHERE id = ?").bind(skuId).first();
    if (!sku) return fail("SKU database me nahi mila.");

    const { dateTime, dateISO, ts } = nowIST();

    if (type === "PLUS") {
      await db.prepare(
        "UPDATE skus SET total_in = total_in + ?, current_stock = current_stock + ?, updated_at = ?, updated_ts = ? WHERE id = ?"
      ).bind(qty, qty, dateTime, ts, skuId).run();
    } else {
      const res = await db.prepare(
        "UPDATE skus SET total_out = total_out + ?, current_stock = current_stock - ?, updated_at = ?, updated_ts = ? WHERE id = ? AND current_stock >= ?"
      ).bind(qty, qty, dateTime, ts, skuId, qty).run();
      if (!res.meta || res.meta.changes === 0) {
        return fail(`Insufficient Stock! Available: ${sku.current_stock} pcs`);
      }
    }

    const updated = await db.prepare("SELECT current_stock FROM skus WHERE id = ?").bind(skuId).first();
    const newBal = updated ? updated.current_stock : 0;

    await db.prepare(
      `INSERT INTO stock_logs (id, date_time, date_iso, timestamp, sr_no, item_name, type, qty, balance_after, remark, entry_by)
       VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`
    ).bind("log_" + crypto.randomUUID().slice(0, 12), dateTime, dateISO, ts, sku.sr_no, sku.item_name, type, qty, newBal, remark, entryBy).run();

    return ok({ balance: newBal, message: `Stock updated! Naya Balance: ${newBal} pcs` });
  }

  // 4. CUSTOMER SALE (MULTI-ITEM ATOMIC TRANSACTION)
  if (act === "customer_sale") {
    if (!canWrite) return fail("Viewer role ko sale entry permission nahi hai.", 403);
    const customerName = String(body.customerName || "").trim();
    const mobile = String(body.mobile || "").trim();
    const city = String(body.city || "").trim();
    const remark = String(body.remark || "-").trim() || "-";
    const items = Array.isArray(body.items) ? body.items : [];

    if (!customerName) return fail("Customer ka naam zaroori hai.");
    if (!items.length) return fail("Kam se kam 1 SKU bill me add karein.");

    // Aggregate quantities by SKU and verify live stock
    const qtyBySku = {};
    for (const item of items) {
      const q = Math.round(Number(item.qty));
      if (!item.skuId || !q || q <= 0) return fail("Invalid item quantity.");
      qtyBySku[item.skuId] = (qtyBySku[item.skuId] || 0) + q;
    }

    const skuMap = {};
    for (const skuId of Object.keys(qtyBySku)) {
      const row = await db.prepare("SELECT * FROM skus WHERE id = ?").bind(skuId).first();
      if (!row) return fail("Selected SKU database me nahi mila.");
      if (row.current_stock < qtyBySku[skuId]) {
        return fail(`Stock kam hai: ${row.item_name} (Available: ${row.current_stock} pcs)`);
      }
      skuMap[skuId] = row;
    }

    const { dateTime, dateISO, ts } = nowIST();
    const stmts = [];

    // Upsert customer
    const custId = "cust_" + customerName.toLowerCase().replace(/[^a-z0-9]+/g, "_").slice(0, 50);
    stmts.push(
      db.prepare(
        `INSERT INTO customers (id, name, mobile, city, created_by, updated_at)
         VALUES (?, ?, ?, ?, ?, ?)
         ON CONFLICT(name) DO UPDATE SET mobile = excluded.mobile, city = excluded.city, updated_at = excluded.updated_at`
      ).bind(custId, customerName, mobile, city, entryBy, dateTime)
    );

    // Deduct stock (CHECK constraint on current_stock >= 0 ensures full rollback on race condition)
    const afterBal = {};
    for (const skuId of Object.keys(qtyBySku)) {
      const need = qtyBySku[skuId];
      afterBal[skuId] = skuMap[skuId].current_stock - need;
      stmts.push(
        db.prepare(
          "UPDATE skus SET total_out = total_out + ?, current_stock = current_stock - ?, updated_at = ?, updated_ts = ? WHERE id = ?"
        ).bind(need, need, dateTime, ts, skuId)
      );
    }

    // Insert sales + audit logs
    items.forEach((item, idx) => {
      const row = skuMap[item.skuId];
      const q = Math.round(Number(item.qty));
      const r = Math.max(0, Number(item.rate) || 0);
      const amt = q * r;
      stmts.push(
        db.prepare(
          `INSERT INTO sales (id, date_time, date_iso, timestamp, customer_name, mobile, city, sr_no, item_name, qty, rate, total, remark, entry_by)
           VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`
        ).bind("sale_" + crypto.randomUUID().slice(0, 12), dateTime, dateISO, ts + idx, customerName, mobile, city, row.sr_no, row.item_name, q, r, amt, remark, entryBy)
      );
      stmts.push(
        db.prepare(
          `INSERT INTO stock_logs (id, date_time, date_iso, timestamp, sr_no, item_name, type, qty, balance_after, remark, entry_by)
           VALUES (?, ?, ?, ?, ?, ?, 'SALE (-)', ?, ?, ?, ?)`
        ).bind("log_" + crypto.randomUUID().slice(0, 12), dateTime, dateISO, ts + idx, row.sr_no, row.item_name, q, afterBal[item.skuId], `Customer: ${customerName} | ${remark}`, entryBy)
      );
    });

    try {
      await db.batch(stmts);
    } catch (err) {
      return fail("Stock transaction fail hui (shayad stock kisi aur staff ne minus kar diya): " + err.message);
    }

    return ok({ message: "Customer Sale save ho gayi aur stock minus ho gaya!" });
  }

  // 5. ADMIN: UPDATE USER ROLE / STATUS
  if (act === "update_user") {
    if (!isAdmin) return fail("Sirf Admin user permissions badal sakta hai.", 403);
    const targetUid = String(body.uid || "");
    if (targetUid === user.uid) return fail("Apna khud ka role/status change nahi kar sakte.");
    const role = ["Admin", "Staff", "Viewer"].includes(body.role) ? body.role : null;
    const status = ["Active", "Inactive"].includes(body.status) ? body.status : null;

    if (role) await db.prepare("UPDATE users SET role = ? WHERE uid = ?").bind(role, targetUid).run();
    if (status) await db.prepare("UPDATE users SET status = ? WHERE uid = ?").bind(status, targetUid).run();
    return ok({ message: "User permission update ho gayi!" });
  }

  // 6. ADMIN: LOCK / UNLOCK PUBLIC SIGN-UP
  if (act === "set_signup_lock") {
    if (!isAdmin) return fail("Sirf Admin security setting badal sakta hai.", 403);
    const locked = body.locked ? "1" : "0";
    await db.prepare("INSERT OR REPLACE INTO settings (key, value) VALUES ('signup_locked', ?)").bind(locked).run();
    return ok({ signupLocked: locked === "1" });
  }

  // 7. ADMIN: RESTORE JSON BACKUP
  if (act === "restore_backup") {
    if (!isAdmin) return fail("Sirf Admin backup restore kar sakta hai.", 403);
    const d = body.data || {};
    const stmts = [];
    const { dateTime, dateISO, ts } = nowIST();

    for (const s of (d.skus || [])) {
      if (!s.itemName) continue;
      stmts.push(
        db.prepare(
          `INSERT INTO skus (id, sr_no, item_name, category, opening, total_in, total_out, current_stock, min_alert, rate, updated_at, updated_ts)
           VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
           ON CONFLICT(item_name) DO UPDATE SET
             sr_no = excluded.sr_no, category = excluded.category, opening = excluded.opening,
             total_in = excluded.total_in, total_out = excluded.total_out, current_stock = excluded.current_stock,
             min_alert = excluded.min_alert, rate = excluded.rate, updated_at = excluded.updated_at`
        ).bind(
          s.id || slugId("sku", s.itemName), String(s.srNo || "1"), String(s.itemName),
          String(s.category || "General"), Number(s.opening || 0), Number(s.totalIn || 0),
          Number(s.totalOut || 0), Math.max(0, Number(s.current || 0)), Number(s.minAlert || 20),
          Number(s.rate || 0), s.updatedAt || dateTime, Number(s.updatedTs || ts)
        )
      );
    }

    for (const c of (d.customers || [])) {
      if (!c.name) continue;
      stmts.push(
        db.prepare(
          `INSERT OR REPLACE INTO customers (id, name, mobile, city, created_by, updated_at) VALUES (?, ?, ?, ?, ?, ?)`
        ).bind(c.id || slugId("cust", c.name), String(c.name), String(c.mobile || ""), String(c.city || ""), entryBy, c.updatedAt || dateTime)
      );
    }

    for (const s of (d.sales || [])) {
      if (!s.customerName || !s.itemName) continue;
      stmts.push(
        db.prepare(
          `INSERT OR IGNORE INTO sales (id, date_time, date_iso, timestamp, customer_name, mobile, city, sr_no, item_name, qty, rate, total, remark, entry_by)
           VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`
        ).bind(
          s.id || "sale_" + crypto.randomUUID().slice(0, 12), s.dateTime || dateTime, s.dateISO || dateISO,
          Number(s.timestamp || ts), String(s.customerName), String(s.mobile || ""), String(s.city || ""),
          String(s.srNo || ""), String(s.itemName), Number(s.qty || 0), Number(s.rate || 0),
          Number(s.total || 0), String(s.remark || "-"), String(s.entryBy || entryBy)
        )
      );
    }

    for (const l of (d.logs || [])) {
      if (!l.itemName) continue;
      stmts.push(
        db.prepare(
          `INSERT OR IGNORE INTO stock_logs (id, date_time, date_iso, timestamp, sr_no, item_name, type, qty, balance_after, remark, entry_by)
           VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`
        ).bind(
          l.id || "log_" + crypto.randomUUID().slice(0, 12), l.dateTime || dateTime, l.dateISO || dateISO,
          Number(l.timestamp || ts), String(l.srNo || ""), String(l.itemName), String(l.type || "LOG"),
          Number(l.qty || 0), Number(l.balanceAfter || 0), String(l.remark || "-"), String(l.entryBy || entryBy)
        )
      );
    }

    for (let i = 0; i < stmts.length; i += 50) {
      await db.batch(stmts.slice(i, i + 50));
    }

    return ok({ message: "Backup successfully Cloudflare D1 me restore ho gaya!" });
  }

  return fail("Unknown API action: " + act, 404);
}
