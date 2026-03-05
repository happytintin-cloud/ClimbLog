import express from "express";
import { createServer as createViteServer } from "vite";
import Database from "better-sqlite3";
import path from "path";
import { fileURLToPath } from "url";

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const db = new Database("climbing.db");

// Initialize database
db.exec(`
  CREATE TABLE IF NOT EXISTS sessions (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    date TEXT NOT NULL,
    gym TEXT NOT NULL,
    notes TEXT,
    bouldering_v0_v1 REAL DEFAULT 0,
    bouldering_v2 REAL DEFAULT 0,
    bouldering_v3 REAL DEFAULT 0,
    bouldering_v4 REAL DEFAULT 0,
    lead_5_9 REAL DEFAULT 0,
    lead_5_10a REAL DEFAULT 0,
    lead_5_10b REAL DEFAULT 0,
    lead_5_10c REAL DEFAULT 0,
    lead_5_10d REAL DEFAULT 0,
    lead_5_11a REAL DEFAULT 0,
    lead_5_11b REAL DEFAULT 0,
    lead_5_11c REAL DEFAULT 0,
    lead_5_11d REAL DEFAULT 0,
    created_at DATETIME DEFAULT CURRENT_TIMESTAMP
  )
`);

async function startServer() {
  const app = express();
  const PORT = 3000;

  app.use(express.json());

  // API Routes
  app.get("/api/sessions", (req, res) => {
    try {
      const sessions = db.prepare("SELECT * FROM sessions ORDER BY date DESC").all();
      res.json(sessions);
    } catch (error) {
      res.status(500).json({ error: "Failed to fetch sessions" });
    }
  });

  app.post("/api/sessions", (req, res) => {
    try {
      const {
        date, gym, notes,
        bouldering_v0_v1, bouldering_v2, bouldering_v3, bouldering_v4,
        lead_5_9, lead_5_10a, lead_5_10b, lead_5_10c, lead_5_10d,
        lead_5_11a, lead_5_11b, lead_5_11c, lead_5_11d
      } = req.body;

      const stmt = db.prepare(`
        INSERT INTO sessions (
          date, gym, notes,
          bouldering_v0_v1, bouldering_v2, bouldering_v3, bouldering_v4,
          lead_5_9, lead_5_10a, lead_5_10b, lead_5_10c, lead_5_10d,
          lead_5_11a, lead_5_11b, lead_5_11c, lead_5_11d
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
      `);

      const result = stmt.run(
        date, gym, notes,
        bouldering_v0_v1 || 0, bouldering_v2 || 0, bouldering_v3 || 0, bouldering_v4 || 0,
        lead_5_9 || 0, lead_5_10a || 0, lead_5_10b || 0, lead_5_10c || 0, lead_5_10d || 0,
        lead_5_11a || 0, lead_5_11b || 0, lead_5_11c || 0, lead_5_11d || 0
      );

      res.status(201).json({ id: result.lastInsertRowid });
    } catch (error) {
      console.error(error);
      res.status(500).json({ error: "Failed to create session" });
    }
  });

  app.put("/api/sessions/:id", (req, res) => {
    try {
      const { id } = req.params;
      const {
        date, gym, notes,
        bouldering_v0_v1, bouldering_v2, bouldering_v3, bouldering_v4,
        lead_5_9, lead_5_10a, lead_5_10b, lead_5_10c, lead_5_10d,
        lead_5_11a, lead_5_11b, lead_5_11c, lead_5_11d
      } = req.body;

      const stmt = db.prepare(`
        UPDATE sessions SET
          date = ?, gym = ?, notes = ?,
          bouldering_v0_v1 = ?, bouldering_v2 = ?, bouldering_v3 = ?, bouldering_v4 = ?,
          lead_5_9 = ?, lead_5_10a = ?, lead_5_10b = ?, lead_5_10c = ?, lead_5_10d = ?,
          lead_5_11a = ?, lead_5_11b = ?, lead_5_11c = ?, lead_5_11d = ?
        WHERE id = ?
      `);

      stmt.run(
        date, gym, notes,
        bouldering_v0_v1 || 0, bouldering_v2 || 0, bouldering_v3 || 0, bouldering_v4 || 0,
        lead_5_9 || 0, lead_5_10a || 0, lead_5_10b || 0, lead_5_10c || 0, lead_5_10d || 0,
        lead_5_11a || 0, lead_5_11b || 0, lead_5_11c || 0, lead_5_11d || 0,
        id
      );

      res.json({ success: true });
    } catch (error) {
      res.status(500).json({ error: "Failed to update session" });
    }
  });

  app.delete("/api/sessions/:id", (req, res) => {
    try {
      const { id } = req.params;
      db.prepare("DELETE FROM sessions WHERE id = ?").run(id);
      res.json({ success: true });
    } catch (error) {
      res.status(500).json({ error: "Failed to delete session" });
    }
  });

  app.post("/api/sessions/bulk", (req, res) => {
    try {
      const sessions = req.body;
      if (!Array.isArray(sessions)) {
        return res.status(400).json({ error: "Invalid data format" });
      }

      const insert = db.prepare(`
        INSERT INTO sessions (
          date, gym, notes,
          bouldering_v0_v1, bouldering_v2, bouldering_v3, bouldering_v4,
          lead_5_9, lead_5_10a, lead_5_10b, lead_5_10c, lead_5_10d,
          lead_5_11a, lead_5_11b, lead_5_11c, lead_5_11d
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
      `);

      const insertMany = db.transaction((data) => {
        for (const s of data) {
          insert.run(
            s.date, s.gym, s.notes || "",
            s.bouldering_v0_v1 || 0, s.bouldering_v2 || 0, s.bouldering_v3 || 0, s.bouldering_v4 || 0,
            s.lead_5_9 || 0, s.lead_5_10a || 0, s.lead_5_10b || 0, s.lead_5_10c || 0, s.lead_5_10d || 0,
            s.lead_5_11a || 0, s.lead_5_11b || 0, s.lead_5_11c || 0, s.lead_5_11d || 0
          );
        }
      });

      insertMany(sessions);
      res.json({ success: true, count: sessions.length });
    } catch (error) {
      console.error(error);
      res.status(500).json({ error: "Failed to import sessions" });
    }
  });

  app.get("/api/gyms", (req, res) => {
    try {
      const gyms = db.prepare("SELECT DISTINCT gym FROM sessions").all();
      res.json(gyms.map(g => g.gym));
    } catch (error) {
      res.status(500).json({ error: "Failed to fetch gyms" });
    }
  });

  // Vite middleware for development
  if (process.env.NODE_ENV !== "production") {
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: "spa",
    });
    app.use(vite.middlewares);
  } else {
    app.use(express.static(path.join(__dirname, "dist")));
    app.get("*", (req, res) => {
      res.sendFile(path.join(__dirname, "dist", "index.html"));
    });
  }

  app.listen(PORT, "0.0.0.0", () => {
    console.log(`Server running on http://localhost:${PORT}`);
  });
}

startServer();
