import express from "express";
import { createServer as createViteServer } from "vite";
import Database from "better-sqlite3";
import path from "path";
import { fileURLToPath } from "url";

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const db = new Database("training_program.db");

// Initialize database
db.exec(`
  CREATE TABLE IF NOT EXISTS programs (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    institution_name TEXT,
    amie_code TEXT,
    school_year TEXT,
    responsible TEXT,
    position TEXT,
    creation_date TEXT,
    approved_by TEXT,
    general_data TEXT, -- JSON
    justification TEXT,
    objectives TEXT, -- JSON
    needs_diagnosis TEXT, -- JSON
    thematic_axes TEXT, -- JSON
    schedule TEXT, -- JSON
    methodology TEXT, -- JSON
    resources TEXT, -- JSON
    evaluation TEXT, -- JSON
    attendance TEXT, -- JSON
    commitments TEXT, -- JSON
    created_at DATETIME DEFAULT CURRENT_TIMESTAMP
  )
`);

async function startServer() {
  const app = express();
  const PORT = 3000;

  app.use(express.json({ limit: '50mb' }));

  // API Routes
  app.post("/api/programs", (req, res) => {
    try {
      const data = req.body;
      const stmt = db.prepare(`
        INSERT INTO programs (
          institution_name, amie_code, school_year, responsible, position, 
          creation_date, approved_by, general_data, justification, objectives, 
          needs_diagnosis, thematic_axes, schedule, methodology, resources, 
          evaluation, attendance, commitments
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
      `);

      const result = stmt.run(
        data.institution_name, data.amie_code, data.school_year, data.responsible, data.position,
        data.creation_date, data.approved_by, JSON.stringify(data.general_data), data.justification,
        JSON.stringify(data.objectives), JSON.stringify(data.needs_diagnosis), JSON.stringify(data.thematic_axes),
        JSON.stringify(data.schedule), JSON.stringify(data.methodology), JSON.stringify(data.resources),
        JSON.stringify(data.evaluation), JSON.stringify(data.attendance), JSON.stringify(data.commitments)
      );

      res.json({ id: result.lastInsertRowid, success: true });
    } catch (error) {
      console.error("Error saving program:", error);
      res.status(500).json({ error: "Failed to save program" });
    }
  });

  app.get("/api/programs", (req, res) => {
    try {
      const programs = db.prepare("SELECT * FROM programs ORDER BY created_at DESC").all();
      const parsedPrograms = programs.map((p: any) => ({
        ...p,
        general_data: JSON.parse(p.general_data),
        objectives: JSON.parse(p.objectives),
        needs_diagnosis: JSON.parse(p.needs_diagnosis),
        thematic_axes: JSON.parse(p.thematic_axes),
        schedule: JSON.parse(p.schedule),
        methodology: JSON.parse(p.methodology),
        resources: JSON.parse(p.resources),
        evaluation: JSON.parse(p.evaluation),
        attendance: JSON.parse(p.attendance),
        commitments: JSON.parse(p.commitments)
      }));
      res.json(parsedPrograms);
    } catch (error) {
      console.error("Error fetching programs:", error);
      res.status(500).json({ error: "Failed to fetch programs" });
    }
  });

  // Vite middleware for development
  if (process.env.NODE_ENV !== "production") {
    const vite = await createViteServer({
      server: { 
        middlewareMode: true,
        hmr: process.env.DISABLE_HMR !== 'true',
      },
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
