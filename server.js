const express = require('express');
const mysql = require('mysql2/promise');
const multer = require('multer');
const XLSX = require('xlsx');
const fs = require('fs');

const app = express();
const PORT = 3001;
app.use(express.json());
app.use(express.static('public'));
const upload = multer({ dest: 'uploads/' });

const pool = mysql.createPool({
  host: 'srv-qlio-base', user: 'user14', password: 'US76',
  database: 'td1user14db', waitForConnections: true, connectionLimit: 10
});

// ── LOGIN ──────────────────────────────────────────────────────
app.post('/api/login', async (req, res) => {
  const { badge } = req.body;
  if (!badge || badge.length !== 6) return res.status(400).json({ success: false, message: 'Badge invalide.' });
  try {
    const c = await pool.getConnection();
    const [rows] = await c.query('SELECT * FROM Utilisateurs WHERE MATRIC = ?', [badge]);
    c.release();
    if (!rows.length) return res.json({ success: false, message: 'Badge inconnu.' });
    const u = rows[0];
    if (u.poste === 'operateur') return res.json({ success: false, message: 'Accès refusé — réservé aux superviseurs.' });
    res.json({ success: true, nom: u.NOMP, badge: u.MATRIC, poste: u.poste });
  } catch (e) { res.status(500).json({ success: false, message: e.message }); }
});

app.get('/api/test', (req, res) => res.json({ message: 'ERP en ligne !' }));

// ── UTILISATEURS (admin uniquement) ───────────────────────────
app.get('/api/utilisateurs', async (req, res) => {
  try {
    const c = await pool.getConnection();
    const [rows] = await c.query('SELECT ID_PERSON, MATRIC, NOMP, poste, SOC_INTER FROM Utilisateurs ORDER BY poste, NOMP');
    c.release(); res.json(rows);
  } catch (e) { res.status(500).json({ error: e.message }); }
});

app.post('/api/utilisateurs', async (req, res) => {
  const { badge, nom, poste, soc_inter } = req.body;
  if (!badge || !nom || !poste) return res.status(400).json({ success: false, message: 'Badge, nom et poste obligatoires.' });
  if (!/^\d{6}$/.test(badge)) return res.status(400).json({ success: false, message: 'Le badge doit contenir exactement 6 chiffres.' });
  try {
    const c = await pool.getConnection();
    const [ex] = await c.query('SELECT ID_PERSON FROM Utilisateurs WHERE MATRIC = ?', [badge]);
    if (ex.length) { c.release(); return res.json({ success: false, message: 'Ce badge existe déjà.' }); }
    await c.query('INSERT INTO Utilisateurs (MATRIC, NOMP, poste, SOC_INTER) VALUES (?, ?, ?, ?)',
      [badge, nom, poste, soc_inter || null]);
    c.release(); res.json({ success: true });
  } catch (e) { res.status(500).json({ success: false, message: e.message }); }
});

app.put('/api/utilisateurs/:id', async (req, res) => {
  const { nom, poste, soc_inter } = req.body;
  if (!nom || !poste) return res.status(400).json({ success: false, message: 'Nom et poste obligatoires.' });
  try {
    const c = await pool.getConnection();
    const [result] = await c.query('UPDATE Utilisateurs SET NOMP = ?, poste = ?, SOC_INTER = ? WHERE ID_PERSON = ?',
      [nom, poste, soc_inter || null, req.params.id]);
    c.release();
    if (result.affectedRows === 0) return res.json({ success: false, message: 'Utilisateur introuvable.' });
    res.json({ success: true });
  } catch (e) { res.status(500).json({ success: false, message: e.message }); }
});

app.delete('/api/utilisateurs/:id', async (req, res) => {
  try {
    const c = await pool.getConnection();
    // Empêcher la suppression de l'admin principal
    const [u] = await c.query('SELECT MATRIC FROM Utilisateurs WHERE ID_PERSON = ?', [req.params.id]);
    if (u.length && u[0].MATRIC === '000000') { c.release(); return res.json({ success: false, message: 'Impossible de supprimer l\'administrateur principal.' }); }
    const [result] = await c.query('DELETE FROM Utilisateurs WHERE ID_PERSON = ?', [req.params.id]);
    c.release();
    if (result.affectedRows === 0) return res.json({ success: false, message: 'Utilisateur introuvable.' });
    res.json({ success: true });
  } catch (e) { res.status(500).json({ success: false, message: e.message }); }
});

// ── HISTORIQUE DES IMPORTS ─────────────────────────────────────
app.get('/api/stock/historique', async (req, res) => {
  try {
    const c = await pool.getConnection();
    const [rows] = await c.query(`
      SELECT DATE_IMPORT, COUNT(*) as nb_references
      FROM ERP_Stock
      GROUP BY DATE_IMPORT
      ORDER BY DATE_IMPORT DESC
      LIMIT 50`);
    c.release(); res.json(rows);
  } catch (e) { res.status(500).json({ error: e.message }); }
});

// Stock à une date précise
app.get('/api/stock/date/:date', async (req, res) => {
  try {
    const c = await pool.getConnection();
    const [rows] = await c.query(`
      SELECT p.ID_PRODUIT, p.REFERENCE, p.DESIGNATION, p.TYPE,
        s.QUANTITE, s.DATE_IMPORT,
        ss.SEUIL_FIXE, ss.LOT_REAPPRO,
        CASE WHEN s.QUANTITE <= ss.SEUIL_FIXE THEN 'rouge'
             WHEN s.QUANTITE <= ss.SEUIL_FIXE * 1.5 THEN 'orange'
             ELSE 'vert' END as ALERTE
      FROM ERP_Produits p
      JOIN ERP_Stock s ON p.ID_PRODUIT = s.ID_PRODUIT
        AND s.DATE_IMPORT = ?
      LEFT JOIN ERP_Stock_Securite ss ON p.ID_PRODUIT = ss.ID_PRODUIT
      ORDER BY p.REFERENCE`, [req.params.date]);
    c.release(); res.json(rows);
  } catch (e) { res.status(500).json({ error: e.message }); }
});

// ── STOCK IMPORT ───────────────────────────────────────────────
app.post('/api/stock/import', upload.single('fichier'), async (req, res) => {
  if (!req.file) return res.status(400).json({ success: false, message: 'Aucun fichier.' });
  try {
    const wb = XLSX.readFile(req.file.path);
    const rows = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]]);
    const map = {};
    rows.forEach(r => {
      const ref = r['Code Produit'], des = r['Libellé Produit'], q = parseFloat(r['Qté CIMAG']) || 0;
      if (!ref || typeof ref !== 'string') return;
      if (!map[ref]) map[ref] = { designation: des || '', quantite: 0 };
      if (des && !map[ref].designation) map[ref].designation = des;
      map[ref].quantite += q;
    });
    const c = await pool.getConnection();
    let nb = 0, nv = 0;
    for (const [ref, d] of Object.entries(map)) {
      const [ex] = await c.query('SELECT ID_PRODUIT FROM ERP_Produits WHERE REFERENCE = ?', [ref]);
      let id;
      if (!ex.length) {
        const [r] = await c.query('INSERT INTO ERP_Produits (REFERENCE, DESIGNATION) VALUES (?, ?)', [ref, d.designation]);
        id = r.insertId; nv++;
        await c.query('INSERT INTO ERP_Stock_Securite (ID_PRODUIT, POURCENTAGE) VALUES (?, 20) ON DUPLICATE KEY UPDATE ID_PRODUIT=ID_PRODUIT', [id]);
      } else {
        id = ex[0].ID_PRODUIT;
        if (d.designation) await c.query('UPDATE ERP_Produits SET DESIGNATION = ? WHERE ID_PRODUIT = ? AND (DESIGNATION IS NULL OR DESIGNATION = "")', [d.designation, id]);
      }
      await c.query('INSERT INTO ERP_Stock (ID_PRODUIT, QUANTITE, DATE_IMPORT) VALUES (?, ?, NOW())', [id, d.quantite]);
      nb++;
    }
    c.release(); fs.unlinkSync(req.file.path);
    res.json({ success: true, message: `Import : ${nb} références, ${nv} nouvelles.` });
  } catch (e) {
    if (req.file && fs.existsSync(req.file.path)) fs.unlinkSync(req.file.path);
    res.status(500).json({ success: false, message: e.message });
  }
});

// ── STOCK GET ──────────────────────────────────────────────────
app.get('/api/stock', async (req, res) => {
  try {
    const c = await pool.getConnection();
    const [rows] = await c.query(`
      SELECT p.ID_PRODUIT, p.REFERENCE, p.DESIGNATION, p.TYPE,
        s.QUANTITE, s.DATE_IMPORT, ss.SEUIL_FIXE, ss.LOT_REAPPRO,
        CASE WHEN s.QUANTITE <= ss.SEUIL_FIXE THEN 'rouge'
             WHEN s.QUANTITE <= ss.SEUIL_FIXE * 1.5 THEN 'orange'
             ELSE 'vert' END as ALERTE
      FROM ERP_Produits p
      LEFT JOIN ERP_Stock s ON p.ID_PRODUIT = s.ID_PRODUIT
        AND s.DATE_IMPORT = (SELECT MAX(DATE_IMPORT) FROM ERP_Stock WHERE ID_PRODUIT = p.ID_PRODUIT)
      LEFT JOIN ERP_Stock_Securite ss ON p.ID_PRODUIT = ss.ID_PRODUIT
      ORDER BY p.REFERENCE`);
    c.release(); res.json(rows);
  } catch (e) { res.status(500).json({ error: e.message }); }
});

// ── STOCK SECURITE IMPORT ──────────────────────────────────────
app.post('/api/stock-securite/import', upload.single('fichier'), async (req, res) => {
  if (!req.file) return res.status(400).json({ success: false, message: 'Aucun fichier.' });
  try {
    const wb = XLSX.readFile(req.file.path);
    const rows = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]]);
    const c = await pool.getConnection();
    let nb = 0;
    for (const row of rows) {
      const ref = String(row['REF'] || '').trim();
      const ss = parseFloat(row['Stock sécurité']) || 0;
      const lot = parseFloat(row['Lot réapprovisionnement']) || 1;
      if (!ref) continue;
      const [p] = await c.query('SELECT ID_PRODUIT FROM ERP_Produits WHERE REFERENCE = ?', [ref]);
      if (!p.length) continue;
      await c.query('INSERT INTO ERP_Stock_Securite (ID_PRODUIT, POURCENTAGE, SEUIL_FIXE, LOT_REAPPRO) VALUES (?, 0, ?, ?) ON DUPLICATE KEY UPDATE SEUIL_FIXE = ?, LOT_REAPPRO = ?',
        [p[0].ID_PRODUIT, ss, lot, ss, lot]);
      nb++;
    }
    c.release(); fs.unlinkSync(req.file.path);
    res.json({ success: true, message: `${nb} références mises à jour.` });
  } catch (e) {
    if (req.file && fs.existsSync(req.file.path)) fs.unlinkSync(req.file.path);
    res.status(500).json({ success: false, message: e.message });
  }
});

// ── STOCK SECURITE PUT ─────────────────────────────────────────
app.put('/api/stock-securite/:id', async (req, res) => {
  const { seuil_fixe, lot_reappro } = req.body;
  try {
    const c = await pool.getConnection();
    await c.query('UPDATE ERP_Stock_Securite SET SEUIL_FIXE = ?, LOT_REAPPRO = ? WHERE ID_PRODUIT = ?',
      [seuil_fixe ?? 0, lot_reappro ?? 1, req.params.id]);
    c.release(); res.json({ success: true });
  } catch (e) { res.status(500).json({ success: false, message: e.message }); }
});

// ── PRODUITS ───────────────────────────────────────────────────
app.get('/api/produits', async (req, res) => {
  try {
    const c = await pool.getConnection();
    const [rows] = await c.query('SELECT * FROM ERP_Produits ORDER BY REFERENCE');
    c.release(); res.json(rows);
  } catch (e) { res.status(500).json({ error: e.message }); }
});

app.post('/api/produits/creer', async (req, res) => {
  const { reference, designation, type } = req.body;
  if (!reference || !designation) return res.status(400).json({ success: false, message: 'Référence et désignation obligatoires.' });
  try {
    const c = await pool.getConnection();
    const [ex] = await c.query('SELECT ID_PRODUIT FROM ERP_Produits WHERE REFERENCE = ?', [reference]);
    if (ex.length) { c.release(); return res.json({ success: false, message: 'Cette référence existe déjà.' }); }
    await c.query('INSERT INTO ERP_Produits (REFERENCE, DESIGNATION, TYPE) VALUES (?, ?, ?)', [reference, designation, type || 'fabrique']);
    c.release(); res.json({ success: true });
  } catch (e) { res.status(500).json({ success: false, message: e.message }); }
});

app.put('/api/produits/:id/type', async (req, res) => {
  try {
    const c = await pool.getConnection();
    await c.query('UPDATE ERP_Produits SET TYPE = ? WHERE ID_PRODUIT = ?', [req.body.type, req.params.id]);
    c.release(); res.json({ success: true });
  } catch (e) { res.status(500).json({ success: false, message: e.message }); }
});

// ── NOMENCLATURE ───────────────────────────────────────────────
app.get('/api/nomenclature/:id', async (req, res) => {
  try {
    const c = await pool.getConnection();
    const [rows] = await c.query(`
      SELECT n.ID_NOMENCLATURE, n.COEFFICIENT,
             p.ID_PRODUIT, p.REFERENCE, p.DESIGNATION, p.TYPE
      FROM ERP_Nomenclature n
      JOIN ERP_Produits p ON n.ID_PRODUIT_ENFANT = p.ID_PRODUIT
      WHERE n.ID_PRODUIT_PARENT = ?
      ORDER BY p.REFERENCE`, [req.params.id]);
    c.release(); res.json(rows);
  } catch (e) { res.status(500).json({ error: e.message }); }
});

app.post('/api/nomenclature/:id', async (req, res) => {
  const { id_produit_enfant, coefficient } = req.body;
  if (req.params.id == id_produit_enfant) return res.json({ success: false, message: 'Boucle interdite.' });
  try {
    const c = await pool.getConnection();
    // Vérifier doublon
    const [ex] = await c.query('SELECT ID_NOMENCLATURE FROM ERP_Nomenclature WHERE ID_PRODUIT_PARENT = ? AND ID_PRODUIT_ENFANT = ?',
      [req.params.id, id_produit_enfant]);
    if (ex.length) { c.release(); return res.json({ success: false, message: 'Ce composant existe déjà dans cette nomenclature.' }); }
    await c.query('INSERT INTO ERP_Nomenclature (ID_PRODUIT_PARENT, ID_PRODUIT_ENFANT, COEFFICIENT) VALUES (?, ?, ?)',
      [req.params.id, id_produit_enfant, coefficient || 1]);
    c.release(); res.json({ success: true });
  } catch (e) { res.status(500).json({ success: false, message: e.message }); }
});

app.put('/api/nomenclature/:id', async (req, res) => {
  const { coefficient } = req.body;
  if (!coefficient || isNaN(coefficient)) return res.status(400).json({ success: false, message: 'Coefficient invalide.' });
  try {
    const c = await pool.getConnection();
    const [result] = await c.query('UPDATE ERP_Nomenclature SET COEFFICIENT = ? WHERE ID_NOMENCLATURE = ?',
      [parseFloat(coefficient), req.params.id]);
    c.release();
    if (result.affectedRows === 0) return res.json({ success: false, message: 'Ligne introuvable (ID: ' + req.params.id + ')' });
    res.json({ success: true });
  } catch (e) { res.status(500).json({ success: false, message: e.message }); }
});

app.delete('/api/nomenclature/:id', async (req, res) => {
  try {
    const c = await pool.getConnection();
    const [result] = await c.query('DELETE FROM ERP_Nomenclature WHERE ID_NOMENCLATURE = ?', [req.params.id]);
    c.release();
    if (result.affectedRows === 0) return res.json({ success: false, message: 'Ligne introuvable (ID: ' + req.params.id + ')' });
    res.json({ success: true });
  } catch (e) { res.status(500).json({ success: false, message: e.message }); }
});

// ── CALCUL BESOINS ─────────────────────────────────────────────
app.post('/api/besoins', async (req, res) => {
  const { id_produit, quantite } = req.body;
  if (!id_produit || !quantite) return res.status(400).json({ success: false, message: 'Paramètres manquants.' });
  try {
    const c = await pool.getConnection();
    async function calc(idProduit, qteParent, niveau, visited = new Set()) {
      if (niveau > 10 || visited.has(idProduit)) return [];
      visited = new Set(visited); visited.add(idProduit);
      const [comps] = await c.query(`
        SELECT n.COEFFICIENT, p.ID_PRODUIT, p.REFERENCE, p.DESIGNATION, p.TYPE,
          COALESCE(s.QUANTITE, 0) as STOCK,
          COALESCE(ss.SEUIL_FIXE, 0) as SEUIL,
          COALESCE(ss.LOT_REAPPRO, 1) as LOT
        FROM ERP_Nomenclature n
        JOIN ERP_Produits p ON n.ID_PRODUIT_ENFANT = p.ID_PRODUIT
        LEFT JOIN ERP_Stock s ON p.ID_PRODUIT = s.ID_PRODUIT
          AND s.DATE_IMPORT = (SELECT MAX(DATE_IMPORT) FROM ERP_Stock WHERE ID_PRODUIT = p.ID_PRODUIT)
        LEFT JOIN ERP_Stock_Securite ss ON p.ID_PRODUIT = ss.ID_PRODUIT
        WHERE n.ID_PRODUIT_PARENT = ?`, [idProduit]);
      let res = [];
      for (const co of comps) {
        const brut = co.COEFFICIENT * qteParent;
        const util = Math.max(0, co.STOCK - co.SEUIL);
        const net = Math.max(0, brut - util);
        const lot = Math.max(1, co.LOT);
        const suggestion = net > 0 ? Math.ceil(net / lot) * lot : 0;
        res.push({ id_produit: co.ID_PRODUIT, reference: co.REFERENCE, designation: co.DESIGNATION,
          type: co.TYPE, coefficient: co.COEFFICIENT, besoin_brut: brut, stock: co.STOCK,
          seuil_securite: co.SEUIL, stock_utilisable: util, besoin_net: net,
          lot_reappro: lot, suggestion, niveau,
          a_produire: co.TYPE === 'fabrique' && net > 0,
          a_acheter: co.TYPE === 'achete' && net > 0 });
        res = res.concat(await calc(co.ID_PRODUIT, brut, niveau + 1, visited));
      }
      return res;
    }
    const besoins = await calc(id_produit, quantite, 1);
    c.release();
    res.json({ success: true, besoins,
      suggestions_of: besoins.filter(b => b.a_produire),
      ordres_achat: besoins.filter(b => b.a_acheter),
      stock_suffisant: besoins.every(b => b.besoin_net === 0) });
  } catch (e) { res.status(500).json({ success: false, message: e.message }); }
});

// ── EXPORT GENERIQUE ───────────────────────────────────────────
app.post('/api/export/generique', async (req, res) => {
  const { data, filename, sheetname } = req.body;
  try {
    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.aoa_to_sheet(data);
    XLSX.utils.book_append_sheet(wb, ws, sheetname || 'Export');
    const buffer = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
    res.setHeader('Content-Disposition', `attachment; filename="${filename}"`);
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.send(buffer);
  } catch (e) { res.status(500).json({ success: false, message: e.message }); }
});

// ── START ──────────────────────────────────────────────────────
if (!fs.existsSync('uploads')) fs.mkdirSync('uploads');
app.listen(PORT, () => {
  console.log(`\n================================================`);
  console.log(` ERP demarre sur http://localhost:${PORT}`);
  console.log(` Appuyez sur CTRL+C pour arreter`);
  console.log(`================================================\n`);
});