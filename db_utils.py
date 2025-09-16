import sqlite3
from typing import Iterable, List, Tuple, Optional, Dict, Any

DB_PATH = "extractions.db"

SCHEMA = """
CREATE TABLE IF NOT EXISTS transactions (
	id INTEGER PRIMARY KEY AUTOINCREMENT,
	date_comptable TEXT,
	date_valeur TEXT,
	utilisateur TEXT,
	num_piece TEXT,
	num_evenement TEXT,
	code_ope TEXT,
	libelle TEXT,
	debit REAL,
	credit REAL,
	source_file TEXT,
	batch_id TEXT,
	created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
);
"""


def get_conn(path: Optional[str] = None) -> sqlite3.Connection:
	return sqlite3.connect(path or DB_PATH, check_same_thread=False)


def init_db(conn: sqlite3.Connection) -> None:
	with conn:
		conn.executescript(SCHEMA)
		# Best-effort migration for older DBs lacking batch_id
		try:
			conn.execute("ALTER TABLE transactions ADD COLUMN batch_id TEXT")
		except Exception:
			pass
		# Create indexes (idempotent) AFTER migration
		try:
			conn.execute("CREATE INDEX IF NOT EXISTS idx_transactions_batch ON transactions(batch_id)")
		except Exception:
			pass
		try:
			conn.execute("CREATE INDEX IF NOT EXISTS idx_transactions_dates ON transactions(date_comptable, date_valeur)")
		except Exception:
			pass
		try:
			conn.execute("CREATE INDEX IF NOT EXISTS idx_transactions_text ON transactions(libelle)")
		except Exception:
			pass


def insert_transactions(
	conn: sqlite3.Connection,
	rows: Iterable[Tuple[str, str, str, str, str, str, str, float, float]],
	source_file: str,
	batch_id: Optional[str] = None,
) -> int:
	data = [
		(
			r[0], r[1], r[2], r[3], r[4], r[5], r[6],
			float(r[7]) if r[7] is not None else 0.0,
			float(r[8]) if r[8] is not None else 0.0,
			source_file,
			batch_id,
		)
		for r in rows
	]
	with conn:
		conn.executemany(
			"""
			INSERT INTO transactions (
				date_comptable, date_valeur, utilisateur, num_piece, num_evenement,
				code_ope, libelle, debit, credit, source_file, batch_id
			) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
			""",
			data,
		)
		return conn.total_changes


def fetch_transactions(
	conn: sqlite3.Connection,
	limit: int = 1000,
	offset: int = 0,
	filters: Optional[Dict[str, Any]] = None,
) -> List[Tuple]:
	filters = filters or {}
	where_clauses = []
	params: List[Any] = []
	if filters.get("date_start"):
		where_clauses.append("date(date_comptable, 'start of day') >= date(?, 'start of day')")
		params.append(filters["date_start"])
	if filters.get("date_end"):
		where_clauses.append("date(date_comptable, 'start of day') <= date(?, 'start of day')")
		params.append(filters["date_end"])
	if filters.get("q"):
		where_clauses.append("(libelle LIKE ? OR utilisateur LIKE ? OR code_ope LIKE ? OR num_piece LIKE ? OR num_evenement LIKE ?)")
		q = f"%{filters['q']}%"
		params.extend([q, q, q, q, q])
	if filters.get("source_file"):
		where_clauses.append("source_file = ?")
		params.append(filters["source_file"])
	if filters.get("batch_id"):
		where_clauses.append("batch_id = ?")
		params.append(filters["batch_id"])
	if filters.get("min_debit") is not None:
		where_clauses.append("debit >= ?")
		params.append(float(filters["min_debit"]))
	if filters.get("max_debit") is not None:
		where_clauses.append("debit <= ?")
		params.append(float(filters["max_debit"]))
	if filters.get("min_credit") is not None:
		where_clauses.append("credit >= ?")
		params.append(float(filters["min_credit"]))
	if filters.get("max_credit") is not None:
		where_clauses.append("credit <= ?")
		params.append(float(filters["max_credit"]))

	where_sql = ("WHERE " + " AND ".join(where_clauses)) if where_clauses else ""
	cur = conn.cursor()
	cur.execute(
		f"""
		SELECT id, date_comptable, date_valeur, utilisateur, num_piece, num_evenement,
			code_ope, libelle, debit, credit, source_file, batch_id, created_at
		FROM transactions
		{where_sql}
		ORDER BY created_at DESC, id DESC
		LIMIT ? OFFSET ?
		""",
		(*params, limit, offset),
	)
	return cur.fetchall()


def fetch_batches(conn: sqlite3.Connection, limit: int = 100, offset: int = 0) -> List[Tuple]:
	cur = conn.cursor()
	cur.execute(
		"""
		SELECT batch_id, MIN(created_at) AS created_at, source_file, COUNT(*) AS n,
			SUM(debit) AS sum_debit, SUM(credit) AS sum_credit
		FROM transactions
		WHERE batch_id IS NOT NULL AND batch_id <> ''
		GROUP BY batch_id, source_file
		ORDER BY created_at DESC
		LIMIT ? OFFSET ?
		""",
		(limit, offset),
	)
	return cur.fetchall()


def delete_batch(conn: sqlite3.Connection, batch_id: str) -> int:
	with conn:
		conn.execute("DELETE FROM transactions WHERE batch_id = ?", (batch_id,))
		return conn.total_changes


def delete_transaction(conn: sqlite3.Connection, tx_id: int) -> int:
	with conn:
		conn.execute("DELETE FROM transactions WHERE id = ?", (tx_id,))
		return conn.total_changes


def update_transaction(conn: sqlite3.Connection, tx_id: int, fields: Dict[str, Any]) -> int:
	# Allow only known columns to be updated
	allowed = {
		"date_comptable",
		"date_valeur",
		"utilisateur",
		"num_piece",
		"num_evenement",
		"code_ope",
		"libelle",
		"debit",
		"credit",
	}
	payload = {k: v for k, v in fields.items() if k in allowed}
	if not payload:
		return 0
	sets = ", ".join(f"{k} = ?" for k in payload.keys())
	params = list(payload.values()) + [tx_id]
	with conn:
		conn.execute(f"UPDATE transactions SET {sets} WHERE id = ?", params)
		return conn.total_changes
