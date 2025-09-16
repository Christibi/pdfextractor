import base64
import io
import re
import uuid
from typing import List, Tuple

import pandas as pd
import streamlit as st

from pdf_extractor import (
	extract_tables_from_pdf,
	extract_text_from_pdf,
	write_tables_to_excel,
)
from db_utils import get_conn, init_db, insert_transactions, fetch_transactions, fetch_batches, delete_batch, delete_transaction


st.set_page_config(page_title="PDF Extractor", page_icon="📄", layout="wide")

# Light pro styling
st.markdown(
	"""
	<style>
		:root {--primary-color: #0f6fff;}
		.stButton>button {border-radius: 6px;}
		[data-testid="stMetric"] [data-testid="stMetricValue"]{font-weight:700}
		[data-testid="stDataFrame"] table {font-size: 0.92rem;}
	</style>
	""",
	unsafe_allow_html=True,
)


def _make_download_button(data: bytes, label: str, file_name: str, mime: str) -> None:
	st.download_button(
		label=label,
		data=data,
		file_name=file_name,
		mime=mime,
		use_container_width=True,
	)

# Init DB once per session
if "_db_conn" not in st.session_state:
	st.session_state._db_conn = get_conn()
	init_db(st.session_state._db_conn)

# Session defaults for extraction
for key, default in [
	("last_file_name", None),
	("full_text", ""),
	("tables", []),
	("rows_from_text", []),
	("rows_from_tables", []),
]:
	if key not in st.session_state:
		st.session_state[key] = default

st.title("Extraction de contenu PDF")
st.caption("Interface professionnelle avec gestion des enregistrements et recherche en base.")

# Constants and helpers used across tabs
HEADERS = [
	"Date Comptable",
	"Date de Valeur",
	"Utilisateur",
	"N° Pièce",
	"N° Événement",
	"Code Opé",
	"Libellé Écriture",
	"Débit",
	"Crédit",
]
HEADER_TOKENS = {"date", "valeur", "utilisateur", "pi", "év", "event", "code", "libell", "débit", "debit", "crédit", "credit"}


def _looks_like_header(cells: List[str]) -> bool:
	joined = " ".join(cells).lower()
	return any(tok in joined for tok in HEADER_TOKENS)

def _normalize_tables_to_rows(tables_list: List[Tuple[int, pd.DataFrame]]) -> List[List[str]]:
	rows: List[List[str]] = []
	for _, df in tables_list:
		if df is None or df.empty:
			continue
		cur = df.copy()
		# enforce exactly 9 columns
		if cur.shape[1] < 9:
			for _ in range(9 - cur.shape[1]):
				cur[cur.shape[1]] = ""
		elif cur.shape[1] > 9:
			cur = cur.iloc[:, :9]
		for _, r in cur.iterrows():
			cells = [("" if pd.isna(v) else str(v)).strip() for v in r.tolist()]
			# drop empty rows
			if not any(cells):
				continue
			# drop header-like rows detected from OCR/table extraction
			if _looks_like_header(cells):
				continue
			rows.append(cells)
	return rows

def _parse_amount(text: str) -> float:
	if not isinstance(text, str) or text.strip() == "":
		return 0.0
	clean = text.replace("\xa0", " ")
	clean = clean.replace(" ", "")
	clean = clean.replace(",", ".")
	try:
		return float("".join(ch for ch in clean if (ch.isdigit() or ch in ".-")))
	except Exception:
		return 0.0

# Text parsing helpers
DATE_RE = r"(\d{2}/\d{2}/\d{4})"
AMT_WS = r"\d{1,3}(?:\s\d{3})*"
CHK = r"\d{6,7}"
TAIL_RE = re.compile(rf"(?:\s(?P<chk>{CHK}))?\s(?P<amt1>{AMT_WS})(?:\s+(?P<amt2>{AMT_WS}))?\s*$")

def _normalize_line(s: str) -> str:
	s = s.replace("|", " ").replace("_", " ").replace("—", " ").replace("–", " ")
	s = re.sub(r"\s+", " ", s)
	return s.strip()

def _looks_like_row_line(s: str) -> bool:
	return re.match(rf"^{DATE_RE}\s+{DATE_RE}\s+.+", s) is not None

TRIGGERS = [
	"RETRAIT CHQ NO", "RETRAIT CHQ N°", "REMISE CHEQUE NO", "REMISE CHQ NO", "CHEQUE NO", "CHQ NO",
]

def _split_tail_with_cheque(line: str) -> Tuple[str, str, str, bool]:
	m = TAIL_RE.search(line)
	if not m:
		return line, "", "", False
	prefix = line[: m.start()].strip()
	chk = m.group("chk") or ""
	amt1 = m.group("amt1") or ""
	amt2 = m.group("amt2") or ""
	upper = prefix.upper()
	if chk and (re.search(r"(\bNO\b|\bN°\b)[\s\.:,;]*$", upper) or any(t in upper for t in TRIGGERS)):
		prefix = f"{prefix} {chk}".strip()
		return prefix, amt1, amt2, True
	return prefix, amt1, amt2, False

DEBIT_KEYWORDS = [
	"RETRAIT", "FRAIS", "CHEQUE PAYE", "AGIOS", "TAXE", "CHQ IMP",
	"OD-REGULARISATIONS", "FACT", "RGL/IMP", "INT.IMPAYES", "OD-REGULARISATIONS NORMALES",
]
CREDIT_KEYWORDS = [
	"VERSEMENT", "VIREMENT", "REMISE", "TRF RECU", "TRFRECU", "TRF RECU", "TRF",
]

def _assign_single_amount_side(libelle_upper: str, amount_txt: str) -> Tuple[str, str]:
	if any(k in libelle_upper for k in DEBIT_KEYWORDS) and "REMISE" not in libelle_upper:
		return amount_txt, ""
	if any(k in libelle_upper for k in CREDIT_KEYWORDS):
		return "", amount_txt
	return "", amount_txt

def _parse_text_rows(full_text_value: str) -> List[List[str]]:
	rows: List[List[str]] = []
	for raw in full_text_value.splitlines():
		line = _normalize_line(raw)
		if not _looks_like_row_line(line):
			continue
		prefix, amt1, amt2, had_chk = _split_tail_with_cheque(line)
		m = re.match(rf"^{DATE_RE}\s+{DATE_RE}\s+(.*)$", prefix)
		if not m:
			continue
		date_c, date_v, rest = m.group(1), m.group(2), m.group(3)
		parts = rest.split()
		if len(parts) < 4:
			continue
		utilisateur = parts[0]
		num_piece = parts[1]
		num_even = parts[2]
		code_ope = parts[3]
		libelle = " ".join(parts[4:]).strip()
		debit_txt = ""
		credit_txt = ""
		if amt1 and amt2:
			debit_txt, credit_txt = amt1, amt2
		elif amt1:
			debit_txt, credit_txt = _assign_single_amount_side(libelle.upper(), amt1)
		rows.append([
			date_c,
			date_v,
			utilisateur,
			num_piece,
			num_even,
			code_ope,
			libelle,
			debit_txt,
			credit_txt,
		])
	return rows

# ---------- TABS LAYOUT ----------
main_tabs = st.tabs([
	"📥 Téléversement & extraction",
	"📝 Enregistrement (éditable)",
	"📚 Transactions en base",
	"🗂️ Lots d'enregistrement",
	"📊 Vue stylisée",
	"📦 Extraction rapide (sans base)",
])

# Tab 1: Upload & extraction
with main_tabs[0]:
	col_left, col_right = st.columns([1, 1])
	with col_left:
		uploaded_file = st.file_uploader("Choisir un PDF", type=["pdf"], accept_multiple_files=False)
	with col_right:
		use_ocr = st.toggle("Activer l'OCR (scans/images)", value=True)
		ocr_lang = st.text_input("Langue OCR (Tesseract)", value="eng+fra", help="Codes Tesseract, ex: eng, fra, eng+fra")
		ocr_empty_only = st.toggle("OCR seulement si texte manquant/faible", value=True)

	if uploaded_file is not None:
		file_bytes: bytes = uploaded_file.read()
		with st.spinner("Extraction en cours…"):
			full_text, page_texts = extract_text_from_pdf(
				file_bytes,
				use_ocr=use_ocr,
				ocr_lang=ocr_lang,
				ocr_on_empty_only=ocr_empty_only,
			)
			tables: List[Tuple[int, pd.DataFrame]] = extract_tables_from_pdf(file_bytes)
		st.success("Extraction terminée.")
		# Persist in session
		st.session_state.last_file_name = uploaded_file.name
		st.session_state.full_text = full_text or ""
		st.session_state.tables = tables or []
		st.session_state.rows_from_tables = _normalize_tables_to_rows(st.session_state.tables)
		st.session_state.rows_from_text = _parse_text_rows(st.session_state.full_text)

	# Preview extracted content
	st.subheader("Texte extrait")
	preview = (st.session_state.full_text or "").strip()
	if not preview:
		st.write("Aucun texte détecté (ou pas encore de téléversement).")
	else:
		st.text_area("Texte", value=preview[:20000], height=260)
		if st.session_state.last_file_name:
			_make_download_button(
				preview.encode("utf-8"),
				"Télécharger le texte (.txt)",
				file_name=f"{st.session_state.last_file_name.rsplit('.', 1)[0]}_text.txt",
				mime="text/plain",
			)

	st.subheader("Tableaux extraits (brut)")
	if not st.session_state.tables:
		st.write("Aucun tableau détecté.")
	else:
		labels = [f"T{i} (p.{p})" for i, (p, _) in enumerate(st.session_state.tables, start=1)]
		inner_tabs = st.tabs(labels)
		for tab, (page_num, df) in zip(inner_tabs, st.session_state.tables):
			with tab:
				st.caption(f"Page {page_num}")
				st.dataframe(df, use_container_width=True)
		if st.session_state.last_file_name:
			excel_bytes = write_tables_to_excel(st.session_state.tables)
			_make_download_button(
				excel_bytes,
				"Télécharger les tableaux bruts (.xlsx)",
				file_name=f"{st.session_state.last_file_name.rsplit('.', 1)[0]}_tables_raw.xlsx",
				mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
			)

# Tab 2: Enregistrement (editable)
with main_tabs[1]:
	st.subheader("Préparer l'enregistrement en base")
	norm_rows = (st.session_state.rows_from_tables or []) + (st.session_state.rows_from_text or [])
	st.write(f"Lignes détectées (avant édition): {len(norm_rows)}")
	if len(norm_rows) == 0:
		st.info("Téléversez un PDF et/ou activez l'OCR pour générer des lignes.")
	else:
		combined_df = pd.DataFrame(norm_rows, columns=HEADERS)
		editable_df = combined_df.copy()
		editable_df.insert(0, "Supprimer", False)
		edited = st.data_editor(
			editable_df,
			use_container_width=True,
			num_rows="dynamic",
			key="edit_grid",
		)
		to_save_df = edited[~edited["Supprimer"]].drop(columns=["Supprimer"]).reset_index(drop=True)
		to_save_df["_debit_val"] = to_save_df["Débit"].map(_parse_amount)
		to_save_df["_credit_val"] = to_save_df["Crédit"].map(_parse_amount)
		st.write(f"Lignes conservées: {len(to_save_df)}")

		c1, c2 = st.columns(2)
		with c1:
			csv_bytes = to_save_df.drop(columns=["_debit_val", "_credit_val"]).to_csv(index=False, sep=";", encoding="utf-8").encode("utf-8")
			name = st.session_state.last_file_name or "extraction"
			_make_download_button(csv_bytes, "Télécharger CSV (édité)", f"{name.rsplit('.', 1)[0]}_edited.csv", "text/csv")
		with c2:
			buf = io.BytesIO()
			with pd.ExcelWriter(buf, engine="openpyxl") as writer:
				(to_save_df.drop(columns=["_debit_val", "_credit_val"])) .to_excel(writer, index=False, sheet_name="Relevé")
			xlsx_bytes = buf.getvalue()
			_make_download_button(xlsx_bytes, "Télécharger Excel (édité)", f"{name.rsplit('.', 1)[0]}_edited.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

		st.divider()
		if st.button("Enregistrer en base", use_container_width=True):
			try:
				rows_for_db = []
				for _, r in to_save_df.iterrows():
					rows_for_db.append((
						r["Date Comptable"], r["Date de Valeur"], r["Utilisateur"], r["N° Pièce"], r["N° Événement"],
						r["Code Opé"], r["Libellé Écriture"], float(r["_debit_val"]), float(r["_credit_val"])
					))
				batch_id = str(uuid.uuid4())
				name = st.session_state.last_file_name or "extraction"
				inserted = insert_transactions(
					st.session_state._db_conn,
					rows_for_db,
					name,
					batch_id=batch_id,
				)
				st.success(f"{inserted} lignes enregistrées (Batch: {batch_id}).")
			except Exception as e:
				st.error(f"Erreur d'enregistrement: {e}")

# Tab 3: DB transactions with filters
with main_tabs[2]:
	st.subheader("Transactions enregistrées")
	fc1, fc2, fc3 = st.columns([1,1,2])
	with fc1:
		f_date_start = st.date_input("Date début", value=None, key="db_f_date_start", min_value=pd.to_datetime("1900-01-01").date())
		f_min_debit = st.number_input("Débit min", value=0.0, step=1000.0, key="db_f_min_debit")
	with fc2:
		f_date_end = st.date_input("Date fin", value=None, key="db_f_date_end", min_value=pd.to_datetime("1900-01-01").date())
		f_min_credit = st.number_input("Crédit min", value=0.0, step=1000.0, key="db_f_min_credit")
	with fc3:
		f_query = st.text_input("Recherche texte (libellé, utilisateur, code, n°)", value="", key="db_f_query")
		f_source = st.text_input("Fichier source exact (optionnel)", value="", key="db_f_source")
		f_batch = st.text_input("Batch ID (optionnel)", value="", key="db_f_batch")

	filters = {}
	if f_date_start:
		filters["date_start"] = f_date_start.strftime("%Y-%m-%d")
	if f_date_end:
		filters["date_end"] = f_date_end.strftime("%Y-%m-%d")
	if f_query:
		filters["q"] = f_query
	if f_source:
		filters["source_file"] = f_source
	if f_batch:
		filters["batch_id"] = f_batch
	if f_min_debit and f_min_debit > 0:
		filters["min_debit"] = f_min_debit
	if f_min_credit and f_min_credit > 0:
		filters["min_credit"] = f_min_credit

	rows = fetch_transactions(st.session_state._db_conn, limit=2000, offset=0, filters=filters)
	if not rows:
		st.info("Aucune transaction trouvée.")
	else:
		df_db = pd.DataFrame(
			rows,
			columns=[
				"id","Date Comptable","Date de Valeur","Utilisateur","N° Pièce","N° Événement",
				"Code Opé","Libellé Écriture","Débit","Crédit","Fichier Source","Batch ID","Enregistré le"
			],
		)
		# Totaux
		df_db_sum = df_db[["Débit", "Crédit"]].astype(float).sum()
		m1, m2 = st.columns(2)
		m1.metric("Total Débits (résultat)", f"{df_db_sum['Débit']:,.0f} XOF".replace(",", " "))
		m2.metric("Total Crédits (résultat)", f"{df_db_sum['Crédit']:,.0f} XOF".replace(",", " "))

		# Export zone (exclut colonnes: Fichier Source, Batch ID, Enregistré le)
		st.markdown("**Exporter les transactions filtrées**")
		exp_c1, exp_c2, exp_c3 = st.columns([1,1,2])
		with exp_c1:
			exp_start = st.date_input("Exporter de", value=f_date_start, key="exp_start", min_value=pd.to_datetime("1900-01-01").date())
		with exp_c2:
			exp_end = st.date_input("à", value=f_date_end, key="exp_end", min_value=pd.to_datetime("1900-01-01").date())
		with exp_c3:
			st.caption("Si vide, utilise l'intervalle de la table ci-dessus.")

		# Apply export date filter if provided
		df_for_export = df_db.copy()
		if exp_start or exp_end:
			df_for_export["_date_parsed"] = pd.to_datetime(df_for_export["Date Comptable"], format="%d/%m/%Y", errors="coerce")
			if exp_start:
				df_for_export = df_for_export[df_for_export["_date_parsed"] >= pd.Timestamp(exp_start)]
			if exp_end:
				df_for_export = df_for_export[df_for_export["_date_parsed"] <= pd.Timestamp(exp_end)]
			df_for_export = df_for_export.drop(columns=["_date_parsed"])  # cleanup

		cols_to_drop = ["Fichier Source", "Batch ID", "Enregistré le", "id"]
		df_export = df_for_export.drop(columns=cols_to_drop)
		# Show action buttons
		a1, a2 = st.columns(2)
		with a1:
			csv_bytes = df_export.to_csv(index=False, sep=";", encoding="utf-8").encode("utf-8")
			_make_download_button(csv_bytes, "Exporter CSV (transactions)", "transactions_export.csv", "text/csv")
		with a2:
			buf = io.BytesIO()
			with pd.ExcelWriter(buf, engine="openpyxl") as writer:
				df_export.to_excel(writer, index=False, sheet_name="Transactions")
			xlsx_bytes = buf.getvalue()
			_make_download_button(xlsx_bytes, "Exporter Excel (transactions)", "transactions_export.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

		# Suppression ciblée + édition
		df_db_display = df_db.copy()
		df_db_display.insert(0, "Supprimer", False)
		edited_db = st.data_editor(
			df_db_display,
			use_container_width=True,
			num_rows="fixed",
			key="db_grid2",
			column_config={
				"id": st.column_config.NumberColumn(disabled=True),
				"Enregistré le": st.column_config.TextColumn(disabled=True),
				"Fichier Source": st.column_config.TextColumn(disabled=True),
				"Batch ID": st.column_config.TextColumn(disabled=True),
			},
		)
		to_delete_ids = edited_db.loc[edited_db["Supprimer"] == True, "id"].tolist()  # noqa: E712
		if to_delete_ids:
			if st.button(f"Supprimer {len(to_delete_ids)} transactions sélectionnées", type="secondary", use_container_width=True, key="btn_del_rows"):
				deleted = 0
				for tx_id in to_delete_ids:
					deleted += delete_transaction(st.session_state._db_conn, int(tx_id))
				st.success(f"{deleted} transactions supprimées.")
				st.rerun()

		# Save edits
		if st.button("Enregistrer modifications", type="primary", use_container_width=True, key="btn_save_edits"):
			from db_utils import update_transaction
			updated = 0
			for _, row in edited_db.iterrows():
				orig = df_db[df_db["id"] == row["id"]].iloc[0]
				changes = {}
				mapping = {
					"Date Comptable": "date_comptable",
					"Date de Valeur": "date_valeur",
					"Utilisateur": "utilisateur",
					"N° Pièce": "num_piece",
					"N° Événement": "num_evenement",
					"Code Opé": "code_ope",
					"Libellé Écriture": "libelle",
					"Débit": "debit",
					"Crédit": "credit",
				}
				for col_ui, col_db in mapping.items():
					if str(row[col_ui]) != str(orig[col_ui]):
						val = row[col_ui]
						if col_ui in ("Débit", "Crédit"):
							try:
								val = float(val)
							except Exception:
								val = 0.0
						changes[col_db] = val
				if changes:
					updated += update_transaction(st.session_state._db_conn, int(row["id"]), changes)
			st.success(f"{updated} lignes mises à jour.")
			st.rerun()

# Tab 4: Batches
with main_tabs[3]:
	st.subheader("Lots d'enregistrement")
	batches = fetch_batches(st.session_state._db_conn, limit=200, offset=0)
	if not batches:
		st.info("Aucun lot enregistré pour le moment.")
	else:
		df_batches = pd.DataFrame(
			batches,
			columns=["Batch ID", "Créé le", "Fichier Source", "Nb lignes", "Total Débit", "Total Crédit"],
		)
		st.dataframe(df_batches, use_container_width=True)
		st.caption("Supprime un lot ou visualise/exports son contenu.")
		for i, row in df_batches.iterrows():
			batch_id = str(row['Batch ID'])
			source_file = row['Fichier Source']
			n_lines = int(row['Nb lignes'])
			with st.expander(f"Lot {batch_id} — {source_file} — {n_lines} lignes"):
				# Actions: export, delete, preview
				ac1, ac2 = st.columns([1,1])
				with ac1:
					# Fetch transactions in this batch for export/preview
					rows_in_batch = fetch_transactions(
						st.session_state._db_conn,
						limit=100000,
						offset=0,
						filters={"batch_id": batch_id},
					)
					if not rows_in_batch:
						st.info("Aucune transaction dans ce lot.")
					else:
						df_batch = pd.DataFrame(
							rows_in_batch,
							columns=[
								"id","Date Comptable","Date de Valeur","Utilisateur","N° Pièce","N° Événement",
								"Code Opé","Libellé Écriture","Débit","Crédit","Fichier Source","Batch ID","Enregistré le"
							],
						)
						# Export sans colonnes techniques
						df_export = df_batch.drop(columns=["Fichier Source", "Batch ID", "Enregistré le", "id"])
						c1, c2 = st.columns(2)
						with c1:
							csv_bytes = df_export.to_csv(index=False, sep=";", encoding="utf-8").encode("utf-8")
							_make_download_button(csv_bytes, "Exporter CSV (lot)", f"batch_{batch_id}.csv", "text/csv")
						with c2:
							buf = io.BytesIO()
							with pd.ExcelWriter(buf, engine="openpyxl") as writer:
								df_export.to_excel(writer, index=False, sheet_name="Lot")
							xlsx_bytes = buf.getvalue()
							_make_download_button(xlsx_bytes, "Exporter Excel (lot)", f"batch_{batch_id}.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
						st.divider()
						st.dataframe(df_batch, use_container_width=True, height=520)
				with ac2:
					if st.button("Supprimer ce lot", key=f"db_del_batch_{batch_id}"):
						deleted = delete_batch(st.session_state._db_conn, batch_id)
						st.success(f"Lot supprimé ({deleted} lignes).")

# Tab 5: Styled view
with main_tabs[4]:
	st.subheader("Historique des mouvements (stylisé)")
	# Choix de la source de visualisation
	source_choice = st.radio(
		"Source des données",
		options=["Données extraites (session)", "Lot en base"],
		horizontal=True,
		index=0,
		key="styled_source_choice",
	)

	if source_choice == "Données extraites (session)":
		full_text = st.session_state.full_text or ""
		if not full_text:
			st.info("Téléversez un PDF pour alimenter cette vue.")
		else:
			# header info (extrait du texte)
			header_info = {}
			lines = full_text.split('\n')
			for line in lines[:20]:
				if "CODE CLIENT:" in line:
					m = re.search(r"CODE CLIENT:\s*(\d+)", line)
					if m: header_info["code_client"] = m.group(1)
				if "AGENCE :" in line:
					m = re.search(r"AGENCE\s*:\s*(\d+)", line)
					if m: header_info["agence"] = m.group(1)
				if "COMPTE :" in line:
					m = re.search(r"COMPTE\s*:\s*([^\s]+)", line)
					if m: header_info["compte"] = m.group(1)
				if "HISTORIQUE DES MOUVEMENTS DU" in line:
					m = re.search(r"DU\s+(\d{2}/\d{2}/\d{4})\s+AU\s+(\d{2}/\d{2}/\d{4})", line)
					if m:
						header_info["date_debut"] = m.group(1)
						header_info["date_fin"] = m.group(2)
				if "INTITULE COMPTE" in line:
					m = re.search(r"INTITULE COMPTE\s+(.+)", line)
					if m: header_info["intitule"] = m.group(1).strip()

			col1, col2, col3 = st.columns(3)
			with col1:
				if "code_client" in header_info: st.write(f"**Code Client:** {header_info['code_client']}")
				if "agence" in header_info: st.write(f"**Agence:** {header_info['agence']}")
			with col2:
				if "compte" in header_info: st.write(f"**Compte:** {header_info['compte']}")
				if "intitule" in header_info: st.write(f"**Intitulé:** {header_info['intitule']}")
			with col3:
				if "date_debut" in header_info and "date_fin" in header_info:
					st.write(f"**Période:** {header_info['date_debut']} au {header_info['date_fin']}")

			# Build dataframe from session
			norm_rows_view = (st.session_state.rows_from_tables or []) + (st.session_state.rows_from_text or [])
			if not norm_rows_view:
				st.info("Aucune ligne exploitable n'a été détectée.")
			else:
				combined_df = pd.DataFrame(norm_rows_view, columns=HEADERS)
				combined_df["_debit_val"] = combined_df["Débit"].map(_parse_amount)
				combined_df["_credit_val"] = combined_df["Crédit"].map(_parse_amount)
				col_date1, col_date2 = st.columns(2)
				with col_date1:
					date_debut_filter = st.date_input(
						"Date de début",
						value=pd.to_datetime(header_info.get("date_debut", "01/01/2000"), format="%d/%m/%Y").date() if "date_debut" in header_info else None,
						min_value=pd.to_datetime("1900-01-01").date(),
					)
				with col_date2:
					date_fin_filter = st.date_input(
						"Date de fin",
						value=pd.to_datetime(header_info.get("date_fin", "31/12/2030"), format="%d/%m/%Y").date() if "date_fin" in header_info else None,
						min_value=pd.to_datetime("1900-01-01").date(),
					)
				if date_debut_filter and date_fin_filter:
					combined_df["_date_parsed"] = pd.to_datetime(combined_df["Date Comptable"], format="%d/%m/%Y", errors="coerce")
					filtered_df = combined_df[
						(combined_df["_date_parsed"] >= pd.Timestamp(date_debut_filter)) &
						(combined_df["_date_parsed"] <= pd.Timestamp(date_fin_filter))
					].copy()
				else:
					filtered_df = combined_df.copy()

				if len(filtered_df) == 0:
					st.warning("Aucune transaction pour la période sélectionnée.")
				else:
					total_debit = float(filtered_df["_debit_val"].sum())
					total_credit = float(filtered_df["_credit_val"].sum())
					count_tx = int(len(filtered_df))
					net_balance = total_credit - total_debit
					m1, m2, m3, m4 = st.columns(4)
					m1.metric("Total Débits", f"{total_debit:,.0f} XOF".replace(",", " "))
					m2.metric("Total Crédits", f"{total_credit:,.0f} XOF".replace(",", " "))
					m3.metric("Nombre de Transactions", f"{count_tx:,}".replace(",", " "))
					m4.metric("Solde Net", f"{net_balance:,.0f} XOF".replace(",", " "))
					st.divider()
					st.dataframe(
						filtered_df.drop(columns=["_debit_val", "_credit_val", "_date_parsed"]),
						use_container_width=True,
					)
	else:
		# Visualisation par lot depuis la base
		batches = fetch_batches(st.session_state._db_conn, limit=500, offset=0)
		if not batches:
			st.info("Aucun lot disponible en base.")
		else:
			df_batches = pd.DataFrame(
				batches,
				columns=["Batch ID", "Créé le", "Fichier Source", "Nb lignes", "Total Débit", "Total Crédit"],
			)
			batch_id = st.selectbox("Choisir un lot", df_batches["Batch ID"].tolist(), key="styled_batch_select")
			rows_in_batch = fetch_transactions(
				st.session_state._db_conn,
				limit=100000,
				offset=0,
				filters={"batch_id": batch_id},
			)
			if not rows_in_batch:
				st.info("Aucune transaction dans ce lot.")
			else:
				df_batch = pd.DataFrame(
					rows_in_batch,
					columns=[
						"id","Date Comptable","Date de Valeur","Utilisateur","N° Pièce","N° Événement",
						"Code Opé","Libellé Écriture","Débit","Crédit","Fichier Source","Batch ID","Enregistré le"
					],
				)
				# Prépare les colonnes numériques et dates
				df_batch["_debit_val"] = pd.to_numeric(df_batch["Débit"], errors="coerce").fillna(0.0)
				df_batch["_credit_val"] = pd.to_numeric(df_batch["Crédit"], errors="coerce").fillna(0.0)
				col_date1, col_date2 = st.columns(2)
				with col_date1:
					date_debut_filter = st.date_input("Date de début", value=None, min_value=pd.to_datetime("1900-01-01").date(), key="styled_batch_start")
				with col_date2:
					date_fin_filter = st.date_input("Date de fin", value=None, min_value=pd.to_datetime("1900-01-01").date(), key="styled_batch_end")
				if date_debut_filter or date_fin_filter:
					df_batch["_date_parsed"] = pd.to_datetime(df_batch["Date Comptable"], format="%d/%m/%Y", errors="coerce")
					mask = pd.Series([True] * len(df_batch))
					if date_debut_filter:
						mask &= df_batch["_date_parsed"] >= pd.Timestamp(date_debut_filter)
					if date_fin_filter:
						mask &= df_batch["_date_parsed"] <= pd.Timestamp(date_fin_filter)
					filtered_df = df_batch[mask].copy()
				else:
					filtered_df = df_batch.copy()

				if len(filtered_df) == 0:
					st.warning("Aucune transaction pour la période sélectionnée.")
				else:
					total_debit = float(filtered_df["_debit_val"].sum())
					total_credit = float(filtered_df["_credit_val"].sum())
					count_tx = int(len(filtered_df))
					net_balance = total_credit - total_debit
					m1, m2, m3, m4 = st.columns(4)
					m1.metric("Total Débits", f"{total_debit:,.0f} XOF".replace(",", " "))
					m2.metric("Total Crédits", f"{total_credit:,.0f} XOF".replace(",", " "))
					m3.metric("Nombre de Transactions", f"{count_tx:,}".replace(",", " "))
					m4.metric("Solde Net", f"{net_balance:,.0f} XOF".replace(",", " "))
					st.divider()
					st.dataframe(
						filtered_df.drop(columns=["_debit_val", "_credit_val"] + (["_date_parsed"] if "_date_parsed" in filtered_df.columns else [])),
						use_container_width=True,
					)

# Tab 6: Ad-hoc extraction without DB
with main_tabs[5]:
	st.subheader("Extraction rapide (hors base de données)")
	c1, c2 = st.columns([1,1])
	with c1:
		upload_quick = st.file_uploader("Choisir un PDF (rapide)", type=["pdf"], key="quick_uploader")
	with c2:
		quick_use_ocr = st.toggle("Activer l'OCR", value=True, key="quick_use_ocr")
		quick_ocr_lang = st.text_input("Langue OCR", value="eng+fra", key="quick_lang")
		quick_ocr_empty_only = st.toggle("OCR si texte faible seulement", value=True, key="quick_empty_only")

	if upload_quick is not None:
		q_bytes = upload_quick.read()
		with st.spinner("Extraction en cours…"):
			q_text, _ = extract_text_from_pdf(
				q_bytes,
				use_ocr=quick_use_ocr,
				ocr_lang=quick_ocr_lang,
				ocr_on_empty_only=quick_ocr_empty_only,
			)
			q_tables: List[Tuple[int, pd.DataFrame]] = extract_tables_from_pdf(q_bytes)
		st.success("Extraction terminée.")

		# Preview & downloads
		st.markdown("**Texte extrait**")
		st.text_area("Texte (aperçu)", value=(q_text or "")[:20000], height=220)
		_make_download_button((q_text or "").encode("utf-8"), "Télécharger le texte (.txt)", f"{upload_quick.name.rsplit('.',1)[0]}_quick_text.txt", "text/plain")

		st.markdown("**Tableaux extraits (brut)**")
		if not q_tables:
			st.write("Aucun tableau détecté.")
		else:
			labels = [f"T{i} (p.{p})" for i, (p, _) in enumerate(q_tables, start=1)]
			qtabs = st.tabs(labels)
			for tab, (page_num, df) in zip(qtabs, q_tables):
				with tab:
					st.caption(f"Page {page_num}")
					st.dataframe(df, use_container_width=True)
			excel_bytes = write_tables_to_excel(q_tables)
			_make_download_button(excel_bytes, "Télécharger tableaux (.xlsx)", f"{upload_quick.name.rsplit('.',1)[0]}_quick_tables.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

		# Normalized rows from tables + text (no DB)
		q_rows_tables = _normalize_tables_to_rows(q_tables)
		q_rows_text = _parse_text_rows(q_text or "")
		q_all = q_rows_tables + q_rows_text
		st.markdown(f"**Lignes normalisées:** {len(q_all)}")
		if q_all:
			df_q = pd.DataFrame(q_all, columns=HEADERS)
			st.dataframe(df_q.head(200), use_container_width=True)
			# Exports
			csv_bytes = df_q.to_csv(index=False, sep=";", encoding="utf-8").encode("utf-8")
			_make_download_button(csv_bytes, "Télécharger CSV (normalisé)", f"{upload_quick.name.rsplit('.',1)[0]}_quick_rows.csv", "text/csv")
			buf = io.BytesIO()
			with pd.ExcelWriter(buf, engine="openpyxl") as writer:
				df_q.to_excel(writer, index=False, sheet_name="Relevé")
			xlsx_bytes = buf.getvalue()
			_make_download_button(xlsx_bytes, "Télécharger Excel (normalisé)", f"{upload_quick.name.rsplit('.',1)[0]}_quick_rows.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
	else:
		st.info("Téléversez un PDF ci-dessus pour une extraction rapide.")

