import sqlite3
import json
import os
from datetime import datetime

DB_PATH = os.path.join(os.path.dirname(__file__), "..", "..", "data", "skillslab_v4.db")


def get_connection():
    os.makedirs(os.path.dirname(DB_PATH), exist_ok=True)
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


def init_db():
    conn = get_connection()
    cursor = conn.cursor()
    cursor.executescript("""
        CREATE TABLE IF NOT EXISTS groups (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT NOT NULL,
            description TEXT DEFAULT '',
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            source_xlsx_path TEXT DEFAULT ''
        );

        CREATE TABLE IF NOT EXISTS submissions (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            source_type TEXT NOT NULL,
            source_value TEXT NOT NULL,
            submitted_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            group_id INTEGER REFERENCES groups(id) ON DELETE SET NULL,

            completeness_score REAL,
            creativity_score REAL,
            design_score REAL,
            effectiveness_score REAL,
            total_score REAL,

            completeness_feedback TEXT,
            creativity_feedback TEXT,
            design_feedback TEXT,
            effectiveness_feedback TEXT,
            overall_feedback TEXT,

            transcript TEXT DEFAULT '',

            input_tokens INTEGER DEFAULT 0,
            output_tokens INTEGER DEFAULT 0,
            thinking_tokens INTEGER DEFAULT 0,
            total_cost REAL DEFAULT 0.0
        );

        CREATE TABLE IF NOT EXISTS entities (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            submission_id INTEGER NOT NULL,
            entity_type TEXT NOT NULL,
            entity_value TEXT NOT NULL,
            context TEXT,
            FOREIGN KEY (submission_id) REFERENCES submissions(id) ON DELETE CASCADE
        );
    """)
    _migrate_submission_columns(cursor)
    _migrate_group_columns(cursor)
    # Must come after migration — group_id column may not exist yet in legacy DBs.
    cursor.execute("CREATE INDEX IF NOT EXISTS idx_submissions_group ON submissions(group_id)")
    conn.commit()
    conn.close()


def _migrate_submission_columns(cursor):
    cursor.execute("PRAGMA table_info(submissions)")
    columns = {row[1] for row in cursor.fetchall()}
    for col, col_type, default in [
        ("transcript", "TEXT", "''"),
        ("input_tokens", "INTEGER", "0"),
        ("output_tokens", "INTEGER", "0"),
        ("thinking_tokens", "INTEGER", "0"),
        ("total_cost", "REAL", "0.0"),
        ("group_id", "INTEGER", "NULL"),
        ("team_name", "TEXT", "''"),
        ("problem_statement", "TEXT", "''"),
        ("written_statement", "TEXT", "''"),
        ("optional_poc_link", "TEXT", "''"),
        ("bucket", "TEXT", "''"),
        ("excel_row_index", "INTEGER", "NULL"),
    ]:
        if col not in columns:
            cursor.execute(f"ALTER TABLE submissions ADD COLUMN {col} {col_type} DEFAULT {default}")


def _migrate_group_columns(cursor):
    cursor.execute("PRAGMA table_info(groups)")
    columns = {row[1] for row in cursor.fetchall()}
    for col, col_type, default in [
        ("source_xlsx_path", "TEXT", "''"),
    ]:
        if col not in columns:
            cursor.execute(f"ALTER TABLE groups ADD COLUMN {col} {col_type} DEFAULT {default}")


def save_submission(
    source_type, source_value, scores, feedback, entities,
    cost=None, transcript="", group_id=None,
    team_name="", problem_statement="", written_statement="",
    optional_poc_link="", bucket="", excel_row_index=None,
):
    conn = get_connection()
    cursor = conn.cursor()

    cost = cost or {"input_tokens": 0, "output_tokens": 0, "thinking_tokens": 0, "total_cost": 0.0}

    cursor.execute("""
        INSERT INTO submissions (
            source_type, source_value, group_id,
            team_name, problem_statement, written_statement, optional_poc_link, bucket,
            excel_row_index,
            completeness_score, creativity_score, design_score, effectiveness_score, total_score,
            completeness_feedback, creativity_feedback, design_feedback, effectiveness_feedback, overall_feedback,
            transcript,
            input_tokens, output_tokens, thinking_tokens, total_cost
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    """, (
        source_type,
        source_value,
        group_id,
        team_name or "",
        problem_statement or "",
        written_statement or "",
        optional_poc_link or "",
        bucket or "",
        excel_row_index,
        scores["completeness"],
        scores["creativity"],
        scores["design"],
        scores["effectiveness"],
        scores["total"],
        feedback["completeness"],
        feedback["creativity"],
        feedback["design"],
        feedback["effectiveness"],
        feedback["overall"],
        transcript,
        cost["input_tokens"],
        cost["output_tokens"],
        cost["thinking_tokens"],
        cost["total_cost"],
    ))

    submission_id = cursor.lastrowid

    for entity in entities:
        cursor.execute("""
            INSERT INTO entities (submission_id, entity_type, entity_value, context)
            VALUES (?, ?, ?, ?)
        """, (submission_id, entity["type"], entity["value"], entity.get("context", "")))

    conn.commit()
    conn.close()
    return submission_id


def get_all_submissions():
    conn = get_connection()
    cursor = conn.cursor()
    cursor.execute("SELECT * FROM submissions ORDER BY submitted_at DESC")
    rows = cursor.fetchall()
    conn.close()
    return [dict(r) for r in rows]


def get_entities_for_submission(submission_id):
    conn = get_connection()
    cursor = conn.cursor()
    cursor.execute("SELECT * FROM entities WHERE submission_id = ?", (submission_id,))
    rows = cursor.fetchall()
    conn.close()
    return [dict(r) for r in rows]


def get_submission_by_id(submission_id):
    conn = get_connection()
    cursor = conn.cursor()
    cursor.execute("SELECT * FROM submissions WHERE id = ?", (submission_id,))
    row = cursor.fetchone()
    conn.close()
    return dict(row) if row else None


def create_group(name, description=""):
    conn = get_connection()
    cursor = conn.cursor()
    cursor.execute(
        "INSERT INTO groups (name, description) VALUES (?, ?)",
        (name, description or ""),
    )
    group_id = cursor.lastrowid
    conn.commit()
    conn.close()
    return group_id


def get_group_by_id(group_id):
    conn = get_connection()
    cursor = conn.cursor()
    cursor.execute("SELECT * FROM groups WHERE id = ?", (group_id,))
    row = cursor.fetchone()
    conn.close()
    return dict(row) if row else None


def get_all_groups_with_stats():
    """Return all groups with aggregate stats (submission count, avg score, total cost)."""
    conn = get_connection()
    cursor = conn.cursor()
    cursor.execute("""
        SELECT g.id, g.name, g.description, g.created_at,
               COUNT(s.id) AS submission_count,
               COALESCE(AVG(s.total_score), 0) AS avg_total_score,
               COALESCE(SUM(s.total_cost), 0) AS total_cost,
               COALESCE(SUM(s.input_tokens), 0) AS input_tokens,
               COALESCE(SUM(s.output_tokens), 0) AS output_tokens,
               COALESCE(SUM(s.thinking_tokens), 0) AS thinking_tokens
        FROM groups g
        LEFT JOIN submissions s ON s.group_id = g.id
        GROUP BY g.id
        ORDER BY g.created_at DESC
    """)
    rows = cursor.fetchall()
    conn.close()
    return [dict(r) for r in rows]


def get_submissions_for_group(group_id):
    conn = get_connection()
    cursor = conn.cursor()
    cursor.execute(
        "SELECT * FROM submissions WHERE group_id = ? ORDER BY submitted_at DESC",
        (group_id,),
    )
    rows = cursor.fetchall()
    conn.close()
    return [dict(r) for r in rows]


def delete_group(group_id):
    """Delete a group. Submissions' group_id is set to NULL by FK (ON DELETE SET NULL)."""
    conn = get_connection()
    cursor = conn.cursor()
    # Ensure FK enforcement (off by default in sqlite) so ON DELETE SET NULL fires.
    cursor.execute("PRAGMA foreign_keys = ON")
    cursor.execute("UPDATE submissions SET group_id = NULL WHERE group_id = ?", (group_id,))
    # Clean up stored source xlsx if present
    cursor.execute("SELECT source_xlsx_path FROM groups WHERE id = ?", (group_id,))
    row = cursor.fetchone()
    if row and row[0] and os.path.exists(row[0]):
        try:
            os.remove(row[0])
        except Exception:
            pass
    cursor.execute("DELETE FROM groups WHERE id = ?", (group_id,))
    conn.commit()
    conn.close()


def set_group_source_xlsx_path(group_id, path):
    conn = get_connection()
    cursor = conn.cursor()
    cursor.execute("UPDATE groups SET source_xlsx_path = ? WHERE id = ?", (path or "", group_id))
    conn.commit()
    conn.close()


def get_group_source_xlsx_path(group_id):
    conn = get_connection()
    cursor = conn.cursor()
    cursor.execute("SELECT source_xlsx_path FROM groups WHERE id = ?", (group_id,))
    row = cursor.fetchone()
    conn.close()
    return (row[0] if row and row[0] else None)
