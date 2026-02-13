import json
import os
import sqlite3
import secrets
import hashlib
from io import BytesIO
from datetime import date, datetime, timedelta
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, urlparse


BASE_DIR = Path(__file__).resolve().parent
STATIC_DIR = BASE_DIR / "static"
DATA_DIR = BASE_DIR / "data"
DB_PATH = DATA_DIR / "sprint_planner.db"
ADMIN_RESET_KEY = os.environ.get("PROSPRINT_ADMIN_KEY", "Cash")
RANGE_START = "06:30"
RANGE_END = "20:00"
SLOT_MINUTES = 30


def week_start_for(day_str: str | None) -> str:
    if day_str:
        selected = datetime.strptime(day_str, "%Y-%m-%d").date()
    else:
        selected = date.today()
    monday = selected - timedelta(days=selected.weekday())
    return monday.isoformat()


def get_db_connection() -> sqlite3.Connection:
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


def time_to_minutes(time_text: str) -> int:
    hour, minute = map(int, time_text.split(":"))
    return hour * 60 + minute


def hash_password(password: str, salt: str) -> str:
    return hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), salt.encode("utf-8"), 100000).hex()


def init_db() -> None:
    with get_db_connection() as conn:
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS cards (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                user_id INTEGER,
                title TEXT NOT NULL,
                category TEXT NOT NULL DEFAULT 'Geral',
                description TEXT DEFAULT '',
                scheduled_date TEXT NOT NULL,
                start_time TEXT NOT NULL,
                end_time TEXT NOT NULL,
                priority TEXT NOT NULL DEFAULT 'medium',
                color TEXT NOT NULL DEFAULT '#2869f7',
                status TEXT NOT NULL DEFAULT 'planned',
                is_replaced INTEGER NOT NULL DEFAULT 0,
                replaced_by_card_id INTEGER,
                created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
                completed_at TEXT
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS users (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT NOT NULL,
                email TEXT NOT NULL UNIQUE,
                password_hash TEXT NOT NULL,
                password_salt TEXT NOT NULL,
                created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS sessions (
                token TEXT PRIMARY KEY,
                user_id INTEGER NOT NULL,
                created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS task_replacements (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                user_id INTEGER NOT NULL,
                old_card_id INTEGER NOT NULL,
                new_card_id INTEGER NOT NULL,
                week_start TEXT NOT NULL,
                replaced_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
            )
            """
        )
        conn.execute(
            "CREATE INDEX IF NOT EXISTS idx_cards_date ON cards (scheduled_date)"
        )
        table_info = conn.execute("PRAGMA table_info(cards)").fetchall()
        existing_columns = {row[1] for row in table_info}
        if "priority" not in existing_columns:
            conn.execute(
                "ALTER TABLE cards ADD COLUMN priority TEXT NOT NULL DEFAULT 'medium'"
            )
        if "color" not in existing_columns:
            conn.execute(
                "ALTER TABLE cards ADD COLUMN color TEXT NOT NULL DEFAULT '#2869f7'"
            )
        if "category" not in existing_columns:
            conn.execute(
                "ALTER TABLE cards ADD COLUMN category TEXT NOT NULL DEFAULT 'Geral'"
            )
        if "user_id" not in existing_columns:
            conn.execute("ALTER TABLE cards ADD COLUMN user_id INTEGER")
        if "is_replaced" not in existing_columns:
            conn.execute("ALTER TABLE cards ADD COLUMN is_replaced INTEGER NOT NULL DEFAULT 0")
        if "replaced_by_card_id" not in existing_columns:
            conn.execute("ALTER TABLE cards ADD COLUMN replaced_by_card_id INTEGER")
        conn.execute(
            "CREATE INDEX IF NOT EXISTS idx_cards_user_date ON cards (user_id, scheduled_date)"
        )


def fetch_week_cards(user_id: int, week_start: str, category: str | None, name_filter: str | None) -> list[sqlite3.Row]:
    week_end = (datetime.strptime(week_start, "%Y-%m-%d").date() + timedelta(days=6)).isoformat()
    where_clauses = ["user_id = ?", "is_replaced = 0", "scheduled_date BETWEEN ? AND ?"]
    params: list[str | int] = [user_id, week_start, week_end]

    if category and category != "all":
        where_clauses.append("category = ?")
        params.append(category)

    if name_filter:
        where_clauses.append("LOWER(title) LIKE ?")
        params.append(f"%{name_filter.lower()}%")

    where_sql = " AND ".join(where_clauses)
    with get_db_connection() as conn:
        return conn.execute(
            f"""
            SELECT id, title, category, description, scheduled_date, start_time, end_time,
                   priority, color, status, created_at, completed_at
            FROM cards
            WHERE {where_sql}
            ORDER BY scheduled_date, start_time
            """,
            params,
        ).fetchall()


def build_xlsx(rows: list[sqlite3.Row]) -> bytes:
    try:
        from openpyxl import Workbook
    except ImportError as exc:
        raise RuntimeError(
            "Dependência ausente para XLSX. Instale com: pip install openpyxl"
        ) from exc

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Sprint"
    sheet.append(["Dia", "Início", "Fim", "Título", "Categoria", "Prioridade", "Status", "Descrição"])

    for row in rows:
        sheet.append(
            [
                row["scheduled_date"],
                row["start_time"],
                row["end_time"],
                row["title"],
                row["category"],
                row["priority"],
                "Concluída" if row["status"] == "done" else "Planejada",
                row["description"],
            ]
        )

    output = BytesIO()
    workbook.save(output)
    return output.getvalue()


def build_pdf(rows: list[sqlite3.Row]) -> bytes:
    try:
        from reportlab.lib.pagesizes import A4
        from reportlab.pdfgen import canvas
    except ImportError as exc:
        raise RuntimeError(
            "Dependência ausente para PDF. Instale com: pip install reportlab"
        ) from exc

    output = BytesIO()
    pdf = canvas.Canvas(output, pagesize=A4)
    width, height = A4
    y = height - 40

    pdf.setFont("Helvetica-Bold", 12)
    pdf.drawString(40, y, "Lista da Semana - ProSprint")
    y -= 26

    pdf.setFont("Helvetica", 9)
    for row in rows:
        line = (
            f"{row['scheduled_date']} {row['start_time']}-{row['end_time']} | "
            f"{row['title']} | Cat: {row['category']} | Pri: {row['priority']} | "
            f"Status: {'Concluída' if row['status'] == 'done' else 'Planejada'}"
        )
        if y < 40:
            pdf.showPage()
            pdf.setFont("Helvetica", 9)
            y = height - 40
        pdf.drawString(40, y, line[:140])
        y -= 14

    pdf.save()
    return output.getvalue()


class SprintHandler(BaseHTTPRequestHandler):
    protocol_version = "HTTP/1.1"

    def _send_json(self, payload: dict | list, status: int = 200) -> None:
        encoded = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(encoded)))
        self.end_headers()
        self.wfile.write(encoded)

    def _get_current_user(self) -> sqlite3.Row | None:
        cookie_header = self.headers.get("Cookie", "")
        token = None
        for chunk in cookie_header.split(";"):
            piece = chunk.strip()
            if piece.startswith("session_token="):
                token = piece.split("=", 1)[1]
                break
        if not token:
            return None

        with get_db_connection() as conn:
            return conn.execute(
                """
                SELECT u.id, u.name, u.email
                FROM sessions s
                JOIN users u ON u.id = s.user_id
                WHERE s.token = ?
                """,
                (token,),
            ).fetchone()

    def _send_file(self, file_path: Path, content_type: str) -> None:
        if not file_path.exists() or not file_path.is_file():
            self.send_error(404, "Arquivo não encontrado")
            return
        content = file_path.read_bytes()
        self.send_response(200)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(content)))
        self.end_headers()
        self.wfile.write(content)

    def _send_bytes(self, content: bytes, content_type: str, filename: str) -> None:
        self.send_response(200)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Disposition", f'attachment; filename="{filename}"')
        self.send_header("Content-Length", str(len(content)))
        self.end_headers()
        self.wfile.write(content)

    def _read_json_body(self) -> dict:
        length = int(self.headers.get("Content-Length", 0))
        body = self.rfile.read(length) if length > 0 else b"{}"
        return json.loads(body.decode("utf-8"))

    def do_GET(self) -> None:
        parsed = urlparse(self.path)

        if parsed.path == "/api/admin/users":
            admin_key = self.headers.get("X-Admin-Key", "")
            if admin_key != ADMIN_RESET_KEY:
                self._send_json({"error": "Chave admin inválida"}, status=401)
                return

            with get_db_connection() as conn:
                rows = conn.execute(
                    """
                    SELECT
                        u.id,
                        u.name,
                        u.email,
                        COUNT(c.id) AS total_tasks,
                        SUM(CASE WHEN c.status = 'done' THEN 1 ELSE 0 END) AS done_tasks,
                        SUM(CASE WHEN c.status = 'planned' THEN 1 ELSE 0 END) AS planned_tasks
                    FROM users u
                    LEFT JOIN cards c ON c.user_id = u.id
                    GROUP BY u.id, u.name, u.email
                    ORDER BY u.name
                    """
                ).fetchall()
            self._send_json({"users": [dict(row) for row in rows]})
            return

        if parsed.path == "/api/auth/me":
            user = self._get_current_user()
            if user is None:
                self._send_json({"authenticated": False}, status=401)
                return
            self._send_json({"authenticated": True, "user": dict(user)})
            return

        if parsed.path == "/":
            self._send_file(STATIC_DIR / "index.html", "text/html; charset=utf-8")
            return
        if parsed.path == "/app.js":
            self._send_file(STATIC_DIR / "app.js", "application/javascript; charset=utf-8")
            return
        if parsed.path == "/styles.css":
            self._send_file(STATIC_DIR / "styles.css", "text/css; charset=utf-8")
            return

        if parsed.path in ("/api/export/xlsx", "/api/export/pdf"):
            user = self._get_current_user()
            if user is None:
                self._send_json({"error": "Não autenticado"}, status=401)
                return
            query = parse_qs(parsed.query)
            week_start = week_start_for(query.get("weekStart", [None])[0])
            category = query.get("category", [None])[0]
            name_filter = query.get("name", [None])[0]
            rows = fetch_week_cards(user["id"], week_start, category, name_filter)

            try:
                if parsed.path.endswith("xlsx"):
                    content = build_xlsx(rows)
                    filename = f"sprint_{week_start}.xlsx"
                    self._send_bytes(
                        content,
                        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        filename,
                    )
                    return

                content = build_pdf(rows)
                filename = f"sprint_{week_start}.pdf"
                self._send_bytes(content, "application/pdf", filename)
                return
            except RuntimeError as exc:
                self._send_json({"error": str(exc)}, status=500)
                return

        if parsed.path == "/api/cards":
            user = self._get_current_user()
            if user is None:
                self._send_json({"error": "Não autenticado"}, status=401)
                return
            query = parse_qs(parsed.query)
            week_start = week_start_for(query.get("weekStart", [None])[0])
            category = query.get("category", [None])[0]
            name_filter = query.get("name", [None])[0]
            rows = fetch_week_cards(user["id"], week_start, category, name_filter)
            week_end = (
                datetime.strptime(week_start, "%Y-%m-%d").date() + timedelta(days=6)
            ).isoformat()
            self._send_json(
                {
                    "weekStart": week_start,
                    "weekEnd": week_end,
                    "cards": [dict(row) for row in rows],
                }
            )
            return

        if parsed.path == "/api/summary":
            user = self._get_current_user()
            if user is None:
                self._send_json({"error": "Não autenticado"}, status=401)
                return
            query = parse_qs(parsed.query)
            week_start = week_start_for(query.get("weekStart", [None])[0])
            week_end = (
                datetime.strptime(week_start, "%Y-%m-%d").date() + timedelta(days=6)
            ).isoformat()
            with get_db_connection() as conn:
                totals = conn.execute(
                    """
                    SELECT
                        COUNT(*) AS planned_total,
                        SUM(CASE WHEN status = 'done' THEN 1 ELSE 0 END) AS done_total
                    FROM cards
                    WHERE user_id = ? AND is_replaced = 0 AND scheduled_date BETWEEN ? AND ?
                    """,
                    (user["id"], week_start, week_end),
                ).fetchone()
                replacements = conn.execute(
                    """
                    SELECT COUNT(*) AS total
                    FROM task_replacements
                    WHERE user_id = ? AND week_start = ?
                    """,
                    (user["id"], week_start),
                ).fetchone()
            planned_total = totals["planned_total"] or 0
            done_total = totals["done_total"] or 0
            replacements_total = (replacements["total"] or 0) if replacements else 0
            pending_total = planned_total - done_total
            completion_rate = round((done_total / planned_total) * 100, 2) if planned_total else 0
            self._send_json(
                {
                    "weekStart": week_start,
                    "weekEnd": week_end,
                    "plannedTotal": planned_total,
                    "doneTotal": done_total,
                    "pendingTotal": pending_total,
                    "replacementsTotal": replacements_total,
                    "completionRate": completion_rate,
                    "allDone": planned_total > 0 and done_total == planned_total,
                }
            )
            return

        self.send_error(404, "Rota não encontrada")

    def do_POST(self) -> None:
        parsed = urlparse(self.path)

        if parsed.path.startswith("/api/cards/") and parsed.path.endswith("/replace"):
            user = self._get_current_user()
            if user is None:
                self._send_json({"error": "Não autenticado"}, status=401)
                return

            parts = parsed.path.strip("/").split("/")
            if len(parts) != 4 or parts[0] != "api" or parts[1] != "cards" or parts[3] != "replace":
                self.send_error(404, "Rota não encontrada")
                return

            try:
                old_card_id = int(parts[2])
                payload = self._read_json_body()
                title = str(payload.get("title", "")).strip()
                category = str(payload.get("category", "Geral")).strip() or "Geral"
                description = str(payload.get("description", "")).strip()
                scheduled_date = payload.get("scheduledDate")
                start_time = payload.get("startTime")
                end_time = payload.get("endTime")
                priority = payload.get("priority", "medium")
                color = payload.get("color", "#2869f7")

                if not title:
                    raise ValueError("Título é obrigatório")
                if not all([scheduled_date, start_time, end_time]):
                    raise ValueError("Dados de horário inválidos")
                datetime.strptime(scheduled_date, "%Y-%m-%d")
                datetime.strptime(start_time, "%H:%M")
                datetime.strptime(end_time, "%H:%M")
                if priority not in ("low", "medium", "high"):
                    raise ValueError("Prioridade inválida")
                if not isinstance(color, str) or not color.startswith("#") or len(color) != 7:
                    raise ValueError("Cor inválida")

                start_minutes = time_to_minutes(start_time)
                end_minutes = time_to_minutes(end_time)
                if start_minutes < time_to_minutes(RANGE_START) or end_minutes > time_to_minutes(RANGE_END):
                    raise ValueError("Horário fora do intervalo permitido")
                if end_minutes - start_minutes < SLOT_MINUTES:
                    raise ValueError("Intervalo mínimo é de 30 minutos")

                with get_db_connection() as conn:
                    old_card = conn.execute(
                        "SELECT id, scheduled_date FROM cards WHERE id = ? AND user_id = ? AND is_replaced = 0",
                        (old_card_id, user["id"]),
                    ).fetchone()
                    if old_card is None:
                        raise ValueError("Tarefa original não encontrada")

                    cursor = conn.execute(
                        """
                        INSERT INTO cards
                        (user_id, title, category, description, scheduled_date, start_time, end_time, priority, color, status)
                        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, 'planned')
                        """,
                        (
                            user["id"],
                            title,
                            category,
                            description,
                            scheduled_date,
                            start_time,
                            end_time,
                            priority,
                            color,
                        ),
                    )
                    new_card_id = cursor.lastrowid

                    conn.execute(
                        "UPDATE cards SET is_replaced = 1, replaced_by_card_id = ? WHERE id = ? AND user_id = ?",
                        (new_card_id, old_card_id, user["id"]),
                    )
                    conn.execute(
                        "INSERT INTO task_replacements (user_id, old_card_id, new_card_id, week_start) VALUES (?, ?, ?, ?)",
                        (user["id"], old_card_id, new_card_id, week_start_for(old_card["scheduled_date"])),
                    )

                    new_card = conn.execute(
                        """
                        SELECT id, title, category, description, scheduled_date, start_time, end_time,
                               priority, color, status, created_at, completed_at
                        FROM cards
                        WHERE id = ?
                        """,
                        (new_card_id,),
                    ).fetchone()
            except (ValueError, KeyError, json.JSONDecodeError) as exc:
                self._send_json({"error": str(exc)}, status=400)
                return

            self._send_json({"replaced": True, "newCard": dict(new_card)}, status=201)
            return

        if parsed.path == "/api/auth/register":
            try:
                payload = self._read_json_body()
                name = str(payload.get("name", "")).strip()
                email = str(payload.get("email", "")).strip().lower()
                password = str(payload.get("password", ""))
                if not name or not email or len(password) < 6:
                    raise ValueError("Dados inválidos para cadastro")

                salt = secrets.token_hex(16)
                pwd_hash = hash_password(password, salt)
                with get_db_connection() as conn:
                    existing_name = conn.execute(
                        "SELECT id FROM users WHERE LOWER(name) = LOWER(?)",
                        (name,),
                    ).fetchone()
                    if existing_name is not None:
                        raise ValueError("Nome já existente")
                    conn.execute(
                        "INSERT INTO users (name, email, password_hash, password_salt) VALUES (?, ?, ?, ?)",
                        (name, email, pwd_hash, salt),
                    )
            except sqlite3.IntegrityError:
                self._send_json({"error": "E-mail já cadastrado"}, status=400)
                return
            except (ValueError, json.JSONDecodeError) as exc:
                self._send_json({"error": str(exc)}, status=400)
                return

            self._send_json({"created": True}, status=201)
            return

        if parsed.path == "/api/auth/login":
            try:
                payload = self._read_json_body()
                email = str(payload.get("email", "")).strip().lower()
                password = str(payload.get("password", ""))
                with get_db_connection() as conn:
                    user = conn.execute(
                        "SELECT id, name, email, password_hash, password_salt FROM users WHERE email = ?",
                        (email,),
                    ).fetchone()
                    if user is None:
                        raise ValueError("Usuário ou senha inválidos")
                    if hash_password(password, user["password_salt"]) != user["password_hash"]:
                        raise ValueError("Usuário ou senha inválidos")

                    token = secrets.token_urlsafe(32)
                    conn.execute("INSERT INTO sessions (token, user_id) VALUES (?, ?)", (token, user["id"]))
            except (ValueError, json.JSONDecodeError) as exc:
                self._send_json({"error": str(exc)}, status=401)
                return

            body = json.dumps(
                {"authenticated": True, "user": {"id": user["id"], "name": user["name"], "email": user["email"]}},
                ensure_ascii=False,
            ).encode("utf-8")
            self.send_response(200)
            self.send_header("Content-Type", "application/json; charset=utf-8")
            self.send_header("Set-Cookie", f"session_token={token}; Path=/; HttpOnly; SameSite=Lax")
            self.send_header("Content-Length", str(len(body)))
            self.end_headers()
            self.wfile.write(body)
            return

        if parsed.path == "/api/auth/logout":
            cookie_header = self.headers.get("Cookie", "")
            token = None
            for chunk in cookie_header.split(";"):
                piece = chunk.strip()
                if piece.startswith("session_token="):
                    token = piece.split("=", 1)[1]
                    break
            with get_db_connection() as conn:
                if token:
                    conn.execute("DELETE FROM sessions WHERE token = ?", (token,))

            body = json.dumps({"loggedOut": True}, ensure_ascii=False).encode("utf-8")
            self.send_response(200)
            self.send_header("Content-Type", "application/json; charset=utf-8")
            self.send_header(
                "Set-Cookie",
                "session_token=; Path=/; HttpOnly; Max-Age=0; SameSite=Lax",
            )
            self.send_header("Content-Length", str(len(body)))
            self.end_headers()
            self.wfile.write(body)
            return

        if parsed.path == "/api/admin/reset-password":
            try:
                payload = self._read_json_body()
                admin_key = str(payload.get("adminKey", ""))
                user_name = str(payload.get("userName", "")).strip()
                new_password = str(payload.get("newPassword", ""))

                if admin_key != ADMIN_RESET_KEY:
                    raise ValueError("Chave admin inválida")
                if not user_name:
                    raise ValueError("Nome do usuário é obrigatório")
                if len(new_password) < 6:
                    raise ValueError("Nova senha deve ter no mínimo 6 caracteres")

                salt = secrets.token_hex(16)
                pwd_hash = hash_password(new_password, salt)

                with get_db_connection() as conn:
                    cursor = conn.execute(
                        "UPDATE users SET password_hash = ?, password_salt = ? WHERE LOWER(name) = LOWER(?)",
                        (pwd_hash, salt, user_name),
                    )
                    if cursor.rowcount == 0:
                        raise ValueError("Usuário não encontrado")

            except (ValueError, json.JSONDecodeError) as exc:
                self._send_json({"error": str(exc)}, status=400)
                return

            self._send_json({"updated": True})
            return

        if parsed.path != "/api/cards":
            self.send_error(404, "Rota não encontrada")
            return

        user = self._get_current_user()
        if user is None:
            self._send_json({"error": "Não autenticado"}, status=401)
            return

        try:
            payload = self._read_json_body()
            title = payload["title"].strip()
            scheduled_dates = payload.get("scheduledDates") or [payload["scheduledDate"]]
            start_time = payload["startTime"]
            end_time = payload["endTime"]
            description = (payload.get("description") or "").strip()
            category = (payload.get("category") or "Geral").strip()
            priority = payload.get("priority", "medium")
            color = payload.get("color", "#2869f7")

            for scheduled_date in scheduled_dates:
                datetime.strptime(scheduled_date, "%Y-%m-%d")
            datetime.strptime(start_time, "%H:%M")
            datetime.strptime(end_time, "%H:%M")

            if not title:
                raise ValueError("Título é obrigatório")
            if not category:
                raise ValueError("Categoria é obrigatória")
            if start_time >= end_time:
                raise ValueError("Hora final deve ser maior que a inicial")
            if priority not in ("low", "medium", "high"):
                raise ValueError("Prioridade inválida")
            if not isinstance(color, str) or not color.startswith("#") or len(color) != 7:
                raise ValueError("Cor inválida")

            with get_db_connection() as conn:
                created_ids: list[int] = []
                for scheduled_date in scheduled_dates:
                    cursor = conn.execute(
                        """
                        INSERT INTO cards
                        (user_id, title, category, description, scheduled_date, start_time, end_time, priority, color, status)
                        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, 'planned')
                        """,
                        (
                            user["id"],
                            title,
                            category,
                            description,
                            scheduled_date,
                            start_time,
                            end_time,
                            priority,
                            color,
                        ),
                    )
                    created_ids.append(cursor.lastrowid)
                placeholders = ",".join(["?"] * len(created_ids))
                rows = conn.execute(
                    f"""
                          SELECT id, title, category, description, scheduled_date, start_time, end_time,
                           priority, color, status, created_at, completed_at
                    FROM cards
                    WHERE id IN ({placeholders})
                    ORDER BY scheduled_date, start_time
                    """,
                    created_ids,
                ).fetchall()
        except (KeyError, ValueError, json.JSONDecodeError) as exc:
            self._send_json({"error": str(exc)}, status=400)
            return

        self._send_json({"created": [dict(row) for row in rows]}, status=201)

    def do_PATCH(self) -> None:
        parsed = urlparse(self.path)
        parts = parsed.path.strip("/").split("/")
        if len(parts) != 3 or parts[0] != "api" or parts[1] != "cards":
            self.send_error(404, "Rota não encontrada")
            return

        user = self._get_current_user()
        if user is None:
            self._send_json({"error": "Não autenticado"}, status=401)
            return

        try:
            card_id = int(parts[2])
            payload = self._read_json_body()
            update_fields: list[str] = []
            update_values: list = []

            if "status" in payload:
                status = payload["status"]
                if status not in ("planned", "done"):
                    raise ValueError("Status inválido")
                completed_at = datetime.utcnow().isoformat() if status == "done" else None
                update_fields.extend(["status = ?", "completed_at = ?"])
                update_values.extend([status, completed_at])

            if "title" in payload:
                title = str(payload["title"]).strip()
                if not title:
                    raise ValueError("Título é obrigatório")
                update_fields.append("title = ?")
                update_values.append(title)

            if "category" in payload:
                category = str(payload["category"]).strip()
                if not category:
                    raise ValueError("Categoria é obrigatória")
                update_fields.append("category = ?")
                update_values.append(category)

            if "description" in payload:
                description = str(payload["description"]).strip()
                update_fields.append("description = ?")
                update_values.append(description)

            if "priority" in payload:
                priority = payload["priority"]
                if priority not in ("low", "medium", "high"):
                    raise ValueError("Prioridade inválida")
                update_fields.append("priority = ?")
                update_values.append(priority)

            if "color" in payload:
                color = payload["color"]
                if not isinstance(color, str) or not color.startswith("#") or len(color) != 7:
                    raise ValueError("Cor inválida")
                update_fields.append("color = ?")
                update_values.append(color)

            if any(key in payload for key in ("scheduledDate", "startTime", "endTime")):
                scheduled_date = payload.get("scheduledDate")
                start_time = payload.get("startTime")
                end_time = payload.get("endTime")
                if not all([scheduled_date, start_time, end_time]):
                    raise ValueError("Para reagendar, informe scheduledDate, startTime e endTime")

                datetime.strptime(scheduled_date, "%Y-%m-%d")
                datetime.strptime(start_time, "%H:%M")
                datetime.strptime(end_time, "%H:%M")

                start_minutes = time_to_minutes(start_time)
                end_minutes = time_to_minutes(end_time)
                if start_minutes < time_to_minutes(RANGE_START) or end_minutes > time_to_minutes(RANGE_END):
                    raise ValueError("Horário fora do intervalo permitido")
                if end_minutes - start_minutes < SLOT_MINUTES:
                    raise ValueError("Intervalo mínimo é de 30 minutos")

                update_fields.extend([
                    "scheduled_date = ?",
                    "start_time = ?",
                    "end_time = ?",
                ])
                update_values.extend([scheduled_date, start_time, end_time])

            if not update_fields:
                raise ValueError("Nenhum campo válido para atualização")

            with get_db_connection() as conn:
                update_values.append(card_id)
                conn.execute(
                    f"UPDATE cards SET {', '.join(update_fields)} WHERE id = ? AND user_id = ?",
                    [*update_values, user["id"]],
                )
                row = conn.execute(
                    """
                                            SELECT id, title, category, description, scheduled_date, start_time, end_time,
                          priority, color, status,
                           created_at, completed_at
                    FROM cards
                    WHERE id = ? AND user_id = ?
                    """,
                    (card_id, user["id"]),
                ).fetchone()
                if row is None:
                    self._send_json({"error": "Cartão não encontrado"}, status=404)
                    return
        except (ValueError, KeyError, json.JSONDecodeError) as exc:
            self._send_json({"error": str(exc)}, status=400)
            return

        self._send_json(dict(row))

    def do_DELETE(self) -> None:
        parsed = urlparse(self.path)
        parts = parsed.path.strip("/").split("/")
        if len(parts) != 3 or parts[0] != "api" or parts[1] != "cards":
            self.send_error(404, "Rota não encontrada")
            return

        user = self._get_current_user()
        if user is None:
            self._send_json({"error": "Não autenticado"}, status=401)
            return

        try:
            card_id = int(parts[2])
            with get_db_connection() as conn:
                cursor = conn.execute("DELETE FROM cards WHERE id = ? AND user_id = ?", (card_id, user["id"]))
                if cursor.rowcount == 0:
                    self._send_json({"error": "Cartão não encontrado"}, status=404)
                    return
        except ValueError:
            self._send_json({"error": "ID inválido"}, status=400)
            return

        self._send_json({"deleted": True})


def run() -> None:
    init_db()
    port = int(os.environ.get("PORT", "8000"))
    server = ThreadingHTTPServer(("0.0.0.0", port), SprintHandler)
    print(f"ProSprint disponível em http://localhost:{port}")
    server.serve_forever()


if __name__ == "__main__":
    run()