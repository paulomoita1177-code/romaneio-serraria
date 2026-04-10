import io
import hashlib
import sqlite3
import os
from functools import wraps


def classificar_tipo(esp, lar):
    """Determina o tipo de madeira a partir de espessura e largura (em cm)."""
    try:
        esp = float(esp or 0)
        lar = float(lar or 0)
    except (TypeError, ValueError):
        return ''
    if esp <= 0 or lar <= 0:
        return ''
    if esp > 12 and lar > 12:
        return 'Bloco Quadrado'
    if esp > 7 and lar > 20:
        return 'Pranchão'
    if 4 <= esp <= 7 and lar > 20:
        return 'Prancha'
    if esp >= 4 and 11 <= lar <= 20:
        return 'Viga'
    if 4 <= esp <= 11 and 8 <= lar <= 10.9:
        return 'Vigota'
    if 4 <= esp <= 8 and 4 <= lar <= 7.9:
        return 'Caibro'
    if 2 <= esp <= 2.5 and lar in (15, 23, 30):
        return 'Taipá'
    if 2 <= esp <= 3.9 and lar < 10:
        return 'Sarrafo'
    if 1 <= esp <= 3.9 and lar > 10:
        return 'Tábua'
    if esp < 2 and lar <= 10:
        return 'Ripa'
    return ''

from datetime import datetime

from flask import (
    Flask, request, session, redirect, url_for,
    render_template, jsonify, send_file
)

# ---------------------------------------------------------------------------
# Config
# ---------------------------------------------------------------------------
app = Flask(__name__)
app.secret_key = os.environ.get('SECRET_KEY', 'dev-insecure-key-change-in-prod')
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
XLSX_PATH = os.path.join(BASE_DIR, 'ROMANEIO MADEIRA SERRADA.xlsx')
DATABASE_URL = os.environ.get('DATABASE_URL', '')  # PostgreSQL in prod, fallback to SQLite
USE_POSTGRES = bool(DATABASE_URL)
DB_PATH = os.path.join(BASE_DIR, 'dados.db')  # only used if no DATABASE_URL

COMPRIMENTOS = [100, 150, 200, 250, 300, 350, 400, 450, 500,
                550, 600, 650, 700, 750, 800, 850, 900, 950]

# ---------------------------------------------------------------------------
# DB helpers
# ---------------------------------------------------------------------------

def get_db():
    if USE_POSTGRES:
        import psycopg2
        import psycopg2.extras
        conn = psycopg2.connect(DATABASE_URL)
        conn.autocommit = False
        return conn
    else:
        conn = sqlite3.connect(DB_PATH)
        conn.row_factory = sqlite3.Row
        conn.execute("PRAGMA foreign_keys = ON")
        return conn


def fetchall(cursor):
    """Return list of dicts from cursor (works for both sqlite3 and psycopg2)."""
    cols = [d[0] for d in cursor.description]
    return [dict(zip(cols, row)) for row in cursor.fetchall()]


def fetchone(cursor):
    """Return single dict or None."""
    cols = [d[0] for d in cursor.description]
    row = cursor.fetchone()
    return dict(zip(cols, row)) if row else None


def P(s):
    """Convert ? placeholders to %s for PostgreSQL."""
    if USE_POSTGRES:
        return s.replace('?', '%s')
    return s


def col_id():
    return 'SERIAL PRIMARY KEY' if USE_POSTGRES else 'INTEGER PRIMARY KEY AUTOINCREMENT'


def column_exists(conn, table, column):
    c = conn.cursor()
    if USE_POSTGRES:
        c.execute("""
            SELECT COUNT(*) FROM information_schema.columns
            WHERE table_name=%s AND column_name=%s
        """, (table, column))
        return c.fetchone()[0] > 0
    else:
        cols = [r[1] for r in c.execute(f"PRAGMA table_info({table})").fetchall()]
        return column in cols


def init_db():
    conn = get_db()
    c = conn.cursor()

    c.execute(f"""
        CREATE TABLE IF NOT EXISTS usuarios (
            id {col_id()},
            nome TEXT NOT NULL,
            login TEXT NOT NULL UNIQUE,
            senha TEXT NOT NULL,
            perfil TEXT NOT NULL DEFAULT 'operador'
        )
    """)

    c.execute(f"""
        CREATE TABLE IF NOT EXISTS empresas (
            id {col_id()},
            nome TEXT NOT NULL UNIQUE,
            cnpj TEXT,
            ins_est TEXT
        )
    """)

    c.execute(f"""
        CREATE TABLE IF NOT EXISTS clientes (
            id {col_id()},
            nome TEXT NOT NULL,
            cnpj TEXT,
            ins_est TEXT,
            fone TEXT
        )
    """)

    c.execute(f"""
        CREATE TABLE IF NOT EXISTS especies (
            id {col_id()},
            nome TEXT NOT NULL UNIQUE
        )
    """)

    c.execute(f"""
        CREATE TABLE IF NOT EXISTS romaneios (
            id {col_id()},
            num_rom INTEGER,
            empresa_id INTEGER,
            cliente_id INTEGER,
            nfe TEXT,
            gf TEXT,
            data_embarque TEXT,
            embarque_desembarque TEXT,
            tipo TEXT,
            criado_em TEXT,
            FOREIGN KEY (empresa_id) REFERENCES empresas(id),
            FOREIGN KEY (cliente_id) REFERENCES clientes(id)
        )
    """)

    c.execute(f"""
        CREATE TABLE IF NOT EXISTS rom_serrada_items (
            id {col_id()},
            romaneio_id INTEGER,
            especie TEXT,
            pacote INTEGER,
            espessura REAL,
            largura REAL,
            tipo_item TEXT,
            c100 INTEGER DEFAULT 0,  c150 INTEGER DEFAULT 0,
            c200 INTEGER DEFAULT 0,  c250 INTEGER DEFAULT 0,
            c300 INTEGER DEFAULT 0,  c350 INTEGER DEFAULT 0,
            c400 INTEGER DEFAULT 0,  c450 INTEGER DEFAULT 0,
            c500 INTEGER DEFAULT 0,  c550 INTEGER DEFAULT 0,
            c600 INTEGER DEFAULT 0,  c650 INTEGER DEFAULT 0,
            c700 INTEGER DEFAULT 0,  c750 INTEGER DEFAULT 0,
            c800 INTEGER DEFAULT 0,  c850 INTEGER DEFAULT 0,
            c900 INTEGER DEFAULT 0,  c950 INTEGER DEFAULT 0,
            pecas INTEGER DEFAULT 0,
            ml REAL DEFAULT 0,
            m3 REAL DEFAULT 0,
            FOREIGN KEY (romaneio_id) REFERENCES romaneios(id)
        )
    """)

    c.execute(f"""
        CREATE TABLE IF NOT EXISTS rom_aberta_items (
            id {col_id()},
            romaneio_id INTEGER,
            especie TEXT,
            pacote INTEGER,
            espessura REAL,
            comprimento REAL,
            largura REAL,
            tipo_item TEXT DEFAULT '',
            m3 REAL DEFAULT 0,
            FOREIGN KEY (romaneio_id) REFERENCES romaneios(id)
        )
    """)

    # Migrate: add tipo_item if not exists
    if not column_exists(conn, 'rom_aberta_items', 'tipo_item'):
        c.execute("ALTER TABLE rom_aberta_items ADD COLUMN tipo_item TEXT DEFAULT ''")

    # Recalculate tipo_item for all existing serrada items
    c.execute(P("SELECT id, espessura, largura FROM rom_serrada_items WHERE tipo_item='' OR tipo_item IS NULL"))
    rows = fetchall(c)
    for row in rows:
        tipo = classificar_tipo(row['espessura'], row['largura'])
        if tipo:
            cu = conn.cursor()
            cu.execute(P("UPDATE rom_serrada_items SET tipo_item=? WHERE id=?"), (tipo, row['id']))

    # Recalculate tipo_item for all existing aberta items
    c.execute(P("SELECT id, espessura, largura FROM rom_aberta_items WHERE tipo_item='' OR tipo_item IS NULL"))
    rows2 = fetchall(c)
    for row in rows2:
        tipo = classificar_tipo(row['espessura'], row['largura'])
        if tipo:
            cu = conn.cursor()
            cu.execute(P("UPDATE rom_aberta_items SET tipo_item=? WHERE id=?"), (tipo, row['id']))

    # Default admin
    c.execute("SELECT COUNT(*) FROM usuarios")
    result = c.fetchone()
    count = result[0] if result else 0
    if count == 0:
        senha_hash = hashlib.sha256('admin123'.encode()).hexdigest()
        if USE_POSTGRES:
            c.execute(
                "INSERT INTO usuarios (nome, login, senha, perfil) VALUES (%s, %s, %s, %s)",
                ('Administrador', 'admin', senha_hash, 'admin')
            )
        else:
            c.execute(
                "INSERT INTO usuarios (nome, login, senha, perfil) VALUES (?, ?, ?, ?)",
                ('Administrador', 'admin', senha_hash, 'admin')
            )

    conn.commit()
    conn.close()

# ---------------------------------------------------------------------------
# Auth helpers
# ---------------------------------------------------------------------------

def hash_senha(senha: str) -> str:
    return hashlib.sha256(senha.encode()).hexdigest()


def login_required(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        if 'usuario_id' not in session:
            if request.is_json or request.path.startswith('/api/'):
                return jsonify({'erro': 'Não autenticado'}), 401
            return redirect(url_for('login'))
        return f(*args, **kwargs)
    return decorated


def admin_required(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        if session.get('perfil') != 'admin':
            return jsonify({'erro': 'Acesso negado'}), 403
        return f(*args, **kwargs)
    return decorated

# ---------------------------------------------------------------------------
# Auth routes
# ---------------------------------------------------------------------------

@app.route('/')
@login_required
def index():
    usuario = {
        'id': session['usuario_id'],
        'nome': session['nome'],
        'login': session['login'],
        'perfil': session['perfil'],
    }
    return render_template('index.html', usuario=usuario)


@app.route('/login', methods=['GET', 'POST'])
def login():
    if request.method == 'POST':
        login_val = request.form.get('login', '').strip()
        senha_val = request.form.get('senha', '')
        senha_hash = hash_senha(senha_val)

        conn = get_db()
        c = conn.cursor()
        c.execute(
            P("SELECT * FROM usuarios WHERE login = ? AND senha = ?"),
            (login_val, senha_hash)
        )
        usuario = fetchone(c)
        conn.close()

        if usuario:
            session['usuario_id'] = usuario['id']
            session['nome'] = usuario['nome']
            session['login'] = usuario['login']
            session['perfil'] = usuario['perfil']
            return redirect(url_for('index'))
        else:
            return jsonify({'erro': 'Login ou senha inválidos'}), 401

    # GET /login — render main page (login screen shown by JS when usuario=None)
    return render_template('index.html', usuario=None)


@app.route('/logout')
def logout():
    session.clear()
    return redirect(url_for('login'))

# ---------------------------------------------------------------------------
# Empresas
# ---------------------------------------------------------------------------

@app.route('/api/empresas', methods=['GET'])
@login_required
def listar_empresas():
    conn = get_db()
    c = conn.cursor()
    c.execute("SELECT * FROM empresas ORDER BY nome")
    rows = fetchall(c)
    conn.close()
    return jsonify(rows)


@app.route('/api/empresas', methods=['POST'])
@login_required
def criar_empresa():
    data = request.get_json(force=True)
    nome = data.get('nome', '').strip()
    if not nome:
        return jsonify({'erro': 'Nome é obrigatório'}), 400
    cnpj = data.get('cnpj', '')
    ins_est = data.get('ins_est', '')
    try:
        conn = get_db()
        c = conn.cursor()
        if USE_POSTGRES:
            c.execute(
                "INSERT INTO empresas (nome, cnpj, ins_est) VALUES (%s, %s, %s) RETURNING id",
                (nome, cnpj, ins_est)
            )
            new_id = c.fetchone()[0]
        else:
            c.execute(
                "INSERT INTO empresas (nome, cnpj, ins_est) VALUES (?, ?, ?)",
                (nome, cnpj, ins_est)
            )
            new_id = c.lastrowid
        conn.commit()
        c2 = conn.cursor()
        c2.execute(P("SELECT * FROM empresas WHERE id = ?"), (new_id,))
        row = fetchone(c2)
        conn.close()
        return jsonify(row), 201
    except Exception as e:
        if 'unique' in str(e).lower() or 'UNIQUE' in str(e):
            return jsonify({'erro': 'Empresa já existe'}), 409
        return jsonify({'erro': str(e)}), 500


@app.route('/api/empresas/<int:eid>', methods=['PUT'])
@login_required
def atualizar_empresa(eid):
    data = request.get_json(force=True)
    nome = data.get('nome', '').strip()
    if not nome:
        return jsonify({'erro': 'Nome é obrigatório'}), 400
    cnpj = data.get('cnpj', '')
    ins_est = data.get('ins_est', '')
    conn = get_db()
    c = conn.cursor()
    c.execute(
        P("UPDATE empresas SET nome=?, cnpj=?, ins_est=? WHERE id=?"),
        (nome, cnpj, ins_est, eid)
    )
    conn.commit()
    c2 = conn.cursor()
    c2.execute(P("SELECT * FROM empresas WHERE id = ?"), (eid,))
    row = fetchone(c2)
    conn.close()
    if not row:
        return jsonify({'erro': 'Não encontrado'}), 404
    return jsonify(row)


@app.route('/api/empresas/<int:eid>', methods=['DELETE'])
@login_required
def deletar_empresa(eid):
    conn = get_db()
    c = conn.cursor()
    c.execute(P("DELETE FROM empresas WHERE id = ?"), (eid,))
    conn.commit()
    conn.close()
    return jsonify({'ok': True})

# ---------------------------------------------------------------------------
# Clientes
# ---------------------------------------------------------------------------

@app.route('/api/clientes', methods=['GET'])
@login_required
def listar_clientes():
    conn = get_db()
    c = conn.cursor()
    c.execute("SELECT * FROM clientes ORDER BY nome")
    rows = fetchall(c)
    conn.close()
    return jsonify(rows)


@app.route('/api/clientes', methods=['POST'])
@login_required
def criar_cliente():
    data = request.get_json(force=True)
    nome = data.get('nome', '').strip()
    if not nome:
        return jsonify({'erro': 'Nome é obrigatório'}), 400
    cnpj = data.get('cnpj', '')
    ins_est = data.get('ins_est', '')
    fone = data.get('fone', '')
    conn = get_db()
    c = conn.cursor()
    if USE_POSTGRES:
        c.execute(
            "INSERT INTO clientes (nome, cnpj, ins_est, fone) VALUES (%s, %s, %s, %s) RETURNING id",
            (nome, cnpj, ins_est, fone)
        )
        new_id = c.fetchone()[0]
    else:
        c.execute(
            "INSERT INTO clientes (nome, cnpj, ins_est, fone) VALUES (?, ?, ?, ?)",
            (nome, cnpj, ins_est, fone)
        )
        new_id = c.lastrowid
    conn.commit()
    c2 = conn.cursor()
    c2.execute(P("SELECT * FROM clientes WHERE id = ?"), (new_id,))
    row = fetchone(c2)
    conn.close()
    return jsonify(row), 201


@app.route('/api/clientes/<int:cid>', methods=['PUT'])
@login_required
def atualizar_cliente(cid):
    data = request.get_json(force=True)
    nome = data.get('nome', '').strip()
    if not nome:
        return jsonify({'erro': 'Nome é obrigatório'}), 400
    cnpj = data.get('cnpj', '')
    ins_est = data.get('ins_est', '')
    fone = data.get('fone', '')
    conn = get_db()
    c = conn.cursor()
    c.execute(
        P("UPDATE clientes SET nome=?, cnpj=?, ins_est=?, fone=? WHERE id=?"),
        (nome, cnpj, ins_est, fone, cid)
    )
    conn.commit()
    c2 = conn.cursor()
    c2.execute(P("SELECT * FROM clientes WHERE id = ?"), (cid,))
    row = fetchone(c2)
    conn.close()
    if not row:
        return jsonify({'erro': 'Não encontrado'}), 404
    return jsonify(row)


@app.route('/api/clientes/<int:cid>', methods=['DELETE'])
@login_required
def deletar_cliente(cid):
    conn = get_db()
    c = conn.cursor()
    c.execute(P("DELETE FROM clientes WHERE id = ?"), (cid,))
    conn.commit()
    conn.close()
    return jsonify({'ok': True})

# ---------------------------------------------------------------------------
# Espécies
# ---------------------------------------------------------------------------

@app.route('/api/especies', methods=['GET'])
@login_required
def listar_especies():
    conn = get_db()
    c = conn.cursor()
    c.execute("SELECT * FROM especies ORDER BY nome")
    rows = fetchall(c)
    conn.close()
    return jsonify(rows)


@app.route('/api/especies', methods=['POST'])
@login_required
def criar_especie():
    data = request.get_json(force=True)
    nome = data.get('nome', '').strip()
    if not nome:
        return jsonify({'erro': 'Nome é obrigatório'}), 400
    try:
        conn = get_db()
        c = conn.cursor()
        if USE_POSTGRES:
            c.execute("INSERT INTO especies (nome) VALUES (%s) RETURNING id", (nome,))
            new_id = c.fetchone()[0]
        else:
            c.execute("INSERT INTO especies (nome) VALUES (?)", (nome,))
            new_id = c.lastrowid
        conn.commit()
        c2 = conn.cursor()
        c2.execute(P("SELECT * FROM especies WHERE id = ?"), (new_id,))
        row = fetchone(c2)
        conn.close()
        return jsonify(row), 201
    except Exception as e:
        if 'unique' in str(e).lower() or 'UNIQUE' in str(e):
            return jsonify({'erro': 'Espécie já existe'}), 409
        return jsonify({'erro': str(e)}), 500


@app.route('/api/especies/<int:eid>', methods=['PUT'])
@login_required
def atualizar_especie(eid):
    data = request.get_json(force=True)
    nome = data.get('nome', '').strip()
    if not nome:
        return jsonify({'erro': 'Nome é obrigatório'}), 400
    try:
        conn = get_db()
        c = conn.cursor()
        c.execute(P("UPDATE especies SET nome=? WHERE id=?"), (nome, eid))
        conn.commit()
        c2 = conn.cursor()
        c2.execute(P("SELECT * FROM especies WHERE id = ?"), (eid,))
        row = fetchone(c2)
        conn.close()
        if not row:
            return jsonify({'erro': 'Não encontrado'}), 404
        return jsonify(row)
    except Exception as e:
        if 'unique' in str(e).lower() or 'UNIQUE' in str(e):
            return jsonify({'erro': 'Espécie já existe'}), 409
        return jsonify({'erro': str(e)}), 500


@app.route('/api/especies/<int:eid>', methods=['DELETE'])
@login_required
def deletar_especie(eid):
    conn = get_db()
    c = conn.cursor()
    c.execute(P("DELETE FROM especies WHERE id = ?"), (eid,))
    conn.commit()
    conn.close()
    return jsonify({'ok': True})

# ---------------------------------------------------------------------------
# Usuários (admin only)
# ---------------------------------------------------------------------------

@app.route('/api/usuarios', methods=['GET'])
@login_required
@admin_required
def listar_usuarios():
    conn = get_db()
    c = conn.cursor()
    c.execute("SELECT id, nome, login, perfil FROM usuarios ORDER BY nome")
    rows = fetchall(c)
    conn.close()
    return jsonify(rows)


@app.route('/api/usuarios', methods=['POST'])
@login_required
@admin_required
def criar_usuario():
    data = request.get_json(force=True)
    nome = data.get('nome', '').strip()
    login_val = data.get('login', '').strip()
    senha_val = data.get('senha', '')
    perfil = data.get('perfil', 'operador')
    if not nome or not login_val or not senha_val:
        return jsonify({'erro': 'nome, login e senha são obrigatórios'}), 400
    try:
        conn = get_db()
        c = conn.cursor()
        if USE_POSTGRES:
            c.execute(
                "INSERT INTO usuarios (nome, login, senha, perfil) VALUES (%s, %s, %s, %s) RETURNING id",
                (nome, login_val, hash_senha(senha_val), perfil)
            )
            new_id = c.fetchone()[0]
        else:
            c.execute(
                "INSERT INTO usuarios (nome, login, senha, perfil) VALUES (?, ?, ?, ?)",
                (nome, login_val, hash_senha(senha_val), perfil)
            )
            new_id = c.lastrowid
        conn.commit()
        c2 = conn.cursor()
        c2.execute(P("SELECT id, nome, login, perfil FROM usuarios WHERE id = ?"), (new_id,))
        row = fetchone(c2)
        conn.close()
        return jsonify(row), 201
    except Exception as e:
        if 'unique' in str(e).lower() or 'UNIQUE' in str(e):
            return jsonify({'erro': 'Login já existe'}), 409
        return jsonify({'erro': str(e)}), 500


@app.route('/api/usuarios/<int:uid>', methods=['PUT'])
@login_required
@admin_required
def atualizar_usuario(uid):
    data = request.get_json(force=True)
    nome = data.get('nome', '').strip()
    login_val = data.get('login', '').strip()
    perfil = data.get('perfil', 'operador')
    if not nome or not login_val:
        return jsonify({'erro': 'nome e login são obrigatórios'}), 400
    senha_val = data.get('senha', '')
    try:
        conn = get_db()
        c = conn.cursor()
        if senha_val:
            c.execute(
                P("UPDATE usuarios SET nome=?, login=?, senha=?, perfil=? WHERE id=?"),
                (nome, login_val, hash_senha(senha_val), perfil, uid)
            )
        else:
            c.execute(
                P("UPDATE usuarios SET nome=?, login=?, perfil=? WHERE id=?"),
                (nome, login_val, perfil, uid)
            )
        conn.commit()
        c2 = conn.cursor()
        c2.execute(P("SELECT id, nome, login, perfil FROM usuarios WHERE id = ?"), (uid,))
        row = fetchone(c2)
        conn.close()
        if not row:
            return jsonify({'erro': 'Não encontrado'}), 404
        return jsonify(row)
    except Exception as e:
        if 'unique' in str(e).lower() or 'UNIQUE' in str(e):
            return jsonify({'erro': 'Login já existe'}), 409
        return jsonify({'erro': str(e)}), 500


@app.route('/api/usuarios/<int:uid>', methods=['DELETE'])
@login_required
@admin_required
def deletar_usuario(uid):
    if uid == session.get('usuario_id'):
        return jsonify({'erro': 'Não é possível excluir o próprio usuário'}), 400
    conn = get_db()
    c = conn.cursor()
    c.execute(P("DELETE FROM usuarios WHERE id = ?"), (uid,))
    conn.commit()
    conn.close()
    return jsonify({'ok': True})

# ---------------------------------------------------------------------------
# Romaneios
# ---------------------------------------------------------------------------

def _col(c: int) -> str:
    return f'c{c}'


def _build_serrada_item(row) -> dict:
    d = dict(row)
    d['comprimentos'] = {str(c): d.pop(_col(c), 0) for c in COMPRIMENTOS}
    return d


@app.route('/api/romaneios', methods=['GET'])
@login_required
def listar_romaneios():
    tipo = request.args.get('tipo', 'serrada')
    conn = get_db()
    c = conn.cursor()
    c.execute(P("""
        SELECT r.*,
               e.nome AS empresa_nome,
               cl.nome AS cliente_nome
        FROM romaneios r
        LEFT JOIN empresas e ON r.empresa_id = e.id
        LEFT JOIN clientes cl ON r.cliente_id = cl.id
        WHERE r.tipo = ?
        ORDER BY r.num_rom DESC
    """), (tipo,))
    rows = fetchall(c)

    result = []
    for d in rows:
        c2 = conn.cursor()
        if tipo == 'serrada':
            c2.execute(P("""
                SELECT COALESCE(SUM(pecas),0) AS total_pecas,
                       COALESCE(SUM(m3),0) AS total_m3
                FROM rom_serrada_items WHERE romaneio_id = ?
            """), (d['id'],))
        else:
            c2.execute(P("""
                SELECT COUNT(*) AS total_pecas,
                       COALESCE(SUM(m3),0) AS total_m3
                FROM rom_aberta_items WHERE romaneio_id = ?
            """), (d['id'],))
        totals = fetchone(c2)
        d['total_pecas'] = totals['total_pecas'] if totals else 0
        d['total_m3'] = totals['total_m3'] if totals else 0
        result.append(d)

    conn.close()
    return jsonify(result)


@app.route('/api/romaneios/<int:rid>', methods=['GET'])
@login_required
def obter_romaneio(rid):
    conn = get_db()
    c = conn.cursor()
    c.execute(P("""
        SELECT r.*,
               e.nome AS empresa_nome, e.cnpj AS empresa_cnpj, e.ins_est AS empresa_ins_est,
               cl.nome AS cliente_nome, cl.cnpj AS cliente_cnpj, cl.ins_est AS cliente_ins_est
        FROM romaneios r
        LEFT JOIN empresas e ON r.empresa_id = e.id
        LEFT JOIN clientes cl ON r.cliente_id = cl.id
        WHERE r.id = ?
    """), (rid,))
    row = fetchone(c)
    if not row:
        conn.close()
        return jsonify({'erro': 'Não encontrado'}), 404

    d = dict(row)
    tipo = d['tipo']

    c2 = conn.cursor()
    if tipo == 'serrada':
        c2.execute(
            P("SELECT * FROM rom_serrada_items WHERE romaneio_id = ? ORDER BY pacote"),
            (rid,)
        )
        items_rows = fetchall(c2)
        d['items'] = [_build_serrada_item(r) for r in items_rows]
    else:
        c2.execute(
            P("SELECT * FROM rom_aberta_items WHERE romaneio_id = ? ORDER BY pacote"),
            (rid,)
        )
        items_rows = fetchall(c2)
        d['items'] = items_rows

    conn.close()
    return jsonify(d)


@app.route('/api/romaneios', methods=['POST'])
@login_required
def criar_romaneio():
    data = request.get_json(force=True)
    empresa_id = data.get('empresa_id')
    cliente_id = data.get('cliente_id')
    nfe = data.get('nfe', '')
    gf = data.get('gf', '')
    data_embarque = data.get('data_embarque', '')
    embarque_desembarque = data.get('embarque_desembarque', '')
    tipo = data.get('tipo', 'serrada')
    items = data.get('items', [])
    criado_em = datetime.now().strftime('%Y-%m-%d %H:%M:%S')

    conn = get_db()
    c = conn.cursor()
    c.execute(P("SELECT MAX(num_rom) FROM romaneios WHERE tipo = ?"), (tipo,))
    max_row = c.fetchone()
    num_rom = (max_row[0] or 0) + 1

    if USE_POSTGRES:
        c.execute("""
            INSERT INTO romaneios (num_rom, empresa_id, cliente_id, nfe, gf,
                                   data_embarque, embarque_desembarque, tipo, criado_em)
            VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s) RETURNING id
        """, (num_rom, empresa_id, cliente_id, nfe, gf,
              data_embarque, embarque_desembarque, tipo, criado_em))
        rom_id = c.fetchone()[0]
    else:
        c.execute("""
            INSERT INTO romaneios (num_rom, empresa_id, cliente_id, nfe, gf,
                                   data_embarque, embarque_desembarque, tipo, criado_em)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
        """, (num_rom, empresa_id, cliente_id, nfe, gf,
              data_embarque, embarque_desembarque, tipo, criado_em))
        rom_id = c.lastrowid

    _insert_items(conn, rom_id, tipo, items)

    conn.commit()
    conn.close()
    return jsonify({'id': rom_id, 'num_rom': num_rom}), 201


@app.route('/api/romaneios/<int:rid>', methods=['PUT'])
@login_required
def atualizar_romaneio(rid):
    data = request.get_json(force=True)
    empresa_id = data.get('empresa_id')
    cliente_id = data.get('cliente_id')
    nfe = data.get('nfe', '')
    gf = data.get('gf', '')
    data_embarque = data.get('data_embarque', '')
    embarque_desembarque = data.get('embarque_desembarque', '')
    items = data.get('items', [])

    conn = get_db()
    c = conn.cursor()
    c.execute(P("SELECT tipo FROM romaneios WHERE id = ?"), (rid,))
    row = fetchone(c)
    if not row:
        conn.close()
        return jsonify({'erro': 'Não encontrado'}), 404
    tipo = row['tipo']

    c2 = conn.cursor()
    c2.execute(P("""
        UPDATE romaneios
        SET empresa_id=?, cliente_id=?, nfe=?, gf=?, data_embarque=?, embarque_desembarque=?
        WHERE id=?
    """), (empresa_id, cliente_id, nfe, gf, data_embarque, embarque_desembarque, rid))

    # Replace items
    c3 = conn.cursor()
    if tipo == 'serrada':
        c3.execute(P("DELETE FROM rom_serrada_items WHERE romaneio_id = ?"), (rid,))
    else:
        c3.execute(P("DELETE FROM rom_aberta_items WHERE romaneio_id = ?"), (rid,))

    _insert_items(conn, rid, tipo, items)
    conn.commit()
    conn.close()
    return jsonify({'ok': True})


@app.route('/api/romaneios/<int:rid>', methods=['DELETE'])
@login_required
def deletar_romaneio(rid):
    conn = get_db()
    c = conn.cursor()
    c.execute(P("SELECT tipo FROM romaneios WHERE id = ?"), (rid,))
    row = fetchone(c)
    if not row:
        conn.close()
        return jsonify({'erro': 'Não encontrado'}), 404
    tipo = row['tipo']
    c2 = conn.cursor()
    if tipo == 'serrada':
        c2.execute(P("DELETE FROM rom_serrada_items WHERE romaneio_id = ?"), (rid,))
    else:
        c2.execute(P("DELETE FROM rom_aberta_items WHERE romaneio_id = ?"), (rid,))
    c3 = conn.cursor()
    c3.execute(P("DELETE FROM romaneios WHERE id = ?"), (rid,))
    conn.commit()
    conn.close()
    return jsonify({'ok': True})


def _insert_items(conn, rom_id: int, tipo: str, items: list):
    if tipo == 'serrada':
        for item in items:
            comprimentos = item.get('comprimentos', {})
            vals = [comprimentos.get(str(c), comprimentos.get(c, 0)) for c in COMPRIMENTOS]
            c = conn.cursor()
            if USE_POSTGRES:
                c.execute("""
                    INSERT INTO rom_serrada_items
                        (romaneio_id, especie, pacote, espessura, largura, tipo_item,
                         c100, c150, c200, c250, c300, c350, c400, c450, c500,
                         c550, c600, c650, c700, c750, c800, c850, c900, c950,
                         pecas, ml, m3)
                    VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
                """, (
                    rom_id,
                    item.get('especie', ''),
                    item.get('pacote', 0),
                    item.get('espessura', 0),
                    item.get('largura', 0),
                    classificar_tipo(item.get('espessura', 0), item.get('largura', 0)),
                    *vals,
                    item.get('pecas', 0),
                    item.get('ml', 0),
                    item.get('m3', 0),
                ))
            else:
                c.execute("""
                    INSERT INTO rom_serrada_items
                        (romaneio_id, especie, pacote, espessura, largura, tipo_item,
                         c100, c150, c200, c250, c300, c350, c400, c450, c500,
                         c550, c600, c650, c700, c750, c800, c850, c900, c950,
                         pecas, ml, m3)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """, (
                    rom_id,
                    item.get('especie', ''),
                    item.get('pacote', 0),
                    item.get('espessura', 0),
                    item.get('largura', 0),
                    classificar_tipo(item.get('espessura', 0), item.get('largura', 0)),
                    *vals,
                    item.get('pecas', 0),
                    item.get('ml', 0),
                    item.get('m3', 0),
                ))
    else:
        for item in items:
            c = conn.cursor()
            if USE_POSTGRES:
                c.execute("""
                    INSERT INTO rom_aberta_items
                        (romaneio_id, especie, pacote, espessura, comprimento, largura, m3)
                    VALUES (%s, %s, %s, %s, %s, %s, %s)
                """, (
                    rom_id,
                    item.get('especie', ''),
                    item.get('pacote', 0),
                    item.get('espessura', 0),
                    item.get('comprimento', 0),
                    item.get('largura', 0),
                    item.get('m3', 0),
                ))
            else:
                c.execute("""
                    INSERT INTO rom_aberta_items
                        (romaneio_id, especie, pacote, espessura, comprimento, largura, m3)
                    VALUES (?, ?, ?, ?, ?, ?, ?)
                """, (
                    rom_id,
                    item.get('especie', ''),
                    item.get('pacote', 0),
                    item.get('espessura', 0),
                    item.get('comprimento', 0),
                    item.get('largura', 0),
                    item.get('m3', 0),
                ))
        # store tipo_item derived from esp/lar for aberta items (update after insert)
        for item in items:
            esp = item.get('espessura', 0)
            lar = item.get('largura', 0)
            tipo_val = classificar_tipo(esp, lar)
            if tipo_val:
                cu = conn.cursor()
                cu.execute(
                    P("UPDATE rom_aberta_items SET tipo_item=? WHERE romaneio_id=? AND pacote=? AND espessura=? AND largura=?"),
                    (tipo_val, rom_id, item.get('pacote', 0), esp, lar)
                )

# ---------------------------------------------------------------------------
# Historical xlsx data
# ---------------------------------------------------------------------------

@app.route('/api/aba1')
@login_required
def ler_aba1():
    try:
        import openpyxl
        wb = openpyxl.load_workbook(XLSX_PATH, data_only=True)
        ws = wb['1 - ROMANEIO MADEIRA SERRADA']
        rows = []
        for row in ws.iter_rows(min_row=2, values_only=True):
            rows.append(list(row))
        return jsonify(rows)
    except Exception as e:
        return jsonify({'erro': str(e)}), 500


@app.route('/api/aba2')
@login_required
def ler_aba2():
    try:
        import openpyxl
        wb = openpyxl.load_workbook(XLSX_PATH, data_only=True)
        ws = wb['2 - ROMANEIO LARGURA ABERTA']
        rows = []
        for row in ws.iter_rows(min_row=2, values_only=True):
            rows.append(list(row))
        return jsonify(rows)
    except Exception as e:
        return jsonify({'erro': str(e)}), 500

# ---------------------------------------------------------------------------
# Export helpers
# ---------------------------------------------------------------------------

def get_dados_romaneio(rom_id: int) -> dict:
    conn = get_db()
    c = conn.cursor()
    c.execute(P("""
        SELECT r.*,
               e.nome AS empresa_nome, e.cnpj AS empresa_cnpj, e.ins_est AS empresa_ins_est,
               cl.nome AS cliente_nome, cl.cnpj AS cliente_cnpj, cl.ins_est AS cliente_ins_est
        FROM romaneios r
        LEFT JOIN empresas e ON r.empresa_id = e.id
        LEFT JOIN clientes cl ON r.cliente_id = cl.id
        WHERE r.id = ?
    """), (rom_id,))
    row = fetchone(c)

    if not row:
        conn.close()
        return None

    d = dict(row)
    tipo = d['tipo']

    c2 = conn.cursor()
    if tipo == 'serrada':
        c2.execute(
            P("SELECT * FROM rom_serrada_items WHERE romaneio_id = ? ORDER BY pacote"),
            (rom_id,)
        )
        items_rows = fetchall(c2)
        items = [_build_serrada_item(r) for r in items_rows]
    else:
        c2.execute(
            P("SELECT * FROM rom_aberta_items WHERE romaneio_id = ? ORDER BY pacote"),
            (rom_id,)
        )
        items_rows = fetchall(c2)
        items = items_rows

    conn.close()
    return {'romaneio': d, 'items': items, 'tipo': tipo}


def get_active_comprimentos(items: list) -> list:
    active = []
    for c in COMPRIMENTOS:
        key = str(c)
        total = sum(item.get('comprimentos', {}).get(key, 0) for item in items)
        if total > 0:
            active.append(c)
    return active


def build_pacote_groups(items: list) -> list:
    """Returns list of dicts: {pacote, especie, rows, totais}"""
    from collections import defaultdict, OrderedDict

    pacote_map = OrderedDict()
    for item in items:
        p = item.get('pacote', 0)
        if p not in pacote_map:
            pacote_map[p] = {'pacote': p, 'especie': item.get('especie', ''), 'rows': []}
        pacote_map[p]['rows'].append(item)

    groups = []
    for p, group in pacote_map.items():
        rows = group['rows']
        comprimentos_total = {}
        for c in COMPRIMENTOS:
            key = str(c)
            comprimentos_total[key] = sum(r.get('comprimentos', {}).get(key, 0) for r in rows)
        total_pecas = sum(r.get('pecas', 0) for r in rows)
        total_m3 = sum(r.get('m3', 0.0) for r in rows)
        groups.append({
            'pacote': p,
            'especie': group['especie'],
            'rows': rows,
            'comprimentos_total': comprimentos_total,
            'total_pecas': total_pecas,
            'total_m3': total_m3,
        })
    return groups


def build_geral_groups(items: list) -> list:
    """Returns list of dicts: {especie, bitolas: [{bitola_key, tipo_item, espessura, largura, comprimentos, pecas, m3}]}"""
    from collections import defaultdict, OrderedDict

    especie_map = OrderedDict()
    for item in items:
        especie = item.get('especie', '')
        tipo_item = item.get('tipo_item', '')
        espessura = item.get('espessura', 0)
        largura = item.get('largura', 0)
        bitola_key = (tipo_item, espessura, largura)

        if especie not in especie_map:
            especie_map[especie] = OrderedDict()
        if bitola_key not in especie_map[especie]:
            especie_map[especie][bitola_key] = {
                'tipo_item': tipo_item,
                'espessura': espessura,
                'largura': largura,
                'comprimentos': {str(c): 0 for c in COMPRIMENTOS},
                'pecas': 0,
                'm3': 0.0,
            }
        entry = especie_map[especie][bitola_key]
        for c in COMPRIMENTOS:
            key = str(c)
            entry['comprimentos'][key] += item.get('comprimentos', {}).get(key, 0)
        entry['pecas'] += item.get('pecas', 0)
        entry['m3'] += item.get('m3', 0.0)

    groups = []
    for especie, bitolas in especie_map.items():
        bitola_list = []
        for bk, bv in bitolas.items():
            tipo_item = bv['tipo_item']
            esp = bv['espessura']
            lar = bv['largura']
            label = f"  {tipo_item} - {esp}x{lar}"
            bitola_list.append({**bv, 'label': label})
        groups.append({'especie': especie, 'bitolas': bitola_list})
    return groups

# ---------------------------------------------------------------------------
# PDF export
# ---------------------------------------------------------------------------

def gerar_pdf(dados: dict, modelo: str) -> bytes:
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib import colors
    from reportlab.lib.colors import HexColor, white
    from reportlab.lib.units import cm
    from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Spacer, Paragraph
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib.enums import TA_CENTER, TA_LEFT

    verde_escuro = HexColor('#1a7a1a')
    verde_claro  = HexColor('#2da52d')
    amarelo_info = HexColor('#fffacc')
    vermelho     = HexColor('#cc0000')
    branco       = white
    cinza_claro  = HexColor('#f5f5f5')

    buf = io.BytesIO()
    page_w, page_h = landscape(A4)
    doc = SimpleDocTemplate(buf, pagesize=landscape(A4),
                            leftMargin=1*cm, rightMargin=1*cm,
                            topMargin=1*cm, bottomMargin=1*cm)

    styles = getSampleStyleSheet()
    title_style = ParagraphStyle('title', fontSize=14, fontName='Helvetica-Bold',
                                 textColor=branco, alignment=TA_CENTER)
    info_style = ParagraphStyle('info', fontSize=8, fontName='Helvetica',
                                textColor=colors.black, alignment=TA_LEFT)

    rom = dados['romaneio']
    items = dados['items']
    tipo = dados['tipo']

    active_comp = get_active_comprimentos(items)

    story = []

    # --- Title table ---
    title_text = Paragraph("ROMANEIO DE EMBARQUE DE MADEIRA SERRADA", title_style)
    title_data = [['', title_text, '']]
    available_w = page_w - 2*cm
    title_table = Table(title_data, colWidths=[3*cm, available_w - 6*cm, 3*cm])
    title_table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, -1), verde_escuro),
        ('TEXTCOLOR', (0, 0), (-1, -1), branco),
        ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('BOX', (0, 0), (-1, -1), 1, verde_escuro),
        ('ROWBACKGROUNDS', (0, 0), (-1, -1), [verde_escuro]),
    ]))
    story.append(title_table)
    story.append(Spacer(1, 4))

    # --- Info table ---
    empresa_nome = rom.get('empresa_nome', '')
    empresa_cnpj = rom.get('empresa_cnpj', '')
    empresa_ins_est = rom.get('empresa_ins_est', '')
    cliente_nome = rom.get('cliente_nome', '')
    cliente_cnpj = rom.get('cliente_cnpj', '')
    cliente_ins_est = rom.get('cliente_ins_est', '')
    data_emb = rom.get('data_embarque', '')
    emb_desemb = rom.get('embarque_desembarque', '')
    nfe = rom.get('nfe', '')
    gf = rom.get('gf', '')

    def p(text):
        return Paragraph(text, info_style)

    info_data = [
        [p(f"<b>EMPRESA:</b> {empresa_nome}"),
         p(f"<b>CNPJ:</b> {empresa_cnpj}"),
         p(f"<b>INS EST:</b> {empresa_ins_est}")],
        [p(f"<b>CLIENTE:</b> {cliente_nome}"),
         p(f"<b>CNPJ:</b> {cliente_cnpj}"),
         p(f"<b>INS EST:</b> {cliente_ins_est}")],
        [p(f"<b>DATA EMBARQUE:</b> {data_emb}   "
           f"<b>EMBARQUE/DESEMBARQUE:</b> {emb_desemb}   "
           f"<b>NF-e:</b> {nfe}   <b>GF:</b> {gf}"),
         '', ''],
    ]
    info_table = Table(info_data, colWidths=[available_w * 0.5, available_w * 0.25, available_w * 0.25])
    info_table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, -1), amarelo_info),
        ('BOX', (0, 0), (-1, -1), 0.5, colors.grey),
        ('INNERGRID', (0, 0), (-1, -1), 0.3, colors.grey),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('SPAN', (0, 2), (2, 2)),
        ('TOPPADDING', (0, 0), (-1, -1), 3),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 3),
    ]))
    story.append(info_table)
    story.append(Spacer(1, 6))

    # --- Data table ---
    n_comp = len(active_comp)
    # col widths
    if modelo == 'pacote':
        # Nº PAC | T | ESPÉCIE-BITOLA | comprimentos... | Q.PÇS | VOL M³
        pac_w  = 1.2 * cm
        t_w    = 0.8 * cm
        bit_w  = 5.0 * cm
        c_w    = (available_w - pac_w - t_w - bit_w - 1.8*cm - 2.2*cm) / max(n_comp, 1)
        c_w    = max(c_w, 0.9*cm)
        qpcs_w = 1.8 * cm
        vol_w  = 2.2 * cm
        col_widths = [pac_w, t_w, bit_w] + [c_w] * n_comp + [qpcs_w, vol_w]
        headers = (['Nº\nPAC', 'T', 'ESPÉCIE - BITOLA'] +
                   [f'C{c}' for c in active_comp] +
                   ['Q.PÇS', 'VOL M³'])
    else:
        # ESPÉCIE-BITOLA | T | comprimentos... | Q.PÇS | VOL M³
        bit_w  = 6.0 * cm
        t_w    = 0.8 * cm
        c_w    = (available_w - bit_w - t_w - 1.8*cm - 2.2*cm) / max(n_comp, 1)
        c_w    = max(c_w, 0.9*cm)
        qpcs_w = 1.8 * cm
        vol_w  = 2.2 * cm
        col_widths = [bit_w, t_w] + [c_w] * n_comp + [qpcs_w, vol_w]
        headers = (['ESPÉCIE - BITOLA', 'T'] +
                   [f'C{c}' for c in active_comp] +
                   ['Q.PÇS', 'VOL M³'])

    header_style = ParagraphStyle('hdr', fontSize=9, fontName='Helvetica-Bold',
                                  textColor=branco, alignment=TA_CENTER)
    cell_style   = ParagraphStyle('cell', fontSize=8, fontName='Helvetica',
                                  textColor=colors.black, alignment=TA_CENTER)
    red_style    = ParagraphStyle('red', fontSize=8, fontName='Helvetica-Bold',
                                  textColor=vermelho, alignment=TA_LEFT)
    left_style   = ParagraphStyle('left', fontSize=8, fontName='Helvetica',
                                  textColor=colors.black, alignment=TA_LEFT)

    def ph(txt): return Paragraph(str(txt), header_style)
    def pc(txt): return Paragraph(str(txt), cell_style)
    def pr(txt): return Paragraph(str(txt), red_style)
    def pl(txt): return Paragraph(str(txt), left_style)

    table_data = [list(map(ph, headers))]
    style_cmds = [
        ('BACKGROUND', (0, 0), (-1, 0), verde_claro),
        ('TEXTCOLOR', (0, 0), (-1, 0), branco),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, 0), 9),
        ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('BOX', (0, 0), (-1, -1), 0.5, colors.grey),
        ('INNERGRID', (0, 0), (-1, -1), 0.3, colors.grey),
        ('TOPPADDING', (0, 0), (-1, -1), 2),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 2),
    ]

    total_pecas_geral = 0
    total_m3_geral = 0.0
    total_comp_geral = {str(c): 0 for c in COMPRIMENTOS}

    row_idx = 1  # 0 = header

    if modelo == 'pacote':
        groups = build_pacote_groups(items)
        for group in groups:
            # Pacote header row
            comp_vals = [group['comprimentos_total'].get(str(c), 0) for c in active_comp]
            pac_row = (
                [pr(f"PAC {group['pacote']}"), pr(''), pr(group['especie'])] +
                [pr(str(v)) for v in comp_vals] +
                [pr(str(group['total_pecas'])), pr(f"{group['total_m3']:.4f}")]
            )
            table_data.append(pac_row)
            style_cmds.append(('FONTNAME', (0, row_idx), (-1, row_idx), 'Helvetica-Bold'))
            style_cmds.append(('TEXTCOLOR', (0, row_idx), (-1, row_idx), vermelho))
            row_idx += 1

            # Sub-rows
            for item in group['rows']:
                tipo_item = item.get('tipo_item', '')
                esp = item.get('espessura', 0)
                lar = item.get('largura', 0)
                bitola = f"{tipo_item} - {esp}x{lar}"
                c_vals = [item.get('comprimentos', {}).get(str(c), 0) for c in active_comp]
                sub_row = (
                    [pl(''), pl(''), pl(bitola)] +
                    [pc(str(v)) for v in c_vals] +
                    [pc(str(item.get('pecas', 0))), pc(f"{item.get('m3', 0.0):.4f}")]
                )
                bg = cinza_claro if row_idx % 2 == 0 else branco
                style_cmds.append(('BACKGROUND', (0, row_idx), (-1, row_idx), bg))
                table_data.append(sub_row)
                row_idx += 1

            total_pecas_geral += group['total_pecas']
            total_m3_geral += group['total_m3']
            for c in active_comp:
                total_comp_geral[str(c)] += group['comprimentos_total'].get(str(c), 0)

    else:  # geral
        groups = build_geral_groups(items)
        for group in groups:
            especie = group['especie']
            # Espécie header
            esp_row = [pr(especie), pr('')] + [pr('') for _ in active_comp] + [pr(''), pr('')]
            table_data.append(esp_row)
            style_cmds.append(('FONTNAME', (0, row_idx), (-1, row_idx), 'Helvetica-Bold'))
            style_cmds.append(('TEXTCOLOR', (0, row_idx), (-1, row_idx), vermelho))
            row_idx += 1

            for bitola_entry in group['bitolas']:
                label = bitola_entry.get('label', '')
                c_vals = [bitola_entry['comprimentos'].get(str(c), 0) for c in active_comp]
                bit_row = (
                    [pl(label), pl('')] +
                    [pc(str(v)) for v in c_vals] +
                    [pc(str(bitola_entry['pecas'])), pc(f"{bitola_entry['m3']:.4f}")]
                )
                bg = cinza_claro if row_idx % 2 == 0 else branco
                style_cmds.append(('BACKGROUND', (0, row_idx), (-1, row_idx), bg))
                table_data.append(bit_row)

                total_pecas_geral += bitola_entry['pecas']
                total_m3_geral += bitola_entry['m3']
                for c in active_comp:
                    total_comp_geral[str(c)] += bitola_entry['comprimentos'].get(str(c), 0)

                row_idx += 1

    # Total Geral row
    geral_comp_vals = [str(total_comp_geral.get(str(c), 0)) for c in active_comp]
    if modelo == 'pacote':
        total_row = (
            [ph('TOTAL GERAL'), ph(''), ph('')] +
            [ph(v) for v in geral_comp_vals] +
            [ph(str(total_pecas_geral)), ph(f"{total_m3_geral:.4f}")]
        )
    else:
        total_row = (
            [ph('TOTAL GERAL'), ph('')] +
            [ph(v) for v in geral_comp_vals] +
            [ph(str(total_pecas_geral)), ph(f"{total_m3_geral:.4f}")]
        )
    table_data.append(total_row)
    style_cmds.append(('BACKGROUND', (0, row_idx), (-1, row_idx), verde_escuro))
    style_cmds.append(('TEXTCOLOR', (0, row_idx), (-1, row_idx), branco))
    style_cmds.append(('FONTNAME', (0, row_idx), (-1, row_idx), 'Helvetica-Bold'))

    data_table = Table(table_data, colWidths=col_widths, repeatRows=1)
    data_table.setStyle(TableStyle(style_cmds))
    story.append(data_table)

    doc.build(story)
    buf.seek(0)
    return buf.read()

# ---------------------------------------------------------------------------
# Excel export
# ---------------------------------------------------------------------------

def gerar_excel(dados: dict, modelo: str) -> bytes:
    import openpyxl
    from openpyxl.styles import (PatternFill, Font, Alignment, Border, Side)
    from openpyxl.utils import get_column_letter

    verde_escuro_hex = '1a7a1a'
    verde_claro_hex  = '2da52d'
    amarelo_info_hex = 'fffacc'
    vermelho_hex     = 'cc0000'

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'Romaneio'

    rom   = dados['romaneio']
    items = dados['items']

    active_comp = get_active_comprimentos(items)
    n_comp = len(active_comp)

    # Column layout
    if modelo == 'pacote':
        # A=Nº PAC, B=T, C=ESPÉCIE-BITOLA, D..D+n=comprimentos, then Q.PÇS, VOL M³
        num_fixed_left = 3
        total_cols = num_fixed_left + n_comp + 2
        header_labels = (['Nº PAC', 'T', 'ESPÉCIE - BITOLA'] +
                         [f'C{c}' for c in active_comp] +
                         ['Q.PÇS', 'VOL M³'])
    else:
        num_fixed_left = 2
        total_cols = num_fixed_left + n_comp + 2
        header_labels = (['ESPÉCIE - BITOLA', 'T'] +
                         [f'C{c}' for c in active_comp] +
                         ['Q.PÇS', 'VOL M³'])

    last_col_letter = get_column_letter(total_cols)

    # Fills / fonts
    fill_green_dark = PatternFill('solid', fgColor=verde_escuro_hex)
    fill_green_light = PatternFill('solid', fgColor=verde_claro_hex)
    fill_yellow = PatternFill('solid', fgColor=amarelo_info_hex)
    fill_red    = PatternFill('solid', fgColor=vermelho_hex)
    fill_gray   = PatternFill('solid', fgColor='f5f5f5')
    fill_white  = PatternFill('solid', fgColor='ffffff')

    font_white_bold = Font(bold=True, color='ffffff')
    font_red_bold   = Font(bold=True, color=vermelho_hex)
    font_normal     = Font(color='000000')
    font_bold       = Font(bold=True, color='000000')

    align_center = Alignment(horizontal='center', vertical='center', wrap_text=True)
    align_left   = Alignment(horizontal='left', vertical='center', wrap_text=True)

    def apply_fill_font_align(cell, fill, font, align):
        cell.fill = fill
        cell.font = font
        cell.alignment = align

    # --- Row 1: Title ---
    ws.merge_cells(f'A1:{last_col_letter}1')
    title_cell = ws['A1']
    title_cell.value = 'ROMANEIO DE EMBARQUE DE MADEIRA SERRADA'
    apply_fill_font_align(title_cell, fill_green_dark, Font(bold=True, color='ffffff', size=14), align_center)
    ws.row_dimensions[1].height = 28

    # --- Rows 2-4: Info ---
    empresa_nome = rom.get('empresa_nome', '')
    empresa_cnpj = rom.get('empresa_cnpj', '')
    empresa_ins_est = rom.get('empresa_ins_est', '')
    cliente_nome = rom.get('cliente_nome', '')
    cliente_cnpj = rom.get('cliente_cnpj', '')
    cliente_ins_est = rom.get('cliente_ins_est', '')
    data_emb   = rom.get('data_embarque', '')
    emb_desemb = rom.get('embarque_desembarque', '')
    nfe = rom.get('nfe', '')
    gf  = rom.get('gf', '')

    info_rows = [
        f"EMPRESA: {empresa_nome}     CNPJ: {empresa_cnpj}     INS EST: {empresa_ins_est}",
        f"CLIENTE: {cliente_nome}     CNPJ: {cliente_cnpj}     INS EST: {cliente_ins_est}",
        f"DATA EMBARQUE: {data_emb}     EMBARQUE/DESEMBARQUE: {emb_desemb}     NF-e: {nfe}     GF: {gf}",
    ]
    for i, text in enumerate(info_rows, start=2):
        ws.merge_cells(f'A{i}:{last_col_letter}{i}')
        cell = ws[f'A{i}']
        cell.value = text
        apply_fill_font_align(cell, fill_yellow, Font(color='000000'), align_left)
        ws.row_dimensions[i].height = 15

    # --- Row 5: blank separator ---
    ws.row_dimensions[5].height = 6

    # --- Row 6: column headers ---
    for col_idx, label in enumerate(header_labels, start=1):
        cell = ws.cell(row=6, column=col_idx, value=label)
        apply_fill_font_align(cell, fill_green_light, font_white_bold, align_center)
    ws.row_dimensions[6].height = 20

    # --- Data rows ---
    total_pecas_geral = 0
    total_m3_geral = 0.0
    total_comp_geral = {str(c): 0 for c in COMPRIMENTOS}
    current_row = 7

    def write_row(ws, row_num, values, fill, font, align=None):
        for col_idx, val in enumerate(values, start=1):
            cell = ws.cell(row=row_num, column=col_idx, value=val)
            cell.fill = fill
            cell.font = font
            if align:
                cell.alignment = align
            else:
                cell.alignment = Alignment(horizontal='center', vertical='center')

    if modelo == 'pacote':
        groups = build_pacote_groups(items)
        for group in groups:
            comp_vals = [group['comprimentos_total'].get(str(c), 0) for c in active_comp]
            # Pacote header
            pac_vals = (
                [f"PAC {group['pacote']}", '', group['especie']] +
                comp_vals +
                [group['total_pecas'], round(group['total_m3'], 4)]
            )
            write_row(ws, current_row, pac_vals, fill_white, font_red_bold)
            ws.row_dimensions[current_row].height = 14
            current_row += 1

            for item in group['rows']:
                tipo_item = item.get('tipo_item', '')
                esp = item.get('espessura', 0)
                lar = item.get('largura', 0)
                bitola = f"{tipo_item} - {esp}x{lar}"
                c_vals = [item.get('comprimentos', {}).get(str(c), 0) for c in active_comp]
                sub_vals = (
                    ['', '', bitola] +
                    c_vals +
                    [item.get('pecas', 0), round(item.get('m3', 0.0), 4)]
                )
                bg = fill_gray if current_row % 2 == 0 else fill_white
                write_row(ws, current_row, sub_vals, bg, font_normal)
                ws.cell(row=current_row, column=3).alignment = align_left
                ws.row_dimensions[current_row].height = 14
                current_row += 1

            total_pecas_geral += group['total_pecas']
            total_m3_geral += group['total_m3']
            for c in active_comp:
                total_comp_geral[str(c)] += group['comprimentos_total'].get(str(c), 0)

    else:  # geral
        groups = build_geral_groups(items)
        for group in groups:
            especie = group['especie']
            esp_vals = [especie, ''] + ['' for _ in active_comp] + ['', '']
            write_row(ws, current_row, esp_vals, fill_white, font_red_bold)
            ws.row_dimensions[current_row].height = 14
            current_row += 1

            for bitola_entry in group['bitolas']:
                label = bitola_entry.get('label', '')
                c_vals = [bitola_entry['comprimentos'].get(str(c), 0) for c in active_comp]
                bit_vals = (
                    [label, ''] +
                    c_vals +
                    [bitola_entry['pecas'], round(bitola_entry['m3'], 4)]
                )
                bg = fill_gray if current_row % 2 == 0 else fill_white
                write_row(ws, current_row, bit_vals, bg, font_normal)
                ws.cell(row=current_row, column=1).alignment = align_left
                ws.row_dimensions[current_row].height = 14
                current_row += 1

                total_pecas_geral += bitola_entry['pecas']
                total_m3_geral += bitola_entry['m3']
                for c in active_comp:
                    total_comp_geral[str(c)] += bitola_entry['comprimentos'].get(str(c), 0)

    # Total Geral row
    geral_comp_vals = [total_comp_geral.get(str(c), 0) for c in active_comp]
    if modelo == 'pacote':
        geral_vals = (
            ['TOTAL GERAL', '', ''] +
            geral_comp_vals +
            [total_pecas_geral, round(total_m3_geral, 4)]
        )
    else:
        geral_vals = (
            ['TOTAL GERAL', ''] +
            geral_comp_vals +
            [total_pecas_geral, round(total_m3_geral, 4)]
        )
    write_row(ws, current_row, geral_vals, fill_green_dark, font_white_bold)
    ws.row_dimensions[current_row].height = 16

    # --- Column widths ---
    if modelo == 'pacote':
        ws.column_dimensions['A'].width = 8   # Nº PAC
        ws.column_dimensions['B'].width = 4   # T
        ws.column_dimensions['C'].width = 25  # ESPÉCIE-BITOLA
        for i in range(n_comp):
            ws.column_dimensions[get_column_letter(4 + i)].width = 6
        ws.column_dimensions[get_column_letter(4 + n_comp)].width = 8      # Q.PÇS
        ws.column_dimensions[get_column_letter(4 + n_comp + 1)].width = 10 # VOL M³
    else:
        ws.column_dimensions['A'].width = 25  # ESPÉCIE-BITOLA
        ws.column_dimensions['B'].width = 4   # T
        for i in range(n_comp):
            ws.column_dimensions[get_column_letter(3 + i)].width = 6
        ws.column_dimensions[get_column_letter(3 + n_comp)].width = 8      # Q.PÇS
        ws.column_dimensions[get_column_letter(3 + n_comp + 1)].width = 10 # VOL M³

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.read()

# ---------------------------------------------------------------------------
# Export route
# ---------------------------------------------------------------------------

@app.route('/api/romaneios/<int:rid>/exportar')
@login_required
def exportar_romaneio(rid):
    modelo  = request.args.get('modelo', 'pacote')   # 'pacote' | 'geral'
    formato = request.args.get('formato', 'pdf')      # 'pdf'    | 'excel'

    dados = get_dados_romaneio(rid)
    if not dados:
        return jsonify({'erro': 'Romaneio não encontrado'}), 404

    num_rom = dados['romaneio'].get('num_rom', rid)

    if formato == 'pdf':
        try:
            pdf_bytes = gerar_pdf(dados, modelo)
        except Exception as e:
            return jsonify({'erro': f'Erro ao gerar PDF: {e}'}), 500
        buf = io.BytesIO(pdf_bytes)
        buf.seek(0)
        filename = f"romaneio_{num_rom}_{modelo}.pdf"
        return send_file(
            buf,
            mimetype='application/pdf',
            as_attachment=True,
            download_name=filename
        )
    elif formato == 'excel':
        try:
            xlsx_bytes = gerar_excel(dados, modelo)
        except Exception as e:
            return jsonify({'erro': f'Erro ao gerar Excel: {e}'}), 500
        buf = io.BytesIO(xlsx_bytes)
        buf.seek(0)
        filename = f"romaneio_{num_rom}_{modelo}.xlsx"
        return send_file(
            buf,
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            as_attachment=True,
            download_name=filename
        )
    else:
        return jsonify({'erro': 'Formato inválido. Use pdf ou excel'}), 400

# ---------------------------------------------------------------------------
# Entry point
# ---------------------------------------------------------------------------

if __name__ == '__main__':
    init_db()
    print("=" * 50)
    print("  ROMANEIO DE PÁTIO DE SERRARIA")
    print("=" * 50)
    print(f"  Banco: {'PostgreSQL' if USE_POSTGRES else 'SQLite'}")
    print("  Acesse: http://localhost:5000")
    print("=" * 50)
    app.run(debug=False, port=5000)
