import { createServer } from 'node:http';
import { DatabaseSync } from 'node:sqlite';
import { randomBytes, scryptSync, timingSafeEqual } from 'node:crypto';
import { mkdirSync, readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

process.umask(0o077);

const dataDir = process.env.DATA_DIR
  ?? fileURLToPath(new URL('./data/', import.meta.url));

mkdirSync(dataDir, { recursive: true });

const db = new DatabaseSync(`${dataDir}/carteira.sqlite`);

db.exec(`
  CREATE TABLE IF NOT EXISTS users (
    key TEXT PRIMARY KEY,
    hash TEXT NOT NULL,
    first INTEGER NOT NULL,
    admin INTEGER NOT NULL
  );

  CREATE TABLE IF NOT EXISTS sessions (
    token TEXT PRIMARY KEY,
    key TEXT NOT NULL,
    expires INTEGER NOT NULL
  );

  CREATE TABLE IF NOT EXISTS source (
    id INTEGER PRIMARY KEY,
    name TEXT NOT NULL,
    updated TEXT NOT NULL
  );

  CREATE TABLE IF NOT EXISTS files (
    path TEXT PRIMARY KEY,
    content BLOB NOT NULL
  );
`);

const initialPassword = '123456';
const sessionAge = 8 * 60 * 60;
const attempts = new Map();

const assets = new Map([
  ['/', ['index.html', 'text/html']],
  ['/app.js', ['app.js', 'text/javascript']],
  ['/style.css', ['style.css', 'text/css']],
]);

function normalizeKey(value) {
  return typeof value === 'string' ? value.trim().toUpperCase() : '';
}

function hashPassword(password, salt = randomBytes(16).toString('hex')) {
  return `${salt}:${scryptSync(password, salt, 64).toString('hex')}`;
}

function addUser(rawKey, admin) {
  const key = normalizeKey(rawKey);

  if (!/^[A-Z0-9_-]{1,40}$/.test(key)) {
    throw new Error('Use de 1 a 40 letras, números, hífens ou sublinhados na chave.');
  }

  const result = db.prepare(`
    INSERT OR IGNORE INTO users (key, hash, first, admin)
    VALUES (?, ?, 1, ?)
  `).run(key, hashPassword(initialPassword), Number(admin));

  if (!result.changes) throw new Error('Essa chave já está cadastrada.');

  console.log(`Chave cadastrada: ${key}`);
}

if (process.argv[2] === 'add-user') {
  try {
    addUser(process.argv[3], process.argv.includes('--admin'));
  } catch (error) {
    console.error(error.message);
    process.exitCode = 1;
  }
  db.close();
} else {
  const port = Number(process.env.PORT ?? 3000);
  createServer(handleRequest).listen(port, '0.0.0.0', () => {
    console.log(`Gestão da Carteira disponível em http://localhost:${port}`);
  });
}

function sendJson(response, status, value) {
  response.writeHead(status, {
    'Content-Type': 'application/json; charset=utf-8',
    'Cache-Control': 'no-store',
  });
  response.end(JSON.stringify(value));
}

function publicUser(user) {
  return {
    key: user.key,
    first: Boolean(user.first),
    admin: Boolean(user.admin),
  };
}

async function readJson(request, limit = 8192) {
  const chunks = [];
  let size = 0;

  for await (const chunk of request) {
    size += chunk.length;
    if (size > limit) {
      request.resume();
      throw Object.assign(new Error('O envio ultrapassou o limite permitido.'), {
        status: 413,
      });
    }
    chunks.push(chunk);
  }

  try {
    return JSON.parse(Buffer.concat(chunks).toString('utf8'));
  } catch {
    throw Object.assign(new Error('Envio inválido.'), { status: 400 });
  }
}

function getSource() {
  const row = db.prepare('SELECT name, updated FROM source WHERE id = 1').get();
  const files = db.prepare(`
    SELECT path, length(content) AS bytes
    FROM files
    ORDER BY path
  `).all();

  return { ...row, files };
}

async function handleRequest(request, response) {
  try {
    const path = new URL(request.url, 'http://localhost').pathname;
    const method = request.method;
    const headers = request.headers;
    const secure = headers['x-forwarded-proto'] === 'https' || request.socket.encrypted;

    const setCookie = (token, age) => {
      response.setHeader(
        'Set-Cookie',
        `carteira=${token}; Path=/; HttpOnly; SameSite=Strict; Max-Age=${age}`
          + (secure ? '; Secure' : ''),
      );
    };

    if (method === 'GET' && assets.has(path)) {
      const [file, type] = assets.get(path);
      const content = readFileSync(new URL(`./public/${file}`, import.meta.url));

      response.writeHead(200, {
        'Content-Type': `${type}; charset=utf-8`,
        'Cache-Control': 'no-cache',
        'X-Content-Type-Options': 'nosniff',
        'Content-Security-Policy':
          "default-src 'self'; style-src 'self' 'unsafe-inline'; frame-ancestors 'self'; form-action 'self'",
      });

      return response.end(content);
    }

    if (
      method === 'POST'
      && (
        !headers['content-type']?.startsWith('application/json')
        || headers['sec-fetch-site'] === 'cross-site'
      )
    ) {
      return sendJson(response, 403, { error: 'Envio recusado.' });
    }

    const token = /(?:^|;\s*)carteira=([a-f0-9]+)/.exec(headers.cookie ?? '')?.[1] ?? '';
    const user = db.prepare(`
      SELECT users.*
      FROM sessions JOIN users USING (key)
      WHERE token = ? AND expires > ?
    `).get(token, Date.now());

    if (path === '/api/login' && method === 'POST') {
      const { key: rawKey, password } = (await readJson(request)) ?? {};
      const key = normalizeKey(rawKey);
      const ip = request.socket.remoteAddress;
      const now = Date.now();

      for (const [address, rate] of attempts) {
        if (rate.until <= now) attempts.delete(address);
      }

      const rate = attempts.get(ip) ?? { count: 0, until: now + 60000 };

      if (rate.count >= 20) {
        return sendJson(response, 429, { error: 'Muitas tentativas. Aguarde um minuto.' });
      }

      const account = db.prepare('SELECT * FROM users WHERE key = ?').get(key);
      const expected = account?.hash ?? `${'0'.repeat(32)}:${'0'.repeat(128)}`;

      const valid = typeof password === 'string'
        && password.length <= 128
        && timingSafeEqual(
          Buffer.from(expected),
          Buffer.from(hashPassword(password, expected.split(':')[0])),
        );

      if (!account || !valid) {
        rate.count++;
        attempts.set(ip, rate);
        return sendJson(response, 401, { error: 'Chave ou senha inválida.' });
      }

      const nextToken = randomBytes(32).toString('hex');
      db.prepare('DELETE FROM sessions WHERE token = ? OR expires <= ?').run(token, now);
      db.prepare('INSERT INTO sessions VALUES (?, ?, ?)').run(
        nextToken,
        key,
        now + sessionAge * 1000,
      );

      setCookie(nextToken, sessionAge);
      return sendJson(response, 200, publicUser(account));
    }

    if (path === '/api/session' && method === 'GET') {
      return sendJson(response, 200, user ? publicUser(user) : null);
    }

    if (!user) return sendJson(response, 401, { error: 'Entre para continuar.' });

    if (path === '/api/logout' && method === 'POST') {
      db.prepare('DELETE FROM sessions WHERE token = ?').run(token);
      setCookie('', 0);
      return sendJson(response, 200, {});
    }

    if (path === '/api/password' && method === 'POST' && user.first) {
      const { password, confirmation } = (await readJson(request)) ?? {};

      if (
        typeof password !== 'string'
        || password.length < 8
        || password.length > 128
        || password !== confirmation
      ) {
        return sendJson(response, 400, {
          error: 'Informe e confirme uma senha de 8 a 128 caracteres.',
        });
      }

      const updated = db.prepare(`
        UPDATE users SET hash = ?, first = 0
        WHERE key = ? AND first = 1
      `).run(hashPassword(password), user.key);

      if (!updated.changes) {
        return sendJson(response, 409, { error: 'A senha já foi alterada. Entre novamente.' });
      }

      db.prepare('DELETE FROM sessions WHERE key = ? AND token <> ?').run(user.key, token);
      return sendJson(response, 200, publicUser({ ...user, first: 0 }));
    }

    if (user.first) {
      return sendJson(response, 403, { error: 'Troque a senha para continuar.' });
    }

    if (path === '/api/source' && method === 'GET') {
      return sendJson(response, 200, getSource());
    }

    if (path === '/api/source' && method === 'POST') {
      if (!user.admin) {
        return sendJson(response, 403, {
          error: 'Apenas administradores podem atualizar a fonte.',
        });
      }

      const { name, files } = (await readJson(request, 30 * 1024 * 1024)) ?? {};

      if (
        typeof name !== 'string'
        || !name.trim()
        || name.length > 255
        || !Array.isArray(files)
        || files.length < 1
        || files.length > 500
      ) {
        return sendJson(response, 400, { error: 'Selecione uma pasta com 1 a 500 planilhas.' });
      }

      const paths = new Set();
      let totalBytes = 0;
      const records = [];

      for (const file of files) {
        if (
          typeof file?.path !== 'string'
          || file.path.length > 800
          || !/\.(xlsx|xls|csv|ods)$/i.test(file.path)
          || file.path.split('/').some(part => !part || part === '..' || part === '.')
          || paths.has(file.path)
          || typeof file.content !== 'string'
          || !/^[A-Za-z0-9+/]*={0,2}$/.test(file.content)
        ) {
          return sendJson(response, 400, {
            error: 'A pasta contém uma planilha inválida ou duplicada.',
          });
        }

        const content = Buffer.from(file.content, 'base64');
        totalBytes += content.length;

        if (totalBytes > 20 * 1024 * 1024) {
          return sendJson(response, 413, { error: 'As planilhas ultrapassam 20 MB no total.' });
        }

        paths.add(file.path);
        records.push({ path: file.path, content });
      }

      db.exec('BEGIN');

      try {
        db.exec('DELETE FROM files');
        const insert = db.prepare('INSERT INTO files VALUES (?, ?)');

        for (const file of records) insert.run(file.path, file.content);

        db.prepare('INSERT OR REPLACE INTO source VALUES (1, ?, ?)').run(
          name.trim(),
          new Date().toISOString(),
        );

        db.exec('COMMIT');
      } catch (error) {
        db.exec('ROLLBACK');
        throw error;
      }

      return sendJson(response, 200, getSource());
    }

    return sendJson(response, 404, { error: 'Página indisponível.' });
  } catch (error) {
    if (!error.status) console.error(error);

    if (!response.headersSent && !response.destroyed) {
      sendJson(response, error.status ?? 500, {
        error: error.status ? error.message : 'Ocorreu um erro. Tente novamente.',
      });
    }
  }
}