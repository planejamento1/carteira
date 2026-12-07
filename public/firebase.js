import { initializeApp } from 'https://www.gstatic.com/firebasejs/11.10.0/firebase-app.js';
import {
  getAuth,
  signInWithEmailAndPassword,
  createUserWithEmailAndPassword,
  signOut,
  updatePassword,
} from 'https://www.gstatic.com/firebasejs/11.10.0/firebase-auth.js';
import {
  Bytes,
  doc,
  getDocFromServer,
  getFirestore,
  onSnapshot,
  serverTimestamp,
  setDoc,
  updateDoc,
  writeBatch,
} from 'https://www.gstatic.com/firebasejs/11.10.0/firebase-firestore.js';

const app = initializeApp({
  apiKey: 'AIzaSyD3zWuUjmjQXrlM_CQ2T7VJy_dlmUieCJ0',
  authDomain: 'planejamento-9cfd1.firebaseapp.com',
  projectId: 'planejamento-9cfd1',
  messagingSenderId: '872472847631',
  appId: '1:872472847631:web:3393b13b5cb404f7ed0a7a',
});

const auth = getAuth(app);
const db = getFirestore(app);
const sourceRef = doc(db, 'carteiraFonte', 'atual');

const KEY_PATTERN = /^[A-Z0-9_-]{1,40}$/;
const MAX_FILES = 100;
const MAX_BYTES = 5 * 1024 * 1024;
const PART_BYTES = 192 * 1024;
const PARTS_PER_BATCH = 8;

function emailForKey(key) {
  return `${key.toLowerCase()}@planejamento-9cfd1.web.app`;
}

function profileRef(account) {
  return doc(db, 'carteiraUsuarios', account.uid);
}

async function readProfile(account) {
  const reference = profileRef(account);
  let snapshot;

  try {
    snapshot = await getDocFromServer(reference);
  } catch (error) {
    if (['permission-denied', 'firestore/permission-denied'].includes(error.code)) {
      throw new Error(
        `O Firestore bloqueou a leitura de ${reference.path}. Confira as regras publicadas.`,
      );
    }

    throw new Error(
      `Não foi possível consultar ${reference.path}. Confira a conexão e tente novamente.`,
    );
  }

  if (!snapshot.exists()) {
    throw new Error(`Documento ausente no Firestore: ${reference.path}`);
  }

  const profile = snapshot.data();
  const key = typeof profile.chave === 'string'
    ? profile.chave.trim().toUpperCase()
    : '';

  if (!KEY_PATTERN.test(key)) {
    throw new Error(
      `No documento ${reference.path}, preencha "chave" como texto com a chave do usuário.`,
    );
  }

  const expectedEmail = emailForKey(key);

  if (account.email?.toLowerCase() !== expectedEmail) {
    throw new Error(
      `No documento ${reference.path}, o campo "chave" não corresponde à conta do Authentication. `
      + `A chave cadastrada no perfil corresponde ao e-mail interno ${expectedEmail}.`,
    );
  }

  if (typeof profile.ativado !== 'boolean') {
    throw new Error(
      `No documento ${reference.path}, o campo "ativado" precisa ser booleano. `
      + 'Use false para uma conta em primeiro acesso.',
    );
  }

  if (typeof profile.admin !== 'boolean') {
    throw new Error(
      `No documento ${reference.path}, o campo "admin" precisa ser booleano. `
      + 'Use true para administrador ou false para usuário comum.',
    );
  }

  return {
    key,
    first: !profile.ativado,
    admin: profile.admin,
  };
}

export async function session() {
  await auth.authStateReady();

  const account = auth.currentUser;
  if (!account) return null;

  try {
    return await readProfile(account);
  } catch {
    // Volta à tela de login se uma sessão anterior estiver sem acesso.
    await signOut(auth);
    return null;
  }
}

export async function access(action, input) {
  if (action === 'logout') {
    await signOut(auth);
    return null;
  }

  if (action === 'register') {
    return register(input);
  }

  if (action === 'password') {
    return createPassword(input);
  }

  return login(input);
}

async function register(input) {
  const key = String(input.key ?? '').trim().toUpperCase();
  const password = String(input.password ?? '');

  if (!KEY_PATTERN.test(key)) {
    throw new Error('Informe uma chave válida.');
  }

  if (password.length < 6 || password.length > 128) {
    throw new Error('Use uma senha de 6 a 128 caracteres.');
  }

  if (password !== input.confirmation) {
    throw new Error('As senhas precisam ser iguais.');
  }

  let credential;

  try {
    credential = await createUserWithEmailAndPassword(
      auth,
      emailForKey(key),
      password,
    );
  } catch (error) {
    if (error.code === 'auth/email-already-in-use') {
      throw new Error('Essa chave já possui uma conta cadastrada.');
    }

    throw error;
  }

  try {
    await setDoc(profileRef(credential.user), {
      chave: key,
      admin: false,
      ativado: true,
    });

    return await readProfile(credential.user);

  } catch (error) {
    try {
      await credential.user.delete();
    } finally {
      await signOut(auth);
    }

    if (error.code === 'permission-denied') {
      throw new Error('Essa chave não foi liberada pelo administrador.');
    }

    throw error;
  }
}

async function login(input) {
  const key = String(input.key ?? '').trim().toUpperCase();

  if (!KEY_PATTERN.test(key)) {
    throw new Error('Informe uma chave válida.');
  }

  let credential;

  try {
    credential = await signInWithEmailAndPassword(
      auth,
      emailForKey(key),
      input.password,
    );
  } catch (error) {
    const invalidCredentials = [
      'auth/invalid-credential',
      'auth/invalid-login-credentials',
      'auth/user-not-found',
      'auth/wrong-password',
    ];

    if (invalidCredentials.includes(error.code)) {
      throw new Error('Chave, senha ou código inicial inválido.');
    }

    if (error.code === 'auth/operation-not-allowed') {
      throw new Error('Ative E-mail/senha no Firebase Authentication.');
    }

    if (error.code === 'auth/too-many-requests') {
      throw new Error('Muitas tentativas. Aguarde um pouco e tente novamente.');
    }

    if (error.code === 'auth/network-request-failed') {
      throw new Error('O navegador não conseguiu se conectar ao Firebase.');
    }

    throw error;
  }

  try {
    return await readProfile(credential.user);
  } catch (error) {
    await signOut(auth);
    throw error;
  }
}

async function createPassword(input) {
  const account = auth.currentUser;

  if (!account) {
    throw new Error('Volte ao login e entre novamente com sua chave.');
  }

  const profile = await readProfile(account);

  if (!profile.first) {
    throw new Error('Essa chave já foi ativada. Entre com a sua senha.');
  }

  const password = String(input.password ?? '');

  if (password !== input.confirmation) {
    throw new Error('As senhas precisam ser iguais.');
  }

  if (password.length < 4 || password.length > 128 || /^ativ-/i.test(password)) {
    throw new Error(
      'Use de 4 a 128 caracteres e escolha uma senha que não comece com ATIV-.',
    );
  }

  try {
    await updatePassword(account, password);
  } catch (error) {
    if (error.code === 'auth/requires-recent-login') {
      throw new Error('Volte ao login e entre novamente antes de criar a senha.');
    }

    throw error;
  }

  try {
    await account.getIdToken(true);
    await updateDoc(profileRef(account), { ativado: true });
  } catch {
    throw new Error(
      'A senha foi atualizada, mas o Firestore não confirmou a ativação. '
      + 'Se precisar entrar de novo, use a nova senha.',
    );
  }

  return { ...profile, first: false };
}

export function watchSource(onData, onError) {
  return onSnapshot(sourceRef, { includeMetadataChanges: true }, snapshot => {
    if (snapshot.metadata.hasPendingWrites) return;
    const source = snapshot.data();

    if (!source) {
      onData({ files: [] });
      return;
    }

    onData({
      ...source,
      files: Array.isArray(source.files) ? source.files : [],
      updated: source.updated?.toDate() ?? null,
    });
  }, onError);
}

export async function uploadSource(selectedFiles, onProgress = () => {}) {
  const maxFiles = 100;
  const maxBytes = 20 * 1024 * 1024;
  const partBytes = 192 * 1024;
  const partsPerBatch = 8;
  const size = selectedFiles.reduce((total, file) => total + file.size, 0);
  const sizeLabel = bytes => new Intl.NumberFormat('pt-BR', {
    maximumFractionDigits: 1,
  }).format(bytes / (1024 * 1024));

  if (!selectedFiles.length || !size) {
    throw new Error('Selecione uma pasta que contenha planilhas com dados.');
  }

  if (selectedFiles.length > maxFiles) {
    throw new Error(`A pasta tem ${selectedFiles.length} planilhas. O limite é de ${maxFiles}.`);
  }

  if (size > maxBytes) {
    throw new Error(`A pasta tem ${sizeLabel(size)} MB. O limite é de ${sizeLabel(maxBytes)} MB no total.`);
  }

  const name = selectedFiles[0].webkitRelativePath.split('/')[0];

  if (!name || name.length > 255 || selectedFiles.some(file => file.webkitRelativePath.length > 800)) {
    throw new Error('O nome da pasta ou de uma planilha é muito longo.');
  }

  let sent = 0;

  const report = (stage, detail = {}) => onProgress({
    stage, total: size, sent, count: selectedFiles.length, ...detail,
  });

  report('checking');

  const profile = await session();
  if (!profile?.admin || profile.first) {
    throw new Error('Somente administradores com acesso ativado podem enviar planilhas.');
  }

  const version = crypto.randomUUID();
  const files = [];

  let part = 0;
  let pendingParts = 0;
  let pendingBytes = 0;
  let batch = writeBatch(db);

  async function sendBatch() {
    if (!pendingParts) return;

    report('sending');
    await batch.commit();

    sent += pendingBytes;
    pendingBytes = 0;
    pendingParts = 0;
    batch = writeBatch(db);

    report('sending');
  }

  for (const [index, file] of selectedFiles.entries()) {
    const path = file.webkitRelativePath.split('/').slice(1).join('/');
    const firstPart = part;

    report('reading', { filename: file.name, index: index + 1 });

    for (let offset = 0; offset < file.size; offset += partBytes) {
      const buffer = await file.slice(offset, offset + partBytes).arrayBuffer();
      const bytes = new Uint8Array(buffer);
      const ref = doc(db, 'carteiraVersoes', version, 'partes', String(part));

      batch.set(ref, { dados: Bytes.fromUint8Array(bytes) });
      part++;
      pendingParts++;
      pendingBytes += bytes.length;

      if (pendingParts === partsPerBatch) {
        await sendBatch();
      }
    }

    files.push({ path, bytes: file.size, firstPart, parts: part - firstPart });
  }

  await sendBatch();
  report('publishing');

  await setDoc(doc(db, 'carteiraFonte', 'atual'), {
    name,
    version,
    files,
    updated: serverTimestamp(),
  });

  report('complete');
}