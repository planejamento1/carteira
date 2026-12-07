import { getApp } from 'https://www.gstatic.com/firebasejs/11.10.0/firebase-app.js';
import { getAuth } from 'https://www.gstatic.com/firebasejs/11.10.0/firebase-auth.js';
import {
  doc, getDocFromServer, getFirestore, runTransaction, serverTimestamp, setDoc,
} from 'https://www.gstatic.com/firebasejs/11.10.0/firebase-firestore.js';

const validHours = value => Number.isFinite(value) && value >= 0;
const validPeople = value => Number.isSafeInteger(value) && value >= 0;
const centerField = center => `ct-${center}`;

export function createNivelamentoPreferences(userKey, onChange, onStatus) {
  const id = `carteira-capacidade:${userKey}`;
  const touched = new Set();
  let local;
  let disposed = false;
  let revision = 0;

  try {
    local = JSON.parse(localStorage.getItem(id));
  } catch {
    local = null;
  }

  const settings = {
    hours: validHours(local?.hours) ? local.hours : null,
    people: new Map(Array.isArray(local?.people) ? local.people.filter(entry =>
      Array.isArray(entry) && typeof entry[0] === 'string' && validPeople(entry[1]),
    ) : []),
    selected: new Set(Array.isArray(local?.selected)
      ? local.selected.filter(center => typeof center === 'string')
      : []),
    area: typeof local?.area === 'string' ? local.area : '',

    save(field, center) {
      persist();
      if (!ref) return;

      const localRevision = ++revision;
      const stamp = serverTimestamp();
      const key = field === 'pessoas' ? centerField(center) : field;
      touched.add(key);

      const value = field === 'horas'
        ? this.hours
        : field === 'centros' ? [...this.selected]
          : field === 'area' ? this.area : { [key]: this.people.get(center) ?? null };

      tell('Salvando suas preferências…');

      ready.then(() => setDoc(ref, {
        [field]: value,
        atualizadoEm: stamp,
      }, { merge: true })).then(() => {
        if (localRevision === revision) tell('Preferências salvas na sua conta.');
      }).catch(() => {
        if (localRevision === revision) {
          tell('Não foi possível salvar na conta. Suas escolhas estão neste navegador.');
        }
      });
    },

    dispose() {
      disposed = true;
    },
  };

  const app = getApp();
  const firestore = getFirestore(app);
  const uid = getAuth(app).currentUser?.uid;
  const ref = uid ? doc(firestore, 'carteiraPreferenciasNivelamento', uid) : null;
  const ready = load();
  return settings;

  function tell(message) {
    if (!disposed) onStatus(message);
  }

  function persist() {
    try {
      localStorage.setItem(id, JSON.stringify({
        hours: settings.hours,
        people: [...settings.people],
        selected: [...settings.selected],
        area: settings.area,
      }));
    } catch {
      // O armazenamento na conta continua disponível.
    }
  }

  async function load() {
    if (!ref) return;

    try {
      const initial = {
        horas: settings.hours,
        pessoas: Object.fromEntries([...settings.people].map(([center, value]) => [centerField(center), value])),
        centros: [...settings.selected],
        area: settings.area,
      };

      const hasLocal = initial.horas !== null
        || initial.centros.length > 0
        || Object.keys(initial.pessoas).length > 0
        || Boolean(initial.area);

      const values = hasLocal
        ? await runTransaction(firestore, async transaction => {
          const snapshot = await transaction.get(ref);
          if (snapshot.exists()) return snapshot.data();

          transaction.set(ref, { ...initial, atualizadoEm: serverTimestamp() });
          return initial;
        })
        : (await getDocFromServer(ref)).data();

      if (disposed || !values) return;

      if (!touched.has('horas')) settings.hours = validHours(values.horas) ? values.horas : null;
      if (!touched.has('area')) settings.area = typeof values.area === 'string' ? values.area : '';
      if (!touched.has('centros')) {
        settings.selected = new Set(Array.isArray(values.centros)
          ? values.centros.filter(center => typeof center === 'string')
          : []);
      }

      for (const center of settings.people.keys()) {
        if (!touched.has(centerField(center))) settings.people.delete(center);
      }

      for (const [field, count] of Object.entries(values.pessoas ?? {})) {
        if (field.startsWith('ct-') && !touched.has(field) && validPeople(count)) {
          settings.people.set(field.slice(3), count);
        }
      }

      persist();
      onChange();

      if (!revision) tell('Preferências da sua conta carregadas.');
    } catch {
      if (!revision) tell('Não foi possível consultar as preferências da conta. Usando este navegador.');
    }
  }
}
