// Reimplementação da API window.storage (usada nos artifacts da Claude)
// usando localStorage do navegador. Mantém a mesma assinatura das funções
// (get, set, delete, list — todas assíncronas) para que o restante do
// código (App.jsx) não precisasse mudar quase nada.
//
// Importante: localStorage é por navegador/dispositivo, não por "usuário
// que está acessando o app". Ou seja, "shared" e "personal" convivem no
// mesmo localStorage do visitante — não há isolamento real entre pessoas
// diferentes como havia no armazenamento dos artifacts. Isso é esperado
// para uma aplicação local/standalone como essa.

const NAMESPACE = "controle-financeiro";

function chaveCompleta(key, shared) {
  return `${NAMESPACE}:${shared ? "shared" : "personal"}:${key}`;
}

function prefixoCompleto(prefix, shared) {
  return `${NAMESPACE}:${shared ? "shared" : "personal"}:${prefix || ""}`;
}

export const storage = {
  async get(key, shared = false) {
    const raw = window.localStorage.getItem(chaveCompleta(key, shared));
    if (raw === null) {
      // Mesmo comportamento do window.storage original: chave inexistente
      // lança erro em vez de retornar null.
      throw new Error(`Chave não encontrada: ${key}`);
    }
    return { key, value: raw, shared };
  },

  async set(key, value, shared = false) {
    try {
      window.localStorage.setItem(chaveCompleta(key, shared), value);
      return { key, value, shared };
    } catch (e) {
      return null;
    }
  },

  async delete(key, shared = false) {
    try {
      window.localStorage.removeItem(chaveCompleta(key, shared));
      return { key, deleted: true, shared };
    } catch (e) {
      return null;
    }
  },

  async list(prefix = "", shared = false) {
    const alvo = prefixoCompleto(prefix, shared);
    const base = prefixoCompleto("", shared);
    const keys = [];
    for (let i = 0; i < window.localStorage.length; i++) {
      const k = window.localStorage.key(i);
      if (k && k.startsWith(alvo)) {
        keys.push(k.slice(base.length));
      }
    }
    return { keys, prefix, shared };
  },
};
