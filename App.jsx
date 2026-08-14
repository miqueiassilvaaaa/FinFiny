import { useState, useEffect, useMemo } from "react";
import { storage } from "./lib/storage";
import {
  ArrowDownCircle,
  ArrowUpCircle,
  Search,
  UtensilsCrossed,
  Car,
  PartyPopper,
  GraduationCap,
  MoreHorizontal,
  Trash2,
  User,
  Calendar,
  Wallet,
  Loader2,
  Camera,
  LogOut,
  Lock,
  Download,
} from "lucide-react";

const CATEGORIAS = [
  { id: "comida", label: "Comida", Icon: UtensilsCrossed },
  { id: "transporte", label: "Transporte", Icon: Car },
  { id: "lazer", label: "Lazer", Icon: PartyPopper },
  { id: "educacao", label: "Educação", Icon: GraduationCap },
  { id: "outros", label: "Outros", Icon: MoreHorizontal },
];

const MESES = [
  "janeiro", "fevereiro", "março", "abril", "maio", "junho",
  "julho", "agosto", "setembro", "outubro", "novembro", "dezembro",
];

// Login especial de administrador: enxerga o perfil e o extrato de todo mundo
// que já se cadastrou no app. A verificação abaixo roda no navegador, então
// não é uma autenticação "de verdade" — qualquer pessoa que abrir o código
// consegue ver esse usuário/senha. Use só entre pessoas de confiança.
const ADMIN_USUARIO = "epuser";
const ADMIN_SENHA = "Fi121999@";

function normalizarUsuario(u) {
  return u.trim().toLowerCase();
}

function hoje() {
  const d = new Date();
  const ano = d.getFullYear();
  const mes = String(d.getMonth() + 1).padStart(2, "0");
  const dia = String(d.getDate()).padStart(2, "0");
  return `${ano}-${mes}-${dia}`;
}

function formatoReal(v) {
  const n = Number(v) || 0;
  return n.toLocaleString("pt-BR", { style: "currency", currency: "BRL" });
}

function formatoDataCurta(iso) {
  const [y, m, d] = iso.split("-");
  return `${d}/${m}/${y.slice(2)}`;
}

function mesRefDe(iso) {
  const [y, m] = iso.split("-");
  return `${y}-${m}`;
}

function labelMes(mesRef) {
  const [y, m] = mesRef.split("-");
  return `${MESES[parseInt(m, 10) - 1]} de ${y}`;
}

function categoriaInfo(id) {
  return CATEGORIAS.find((c) => c.id === id) || CATEGORIAS[CATEGORIAS.length - 1];
}

function escaparXML(texto) {
  return String(texto)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function gerarLinhaXML(colunas) {
  const celulas = colunas
    .map(([valor, tipo]) => `<Cell><Data ss:Type="${tipo}">${escaparXML(valor)}</Data></Cell>`)
    .join("");
  return `<Row>${celulas}</Row>`;
}

function baixarExtratoXML(lista, nomeCompleto) {
  const linhas = [
    gerarLinhaXML([["Data", "String"], ["Valor", "String"], ["Tipo", "String"]]),
    ...lista.map((t) =>
      gerarLinhaXML([
        [formatoDataCurta(t.data), "String"],
        [t.valor.toFixed(2), "Number"],
        [t.tipo === "entrada" ? "Entrada" : "Saída", "String"],
      ])
    ),
  ].join("");

  const xml = `<?xml version="1.0"?>
<?mso-application progid="Excel.Sheet"?>
<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet"
 xmlns:o="urn:schemas-microsoft-com:office:office"
 xmlns:x="urn:schemas-microsoft-com:office:excel"
 xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">
 <Worksheet ss:Name="Extrato">
  <Table>
   ${linhas}
  </Table>
 </Worksheet>
</Workbook>`;

  const blob = new Blob([xml], { type: "application/vnd.ms-excel" });
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  const titulo = nomeCompleto ? nomeCompleto.trim() : "usuário";
  link.download = `extrato ${titulo}.xls`;
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
  URL.revokeObjectURL(url);
}

function redimensionarFoto(arquivo) {
  return new Promise((resolve, reject) => {
    const leitor = new FileReader();
    leitor.onerror = () => reject(new Error("Não consegui ler a imagem."));
    leitor.onload = () => {
      const img = new Image();
      img.onerror = () => reject(new Error("Imagem inválida."));
      img.onload = () => {
        const tamanho = 160;
        const canvas = document.createElement("canvas");
        canvas.width = tamanho;
        canvas.height = tamanho;
        const ctx = canvas.getContext("2d");
        const lado = Math.min(img.width, img.height);
        const sx = (img.width - lado) / 2;
        const sy = (img.height - lado) / 2;
        ctx.drawImage(img, sx, sy, lado, lado, 0, 0, tamanho, tamanho);
        resolve(canvas.toDataURL("image/jpeg", 0.85));
      };
      img.src = leitor.result;
    };
    leitor.readAsDataURL(arquivo);
  });
}

export default function App() {
  const [carregando, setCarregando] = useState(true);
  const [transacoes, setTransacoes] = useState([]);
  const [aba, setAba] = useState("entrada");
  const [salvando, setSalvando] = useState(false);

  // formulário entrada
  const [entValor, setEntValor] = useState("");
  const [entPessoa, setEntPessoa] = useState("");
  const [entReferente, setEntReferente] = useState("");
  const [entData, setEntData] = useState(hoje());

  // formulário saída
  const [saiValor, setSaiValor] = useState("");
  const [saiPessoa, setSaiPessoa] = useState("");
  const [saiCategoria, setSaiCategoria] = useState("comida");
  const [saiCategoriaCustom, setSaiCategoriaCustom] = useState("");
  const [saiDescricao, setSaiDescricao] = useState("");
  const [saiData, setSaiData] = useState(hoje());

  // filtros
  const [filtroPessoa, setFiltroPessoa] = useState("");
  const [filtroMes, setFiltroMes] = useState("");

  const [erro, setErro] = useState("");
  const [confirmacao, setConfirmacao] = useState("");

  // perfil
  const [perfilFoto, setPerfilFoto] = useState("");
  const [enviandoFoto, setEnviandoFoto] = useState(false);

  // autenticação
  const [carregandoConta, setCarregandoConta] = useState(true);
  const [contaSalva, setContaSalva] = useState(null);
  const [autenticado, setAutenticado] = useState(false);
  const [modoAdmin, setModoAdmin] = useState(false);
  const [modoAuth, setModoAuth] = useState("login"); // 'cadastro' | 'login'
  const [authNome, setAuthNome] = useState("");
  const [authSobrenome, setAuthSobrenome] = useState("");
  const [authUsuario, setAuthUsuario] = useState("");
  const [authSenha, setAuthSenha] = useState("");
  const [authErro, setAuthErro] = useState("");

  useEffect(() => {
    (async () => {
      // A sessão fica salva só neste dispositivo (armazenamento pessoal),
      // apenas dizendo QUEM está logado. Os dados de cada um (conta,
      // transações, perfil) ficam em armazenamento compartilhado, indexado
      // pelo nome de usuário, para o admin poder enxergar todo mundo.
      let usuarioDaSessao = "";
      try {
        const s = await storage.get("sessao", false);
        if (s && s.value) {
          const dados = JSON.parse(s.value);
          usuarioDaSessao = dados.usuario || "";
        }
      } catch (e) {
        // sem sessão salva, precisa logar
      }

      if (!usuarioDaSessao) {
        setCarregandoConta(false);
        setCarregando(false);
        return;
      }

      if (usuarioDaSessao === ADMIN_USUARIO) {
        setModoAdmin(true);
        setAutenticado(true);
        setCarregandoConta(false);
        setCarregando(false);
        return;
      }

      try {
        const c = await storage.get(`conta:${usuarioDaSessao}`, true);
        if (c && c.value) {
          const conta = JSON.parse(c.value);
          setContaSalva(conta);
          setAutenticado(true);
        }
      } catch (e) {
        // conta não encontrada, sessão ficou inválida
      } finally {
        setCarregandoConta(false);
      }

      try {
        const r = await storage.get(`transacoes:${usuarioDaSessao}`, true);
        if (r && r.value) {
          setTransacoes(JSON.parse(r.value));
        }
      } catch (e) {
        setTransacoes([]);
      } finally {
        setCarregando(false);
      }
      try {
        const p = await storage.get(`perfil:${usuarioDaSessao}`, true);
        if (p && p.value) {
          const dados = JSON.parse(p.value);
          setPerfilFoto(dados.foto || "");
        }
      } catch (e) {
        // sem perfil salvo ainda, tudo bem
      }
    })();
  }, []);

  async function persistirPerfil(foto) {
    if (!contaSalva) return;
    try {
      await storage.set(`perfil:${contaSalva.usuario}`, JSON.stringify({ foto }), true);
    } catch (e) {
      setErro("Não consegui salvar o perfil agora.");
    }
  }

  async function trocarFoto(e) {
    const arquivo = e.target.files && e.target.files[0];
    if (!arquivo) return;
    setEnviandoFoto(true);
    try {
      const dataUrl = await redimensionarFoto(arquivo);
      setPerfilFoto(dataUrl);
      await persistirPerfil(dataUrl);
    } catch (err) {
      setErro("Não consegui usar essa imagem.");
    } finally {
      setEnviandoFoto(false);
      e.target.value = "";
    }
  }

  async function enviarCadastro(e) {
    e.preventDefault();
    setAuthErro("");
    if (!authNome.trim()) return setAuthErro("Digite seu nome.");
    if (!authSobrenome.trim()) return setAuthErro("Digite seu sobrenome.");
    if (!authUsuario.trim()) return setAuthErro("Escolha um usuário.");
    if (!authSenha.trim()) return setAuthErro("Escolha uma senha.");

    const usuarioNormalizado = normalizarUsuario(authUsuario);
    if (usuarioNormalizado === ADMIN_USUARIO) {
      return setAuthErro("Esse nome de usuário não está disponível.");
    }

    const conta = {
      nome: authNome.trim(),
      sobrenome: authSobrenome.trim(),
      usuario: usuarioNormalizado,
      senha: authSenha,
    };
    try {
      const existente = await storage.get(`conta:${usuarioNormalizado}`, true).catch(() => null);
      if (existente && existente.value) {
        return setAuthErro("Esse usuário já existe. Tente entrar em vez de cadastrar.");
      }
      await storage.set(`conta:${usuarioNormalizado}`, JSON.stringify(conta), true);
      await storage.set("sessao", JSON.stringify({ usuario: usuarioNormalizado }), false);
      setContaSalva(conta);
      setTransacoes([]);
      setPerfilFoto("");
      setAutenticado(true);
      setAuthSenha("");
    } catch (e) {
      setAuthErro("Não consegui criar sua conta agora. Tente de novo.");
    }
  }

  async function enviarLogin(e) {
    e.preventDefault();
    setAuthErro("");
    if (!authUsuario.trim() || !authSenha.trim()) {
      return setAuthErro("Preencha usuário e senha.");
    }

    const usuarioNormalizado = normalizarUsuario(authUsuario);

    if (usuarioNormalizado === ADMIN_USUARIO && authSenha === ADMIN_SENHA) {
      try {
        await storage.set("sessao", JSON.stringify({ usuario: ADMIN_USUARIO }), false);
      } catch (e) {
        // segue mesmo se não conseguir salvar a sessão agora
      }
      setModoAdmin(true);
      setAutenticado(true);
      setAuthSenha("");
      return;
    }

    try {
      const c = await storage.get(`conta:${usuarioNormalizado}`, true);
      const conta = c && c.value ? JSON.parse(c.value) : null;
      if (conta && authSenha === conta.senha) {
        try {
          await storage.set("sessao", JSON.stringify({ usuario: usuarioNormalizado }), false);
        } catch (e) {
          // segue mesmo se não conseguir salvar a sessão agora
        }
        setContaSalva(conta);
        const [r, p] = await Promise.all([
          storage.get(`transacoes:${usuarioNormalizado}`, true).catch(() => null),
          storage.get(`perfil:${usuarioNormalizado}`, true).catch(() => null),
        ]);
        setTransacoes(r && r.value ? JSON.parse(r.value) : []);
        setPerfilFoto(p && p.value ? JSON.parse(p.value).foto || "" : "");
        setAutenticado(true);
        setAuthSenha("");
      } else {
        setAuthErro("Usuário ou senha incorretos.");
      }
    } catch (e) {
      setAuthErro("Usuário ou senha incorretos.");
    }
  }

  async function sair() {
    try {
      await storage.set("sessao", "", false);
    } catch (e) {
      // segue mesmo se não conseguir limpar a sessão agora
    }
    setAutenticado(false);
    setModoAdmin(false);
    setContaSalva(null);
    setTransacoes([]);
    setPerfilFoto("");
    setAuthUsuario("");
    setAuthSenha("");
  }

  const primeiroNome = contaSalva ? contaSalva.nome.trim().split(/\s+/)[0] : "";

  async function persistir(lista) {
    if (!contaSalva) return;
    setSalvando(true);
    try {
      await storage.set(`transacoes:${contaSalva.usuario}`, JSON.stringify(lista), true);
    } catch (e) {
      setErro("Não consegui salvar agora. Tente novamente.");
    } finally {
      setSalvando(false);
    }
  }

  function avisar(msg) {
    setConfirmacao(msg);
    setTimeout(() => setConfirmacao(""), 2200);
  }

  async function adicionarEntrada(e) {
    e.preventDefault();
    setErro("");
    const v = parseFloat(entValor.replace(",", "."));
    if (!v || v <= 0) return setErro("Coloque um valor válido.");
    if (!entPessoa.trim()) return setErro("Diga quem pagou.");
    if (!entReferente.trim()) return setErro("Diga referente a quê.");

    const nova = {
      id: crypto.randomUUID(),
      tipo: "entrada",
      valor: v,
      pessoa: entPessoa.trim(),
      referente: entReferente.trim(),
      data: entData,
      criadoEm: Date.now(),
    };
    const lista = [nova, ...transacoes];
    setTransacoes(lista);
    await persistir(lista);
    setEntValor("");
    setEntPessoa("");
    setEntReferente("");
    setEntData(hoje());
    avisar("Entrada lançada.");
  }

  async function adicionarSaida(e) {
    e.preventDefault();
    setErro("");
    const v = parseFloat(saiValor.replace(",", "."));
    if (!v || v <= 0) return setErro("Coloque um valor válido.");
    if (!saiPessoa.trim()) return setErro("Diga pra quem foi.");
    if (saiCategoria === "outros" && !saiCategoriaCustom.trim())
      return setErro("Escreva o que foi esse gasto.");

    const nova = {
      id: crypto.randomUUID(),
      tipo: "saida",
      valor: v,
      pessoa: saiPessoa.trim(),
      categoria: saiCategoria,
      categoriaCustom: saiCategoria === "outros" ? saiCategoriaCustom.trim() : "",
      descricao: saiDescricao.trim(),
      data: saiData,
      criadoEm: Date.now(),
    };
    const lista = [nova, ...transacoes];
    setTransacoes(lista);
    await persistir(lista);
    setSaiValor("");
    setSaiPessoa("");
    setSaiCategoria("comida");
    setSaiCategoriaCustom("");
    setSaiDescricao("");
    setSaiData(hoje());
    avisar("Saída lançada.");
  }

  async function excluir(id) {
    const lista = transacoes.filter((t) => t.id !== id);
    setTransacoes(lista);
    await persistir(lista);
  }

  const pessoasConhecidas = useMemo(() => {
    const s = new Set(transacoes.map((t) => t.pessoa));
    return Array.from(s).sort((a, b) => a.localeCompare(b, "pt-BR"));
  }, [transacoes]);

  const mesesConhecidos = useMemo(() => {
    const s = new Set(transacoes.map((t) => mesRefDe(t.data)));
    return Array.from(s).sort().reverse();
  }, [transacoes]);

  const listaFiltrada = useMemo(() => {
    return transacoes
      .filter((t) => (filtroPessoa ? t.pessoa === filtroPessoa : true))
      .filter((t) => (filtroMes ? mesRefDe(t.data) === filtroMes : true))
      .sort((a, b) => (a.data < b.data ? 1 : a.data > b.data ? -1 : b.criadoEm - a.criadoEm));
  }, [transacoes, filtroPessoa, filtroMes]);

  const totais = useMemo(() => {
    let entradas = 0, saidas = 0;
    const porCategoria = {};
    for (const t of listaFiltrada) {
      if (t.tipo === "entrada") entradas += t.valor;
      else {
        saidas += t.valor;
        const chave = t.categoria === "outros" ? `outros:${t.categoriaCustom}` : t.categoria;
        porCategoria[chave] = (porCategoria[chave] || 0) + t.valor;
      }
    }
    return { entradas, saidas, saldo: entradas - saidas, porCategoria };
  }, [listaFiltrada]);

  const resumoMesAtual = useMemo(() => {
    const agora = new Date();
    const mesRef = mesRefDe(hoje());
    const dia = agora.getDate();
    const totalEntrada = transacoes
      .filter((t) => t.tipo === "entrada" && mesRefDe(t.data) === mesRef && t.data <= hoje())
      .reduce((s, t) => s + t.valor, 0);
    const nomeMes = MESES[agora.getMonth()];
    const nomeMesCap = nomeMes.charAt(0).toUpperCase() + nomeMes.slice(1);
    return { totalEntrada, dia, nomeMesCap };
  }, [transacoes]);

  const tabs = [
    { id: "entrada", label: "Entrada", Icon: ArrowDownCircle },
    { id: "saida", label: "Saída", Icon: ArrowUpCircle },
    { id: "extrato", label: "Extrato", Icon: Search },
  ];

  if (carregandoConta) {
    return (
      <div className="min-h-screen w-full flex items-center justify-center bg-[#EFE9D8]">
        <Loader2 size={20} className="animate-spin text-[#5B5344]" />
      </div>
    );
  }

  if (!autenticado) {
    return (
      <TelaAutenticacao
        modo={modoAuth}
        setModo={setModoAuth}
        temConta={!!contaSalva}
        nome={authNome} setNome={setAuthNome}
        sobrenome={authSobrenome} setSobrenome={setAuthSobrenome}
        usuario={authUsuario} setUsuario={setAuthUsuario}
        senha={authSenha} setSenha={setAuthSenha}
        erro={authErro}
        onCadastrar={enviarCadastro}
        onLogin={enviarLogin}
      />
    );
  }

  if (modoAdmin) {
    return <PainelAdmin onSair={sair} />;
  }

  return (
    <div className="min-h-screen w-full flex justify-center bg-[#EFE9D8] px-3 py-6" style={{ fontFamily: "'Inter', ui-sans-serif, system-ui" }}>
      <style>{`
        @import url('https://fonts.googleapis.com/css2?family=Fraunces:opsz,wght@9..144,500;9..144,650;9..144,800&family=Inter:wght@400;500;600;700&family=IBM+Plex+Mono:wght@400;500;600&display=swap');
        .font-display { font-family: 'Fraunces', serif; }
        .font-mono-num { font-family: 'IBM Plex Mono', monospace; font-variant-numeric: tabular-nums; }
        .torn-edge {
          background-image: radial-gradient(circle at 6px 6px, #EFE9D8 6px, transparent 7px);
          background-size: 16px 12px;
          background-position: -2px -6px;
          background-repeat: repeat-x;
          height: 12px;
        }
        .dot-leader { border-bottom: 1px dotted #B7AD90; flex: 1; margin: 0 6px; height: 1px; transform: translateY(-4px); }
        input:focus, select:focus, textarea:focus, button:focus-visible {
          outline: 2px solid #B8860B; outline-offset: 2px;
        }
        ::selection { background: #B8860B44; }
      `}</style>

      <div className="w-full max-w-md">
        {/* Cabeçalho tipo recibo */}
        <div className="bg-[#22303C] text-[#F6F1E4] rounded-t-2xl px-6 pt-6 pb-8 relative shadow-lg">
          <div className="flex items-center gap-2 opacity-80 text-[11px] tracking-[0.2em] uppercase font-mono-num">
            <Wallet size={14} />
            <span>Livro-caixa pessoal</span>
          </div>

          <div className="flex items-center justify-between gap-3 mt-3">
            <div className="flex items-center gap-3 min-w-0">
              <label className="relative shrink-0 cursor-pointer group/avatar">
                <div className="w-12 h-12 rounded-full bg-[#F6F1E4]/10 border border-white/20 flex items-center justify-center overflow-hidden">
                  {perfilFoto ? (
                    <img src={perfilFoto} alt="Sua foto de perfil" className="w-full h-full object-cover" />
                  ) : enviandoFoto ? (
                    <Loader2 size={16} className="animate-spin opacity-70" />
                  ) : (
                    <User size={20} className="opacity-60" />
                  )}
                </div>
                <div className="absolute -bottom-0.5 -right-0.5 w-5 h-5 rounded-full bg-[#B8860B] flex items-center justify-center border-2 border-[#22303C] group-hover/avatar:scale-110 transition-transform">
                  <Camera size={10} />
                </div>
                <input type="file" accept="image/*" onChange={trocarFoto} className="sr-only" />
              </label>
              <span className="text-sm font-medium truncate">
                {contaSalva ? `${contaSalva.nome} ${contaSalva.sobrenome}` : ""}
              </span>
            </div>
            <button
              onClick={sair}
              className="flex items-center gap-1 text-[11px] opacity-70 hover:opacity-100 shrink-0"
            >
              <LogOut size={13} /> Sair
            </button>
          </div>

          <h1 className="font-display text-[26px] leading-tight mt-3" style={{ fontWeight: 650 }}>
            {primeiroNome ? `${primeiroNome}, ` : ""}como anda seu dinheiro?
          </h1>
          <div className="mt-5 flex items-end justify-between font-mono-num">
            <div>
              <div className="text-[11px] uppercase tracking-wider opacity-70">
                Entrou em {resumoMesAtual.nomeMesCap} · até dia {resumoMesAtual.dia}
              </div>
              <div className="text-3xl font-semibold text-[#8FD6B4]">
                {carregando ? "…" : formatoReal(resumoMesAtual.totalEntrada)}
              </div>
            </div>
            {salvando && <Loader2 size={16} className="animate-spin opacity-60" />}
          </div>
        </div>
        <div className="torn-edge" />

        {/* Corpo */}
        <div className="bg-[#FBF8EF] rounded-b-2xl shadow-lg px-5 pt-5 pb-6 -mt-px">
          {/* Abas */}
          <div className="flex gap-1 bg-[#EFE9D8] rounded-xl p-1 mb-5">
            {tabs.map((t) => (
              <button
                key={t.id}
                onClick={() => { setAba(t.id); setErro(""); }}
                style={aba === t.id ? { backgroundColor: "#22303C", color: "#F6F1E4" } : { color: "#5B5344" }}
                className="flex-1 flex items-center justify-center gap-1.5 text-sm font-medium py-2 rounded-lg transition-colors hover:bg-[#E3DCC5]"
              >
                <t.Icon size={15} />
                {t.label}
              </button>
            ))}
          </div>

          {confirmacao && (
            <div className="mb-4 text-sm text-[#2F6B4F] bg-[#2F6B4F14] border border-[#2F6B4F33] rounded-lg px-3 py-2">
              {confirmacao}
            </div>
          )}
          {erro && (
            <div className="mb-4 text-sm text-[#8B3A3A] bg-[#8B3A3A14] border border-[#8B3A3A33] rounded-lg px-3 py-2">
              {erro}
            </div>
          )}

          {aba === "entrada" && (
            <form onSubmit={adicionarEntrada} className="space-y-4">
              <Campo label="Valor recebido">
                <div className="flex items-center gap-2">
                  <span className="font-mono-num text-[#5B5344]">R$</span>
                  <input
                    type="text" inputMode="decimal" placeholder="0,00"
                    value={entValor} onChange={(e) => setEntValor(e.target.value)}
                    className="font-mono-num flex-1 bg-transparent text-lg text-[#22303C] border-b-2 border-[#D8CFAF] focus:border-[#2F6B4F] py-1 outline-none"
                  />
                </div>
              </Campo>
              <Campo label="Quem pagou">
                <CampoAutocomplete
                  placeholder="Nome da pessoa ou empresa" valor={entPessoa}
                  aoMudar={setEntPessoa} sugestoes={pessoasConhecidas}
                />
              </Campo>
              <Campo label="Referente a quê">
                <input
                  type="text" placeholder="Ex: venda, freela, aluguel..." value={entReferente}
                  onChange={(e) => setEntReferente(e.target.value)}
                  className="w-full bg-white border border-[#D8CFAF] rounded-lg px-3 py-2 text-[#22303C] outline-none"
                />
              </Campo>
              <Campo label="Data">
                <input
                  type="date" value={entData} onChange={(e) => setEntData(e.target.value)}
                  className="w-full bg-white border border-[#D8CFAF] rounded-lg px-3 py-2 text-[#22303C] font-mono-num outline-none"
                />
              </Campo>
              <div className="pt-2 -mx-5 px-5 pb-1 border-t border-[#E3DCC5]">
                <button
                  type="submit"
                  style={{ backgroundColor: "#2F6B4F", color: "#FFFFFF" }}
                  className="w-full font-bold text-base rounded-lg py-3.5 flex items-center justify-center gap-2 shadow-md hover:opacity-90 transition-opacity"
                >
                  <ArrowDownCircle size={19} /> Enviar entrada
                </button>
              </div>
            </form>
          )}

          {aba === "saida" && (
            <form onSubmit={adicionarSaida} className="space-y-4">
              <Campo label="Valor gasto">
                <div className="flex items-center gap-2">
                  <span className="font-mono-num text-[#5B5344]">R$</span>
                  <input
                    type="text" inputMode="decimal" placeholder="0,00"
                    value={saiValor} onChange={(e) => setSaiValor(e.target.value)}
                    className="font-mono-num flex-1 bg-transparent text-lg text-[#22303C] border-b-2 border-[#D8CFAF] focus:border-[#8B3A3A] py-1 outline-none"
                  />
                </div>
              </Campo>
              <Campo label="Categoria">
                <div className="grid grid-cols-3 gap-2">
                  {CATEGORIAS.map((c) => {
                    const selecionada = saiCategoria === c.id;
                    return (
                      <button
                        type="button" key={c.id} onClick={() => setSaiCategoria(c.id)}
                        style={
                          selecionada
                            ? { backgroundColor: "#8B3A3A", borderColor: "#8B3A3A", color: "#FFFFFF" }
                            : { backgroundColor: "#FFFFFF", borderColor: "#D8CFAF", color: "#5B5344" }
                        }
                        className="flex flex-col items-center gap-1 py-2.5 rounded-lg border text-xs font-medium transition-colors"
                      >
                        <c.Icon size={16} />
                        {c.label}
                      </button>
                    );
                  })}
                </div>
                {saiCategoria === "outros" && (
                  <input
                    type="text" placeholder="O que foi esse gasto? Ex: conserto do carro"
                    value={saiCategoriaCustom} onChange={(e) => setSaiCategoriaCustom(e.target.value)}
                    className="w-full mt-2 bg-white border border-[#D8CFAF] rounded-lg px-3 py-2 text-[#22303C] outline-none"
                  />
                )}
              </Campo>
              <Campo label="Pra quem">
                <CampoAutocomplete
                  placeholder="Nome da pessoa ou estabelecimento" valor={saiPessoa}
                  aoMudar={setSaiPessoa} sugestoes={pessoasConhecidas}
                />
              </Campo>
              <Campo label="Descrição (opcional)">
                <textarea
                  placeholder="Algum detalhe a mais..." value={saiDescricao} rows={2}
                  onChange={(e) => setSaiDescricao(e.target.value)}
                  className="w-full bg-white border border-[#D8CFAF] rounded-lg px-3 py-2 text-[#22303C] outline-none resize-none"
                />
              </Campo>
              <Campo label="Data">
                <input
                  type="date" value={saiData} onChange={(e) => setSaiData(e.target.value)}
                  className="w-full bg-white border border-[#D8CFAF] rounded-lg px-3 py-2 text-[#22303C] font-mono-num outline-none"
                />
              </Campo>
              <div className="pt-2 -mx-5 px-5 pb-1 border-t border-[#E3DCC5]">
                <button
                  type="submit"
                  style={{ backgroundColor: "#8B3A3A", color: "#FFFFFF" }}
                  className="w-full font-bold text-base rounded-lg py-3.5 flex items-center justify-center gap-2 shadow-md hover:opacity-90 transition-opacity"
                >
                  <ArrowUpCircle size={19} /> Enviar saída
                </button>
              </div>
            </form>
          )}

          {aba === "extrato" && (
            <div>
              <div className="grid grid-cols-2 gap-2 mb-4">
                <Campo label="Pessoa" small>
                  <select
                    value={filtroPessoa} onChange={(e) => setFiltroPessoa(e.target.value)}
                    className="w-full bg-white border border-[#D8CFAF] rounded-lg px-2 py-2 text-sm text-[#22303C] outline-none"
                  >
                    <option value="">Todas</option>
                    {pessoasConhecidas.map((p) => <option key={p} value={p}>{p}</option>)}
                  </select>
                </Campo>
                <Campo label="Mês" small>
                  <select
                    value={filtroMes} onChange={(e) => setFiltroMes(e.target.value)}
                    className="w-full bg-white border border-[#D8CFAF] rounded-lg px-2 py-2 text-sm text-[#22303C] outline-none"
                  >
                    <option value="">Todos</option>
                    {mesesConhecidos.map((m) => <option key={m} value={m}>{labelMes(m)}</option>)}
                  </select>
                </Campo>
              </div>

              <button
                type="button"
                onClick={() => baixarExtratoXML(listaFiltrada, `${contaSalva?.nome || ""} ${contaSalva?.sobrenome || ""}`)}
                disabled={listaFiltrada.length === 0}
                style={
                  listaFiltrada.length === 0
                    ? { backgroundColor: "#D8CFAF", color: "#8A8064" }
                    : { backgroundColor: "#B8860B", color: "#FFFFFF" }
                }
                className="w-full font-semibold text-sm rounded-lg py-2.5 mb-4 flex items-center justify-center gap-2 shadow-sm hover:opacity-90 transition-opacity disabled:cursor-not-allowed"
              >
                <Download size={16} /> Baixar planilha (Excel)
              </button>

              {/* Resumo do filtro atual */}
              <div className="bg-[#22303C] text-[#F6F1E4] rounded-xl px-4 py-3 mb-4 font-mono-num text-sm">
                <div className="flex justify-between py-0.5">
                  <span className="opacity-70">entrou</span>
                  <span className="text-[#8FD6B4]">{formatoReal(totais.entradas)}</span>
                </div>
                <div className="flex justify-between py-0.5">
                  <span className="opacity-70">saiu</span>
                  <span className="text-[#E8A0A0]">{formatoReal(totais.saidas)}</span>
                </div>
                <div className="flex justify-between py-0.5 border-t border-white/15 mt-1 pt-1.5">
                  <span className="opacity-70">saldo do filtro</span>
                  <span className={totais.saldo >= 0 ? "text-[#8FD6B4]" : "text-[#E8A0A0]"}>{formatoReal(totais.saldo)}</span>
                </div>
                {filtroPessoa && (
                  <div className="text-[11px] opacity-60 mt-1.5">
                    {filtroMes ? `Pago a ${filtroPessoa} em ${labelMes(filtroMes)}` : `Total com ${filtroPessoa}`}
                  </div>
                )}
              </div>

              {Object.keys(totais.porCategoria).length > 0 && (
                <div className="mb-4 space-y-1.5">
                  <div className="text-[11px] uppercase tracking-wider text-[#8A8064] font-medium">Saídas por categoria</div>
                  {Object.entries(totais.porCategoria).sort((a, b) => b[1] - a[1]).map(([chave, v]) => {
                    const [catId, custom] = chave.split(":");
                    const info = categoriaInfo(catId);
                    const label = catId === "outros" ? custom : info.label;
                    return (
                      <div key={chave} className="flex items-center text-sm text-[#3A3527]">
                        <info.Icon size={14} className="text-[#8B3A3A] mr-1.5 shrink-0" />
                        <span>{label}</span>
                        <span className="dot-leader" />
                        <span className="font-mono-num">{formatoReal(v)}</span>
                      </div>
                    );
                  })}
                </div>
              )}

              <div className="text-[11px] uppercase tracking-wider text-[#8A8064] font-medium mb-2">
                Lançamentos {listaFiltrada.length > 0 && `(${listaFiltrada.length})`}
              </div>

              {carregando ? (
                <div className="text-center text-sm text-[#8A8064] py-8 flex items-center justify-center gap-2">
                  <Loader2 size={16} className="animate-spin" /> Carregando...
                </div>
              ) : listaFiltrada.length === 0 ? (
                <div className="text-center text-sm text-[#8A8064] py-8">
                  Nada por aqui ainda. Lance uma entrada ou saída para começar.
                </div>
              ) : (
                <ul className="space-y-2">
                  {listaFiltrada.map((t) => (
                    <li key={t.id} className="bg-white border border-[#E3DCC5] rounded-lg px-3 py-2.5 group">
                      <div className="flex items-start justify-between gap-2">
                        <div className="flex items-start gap-2 min-w-0">
                          {t.tipo === "entrada" ? (
                            <ArrowDownCircle size={16} className="text-[#2F6B4F] mt-0.5 shrink-0" />
                          ) : (
                            <ArrowUpCircle size={16} className="text-[#8B3A3A] mt-0.5 shrink-0" />
                          )}
                          <div className="min-w-0">
                            <div className="text-sm font-medium text-[#22303C] truncate">
                              {t.tipo === "entrada" ? t.referente : (t.categoria === "outros" ? t.categoriaCustom : categoriaInfo(t.categoria).label)}
                            </div>
                            <div className="flex items-center gap-1 text-xs text-[#8A8064] mt-0.5">
                              <User size={11} /> {t.pessoa}
                              <span className="mx-1">·</span>
                              <Calendar size={11} /> {formatoDataCurta(t.data)}
                            </div>
                            {t.tipo === "saida" && t.descricao && (
                              <div className="text-xs text-[#5B5344] mt-1">{t.descricao}</div>
                            )}
                          </div>
                        </div>
                        <div className="flex items-center gap-2 shrink-0">
                          <span className={`font-mono-num text-sm font-semibold ${t.tipo === "entrada" ? "text-[#2F6B4F]" : "text-[#8B3A3A]"}`}>
                            {t.tipo === "entrada" ? "+" : "−"}{formatoReal(t.valor)}
                          </span>
                          <button
                            onClick={() => excluir(t.id)}
                            aria-label="Excluir lançamento"
                            className="text-[#B7AD90] hover:text-[#8B3A3A] opacity-0 group-hover:opacity-100 transition-opacity"
                          >
                            <Trash2 size={15} />
                          </button>
                        </div>
                      </div>
                    </li>
                  ))}
                </ul>
              )}
            </div>
          )}
        </div>

        <p className="text-center text-[11px] text-[#8A8064] mt-4">
          Seus lançamentos ficam salvos neste dispositivo.
        </p>
      </div>
    </div>
  );
}

function Campo({ label, children, small }) {
  return (
    <label className="block">
      <span className={`block ${small ? "text-[11px]" : "text-xs"} font-medium text-[#5B5344] mb-1`}>{label}</span>
      {children}
    </label>
  );
}

// Campo de texto com sugestões de nomes já usados antes (ex: ao digitar "m",
// sugere "Mickey da Silva" se essa pessoa já apareceu em algum lançamento).
function CampoAutocomplete({ valor, aoMudar, sugestoes, placeholder }) {
  const [aberto, setAberto] = useState(false);

  const filtradas = useMemo(() => {
    const alvo = valor.trim().toLowerCase();
    if (!alvo) return sugestoes.slice(0, 6);
    const comecaCom = [];
    const contem = [];
    for (const nome of sugestoes) {
      const nomeLower = nome.toLowerCase();
      if (nomeLower === alvo) continue; // já é exatamente isso, não precisa sugerir
      if (nomeLower.startsWith(alvo)) comecaCom.push(nome);
      else if (nomeLower.includes(alvo)) contem.push(nome);
    }
    return [...comecaCom, ...contem].slice(0, 6);
  }, [valor, sugestoes]);

  function escolher(nome) {
    aoMudar(nome);
    setAberto(false);
  }

  return (
    <div className="relative">
      <input
        type="text"
        placeholder={placeholder}
        value={valor}
        onChange={(e) => { aoMudar(e.target.value); setAberto(true); }}
        onFocus={() => setAberto(true)}
        onBlur={() => setTimeout(() => setAberto(false), 120)}
        autoComplete="off"
        className="w-full bg-white border border-[#D8CFAF] rounded-lg px-3 py-2 text-[#22303C] outline-none"
      />
      {aberto && filtradas.length > 0 && (
        <ul className="absolute z-10 left-0 right-0 mt-1 bg-white border border-[#D8CFAF] rounded-lg shadow-lg max-h-44 overflow-auto">
          {filtradas.map((nome) => (
            <li key={nome}>
              <button
                type="button"
                onMouseDown={(e) => { e.preventDefault(); escolher(nome); }}
                className="w-full text-left px-3 py-2 text-sm text-[#22303C] hover:bg-[#EFE9D8]"
              >
                {nome}
              </button>
            </li>
          ))}
        </ul>
      )}
    </div>
  );
}

function TelaAutenticacao({
  modo, setModo, temConta,
  nome, setNome, sobrenome, setSobrenome, usuario, setUsuario, senha, setSenha,
  erro, onCadastrar, onLogin,
}) {
  const ehCadastro = modo === "cadastro";

  return (
    <div className="min-h-screen w-full flex justify-center items-center bg-[#EFE9D8] px-3 py-6" style={{ fontFamily: "'Inter', ui-sans-serif, system-ui" }}>
      <style>{`
        @import url('https://fonts.googleapis.com/css2?family=Fraunces:opsz,wght@9..144,500;9..144,650;9..144,800&family=Inter:wght@400;500;600;700&family=IBM+Plex+Mono:wght@400;500;600&display=swap');
        .font-display { font-family: 'Fraunces', serif; }
        input:focus, button:focus-visible { outline: 2px solid #B8860B; outline-offset: 2px; }
      `}</style>
      <div className="w-full max-w-sm">
        <div className="bg-[#22303C] text-[#F6F1E4] rounded-t-2xl px-6 pt-6 pb-7 shadow-lg text-center">
          <div className="flex items-center justify-center gap-2 opacity-80 text-[11px] tracking-[0.2em] uppercase">
            <Wallet size={14} />
            <span>Livro-caixa pessoal</span>
          </div>
          <h1 className="font-display text-[26px] leading-tight mt-2" style={{ fontWeight: 650 }}>
            {ehCadastro ? "Criar sua conta" : "Bem-vindo de volta"}
          </h1>
        </div>

        <div className="bg-[#FBF8EF] px-6 pt-5">
          <div className="flex gap-1 bg-[#EFE9D8] rounded-xl p-1">
            <button
              type="button"
              onClick={() => setModo("login")}
              style={!ehCadastro ? { backgroundColor: "#22303C", color: "#F6F1E4" } : { color: "#5B5344" }}
              className="flex-1 text-sm font-medium py-2 rounded-lg transition-colors hover:bg-[#E3DCC5]"
            >
              Entrar
            </button>
            <button
              type="button"
              onClick={() => setModo("cadastro")}
              style={ehCadastro ? { backgroundColor: "#22303C", color: "#F6F1E4" } : { color: "#5B5344" }}
              className="flex-1 text-sm font-medium py-2 rounded-lg transition-colors hover:bg-[#E3DCC5]"
            >
              Cadastrar
            </button>
          </div>
        </div>

        <form
          onSubmit={ehCadastro ? onCadastrar : onLogin}
          className="bg-[#FBF8EF] rounded-b-2xl shadow-lg px-6 pt-5 pb-6 space-y-4"
        >
          {erro && (
            <div className="text-sm text-[#8B3A3A] bg-[#8B3A3A14] border border-[#8B3A3A33] rounded-lg px-3 py-2">
              {erro}
            </div>
          )}

          {ehCadastro && (
            <>
              <Campo label="Nome">
                <input
                  type="text" value={nome} onChange={(e) => setNome(e.target.value)}
                  placeholder="Maria" autoComplete="given-name"
                  className="w-full bg-white border border-[#D8CFAF] rounded-lg px-3 py-2 text-[#22303C] outline-none"
                />
              </Campo>
              <Campo label="Sobrenome">
                <input
                  type="text" value={sobrenome} onChange={(e) => setSobrenome(e.target.value)}
                  placeholder="Souza" autoComplete="family-name"
                  className="w-full bg-white border border-[#D8CFAF] rounded-lg px-3 py-2 text-[#22303C] outline-none"
                />
              </Campo>
            </>
          )}

          <Campo label="Usuário">
            <input
              type="text" value={usuario} onChange={(e) => setUsuario(e.target.value)}
              placeholder="seu usuário" autoComplete="username"
              className="w-full bg-white border border-[#D8CFAF] rounded-lg px-3 py-2 text-[#22303C] outline-none"
            />
          </Campo>
          <Campo label="Senha">
            <div className="flex items-center gap-2 bg-white border border-[#D8CFAF] rounded-lg px-3">
              <Lock size={14} className="text-[#8A8064] shrink-0" />
              <input
                type="password" value={senha} onChange={(e) => setSenha(e.target.value)}
                placeholder="••••••••" autoComplete={ehCadastro ? "new-password" : "current-password"}
                className="w-full py-2 bg-transparent text-[#22303C] outline-none"
              />
            </div>
          </Campo>

          <button
            type="submit"
            style={{ backgroundColor: "#22303C", color: "#FFFFFF" }}
            className="w-full font-bold text-base rounded-lg py-3 mt-1 shadow-md hover:opacity-90 transition-opacity"
          >
            {ehCadastro ? "Criar conta e entrar" : "Entrar"}
          </button>
        </form>
      </div>
    </div>
  );
}

function PainelAdmin({ onSair }) {
  const [carregando, setCarregando] = useState(true);
  const [usuarios, setUsuarios] = useState([]); // [{usuario, nome, sobrenome}]
  const [erro, setErro] = useState("");

  const [usuarioSelecionado, setUsuarioSelecionado] = useState(null);
  const [carregandoDetalhe, setCarregandoDetalhe] = useState(false);
  const [transacoesUsuario, setTransacoesUsuario] = useState([]);
  const [fotoUsuario, setFotoUsuario] = useState("");

  useEffect(() => {
    (async () => {
      try {
        const lista = await storage.list("conta:", true);
        const chaves = (lista && lista.keys) || [];
        const contas = await Promise.all(
          chaves.map(async (chave) => {
            try {
              const r = await storage.get(chave, true);
              return r && r.value ? JSON.parse(r.value) : null;
            } catch (e) {
              return null;
            }
          })
        );
        const validas = contas
          .filter(Boolean)
          .sort((a, b) => `${a.nome} ${a.sobrenome}`.localeCompare(`${b.nome} ${b.sobrenome}`, "pt-BR"));
        setUsuarios(validas);
      } catch (e) {
        setErro("Não consegui carregar a lista de usuários.");
      } finally {
        setCarregando(false);
      }
    })();
  }, []);

  async function abrirUsuario(conta) {
    setUsuarioSelecionado(conta);
    setCarregandoDetalhe(true);
    try {
      const [r, p] = await Promise.all([
        storage.get(`transacoes:${conta.usuario}`, true).catch(() => null),
        storage.get(`perfil:${conta.usuario}`, true).catch(() => null),
      ]);
      setTransacoesUsuario(r && r.value ? JSON.parse(r.value) : []);
      setFotoUsuario(p && p.value ? JSON.parse(p.value).foto || "" : "");
    } catch (e) {
      setTransacoesUsuario([]);
      setFotoUsuario("");
    } finally {
      setCarregandoDetalhe(false);
    }
  }

  const totaisUsuario = useMemo(() => {
    let entradas = 0, saidas = 0;
    for (const t of transacoesUsuario) {
      if (t.tipo === "entrada") entradas += t.valor;
      else saidas += t.valor;
    }
    return { entradas, saidas, saldo: entradas - saidas };
  }, [transacoesUsuario]);

  const listaOrdenada = useMemo(() => {
    return [...transacoesUsuario].sort((a, b) =>
      a.data < b.data ? 1 : a.data > b.data ? -1 : b.criadoEm - a.criadoEm
    );
  }, [transacoesUsuario]);

  return (
    <div className="min-h-screen w-full flex justify-center bg-[#EFE9D8] px-3 py-6" style={{ fontFamily: "'Inter', ui-sans-serif, system-ui" }}>
      <style>{`
        @import url('https://fonts.googleapis.com/css2?family=Fraunces:opsz,wght@9..144,500;9..144,650;9..144,800&family=Inter:wght@400;500;600;700&family=IBM+Plex+Mono:wght@400;500;600&display=swap');
        .font-display { font-family: 'Fraunces', serif; }
        .font-mono-num { font-family: 'IBM Plex Mono', monospace; font-variant-numeric: tabular-nums; }
        button:focus-visible { outline: 2px solid #B8860B; outline-offset: 2px; }
      `}</style>

      <div className="w-full max-w-md">
        <div className="bg-[#22303C] text-[#F6F1E4] rounded-t-2xl px-6 pt-6 pb-7 shadow-lg">
          <div className="flex items-center justify-between gap-3">
            <div className="flex items-center gap-2 opacity-80 text-[11px] tracking-[0.2em] uppercase">
              <Lock size={14} />
              <span>Painel do administrador</span>
            </div>
            <button onClick={onSair} className="flex items-center gap-1 text-[11px] opacity-70 hover:opacity-100 shrink-0">
              <LogOut size={13} /> Sair
            </button>
          </div>
          <h1 className="font-display text-[24px] leading-tight mt-2" style={{ fontWeight: 650 }}>
            {usuarioSelecionado ? `${usuarioSelecionado.nome} ${usuarioSelecionado.sobrenome}` : "Todos os perfis"}
          </h1>
        </div>

        <div className="bg-[#FBF8EF] rounded-b-2xl shadow-lg px-5 pt-5 pb-6">
          {erro && (
            <div className="mb-4 text-sm text-[#8B3A3A] bg-[#8B3A3A14] border border-[#8B3A3A33] rounded-lg px-3 py-2">
              {erro}
            </div>
          )}

          {!usuarioSelecionado ? (
            carregando ? (
              <div className="text-center text-sm text-[#8A8064] py-8 flex items-center justify-center gap-2">
                <Loader2 size={16} className="animate-spin" /> Carregando usuários...
              </div>
            ) : usuarios.length === 0 ? (
              <div className="text-center text-sm text-[#8A8064] py-8">
                Ninguém se cadastrou no app ainda.
              </div>
            ) : (
              <ul className="space-y-2">
                {usuarios.map((u) => (
                  <li key={u.usuario}>
                    <button
                      onClick={() => abrirUsuario(u)}
                      className="w-full flex items-center gap-3 bg-white border border-[#E3DCC5] rounded-lg px-3 py-3 text-left hover:border-[#B8860B] transition-colors"
                    >
                      <div className="w-9 h-9 rounded-full bg-[#EFE9D8] flex items-center justify-center shrink-0">
                        <User size={16} className="text-[#5B5344]" />
                      </div>
                      <div className="min-w-0">
                        <div className="text-sm font-medium text-[#22303C] truncate">{u.nome} {u.sobrenome}</div>
                        <div className="text-xs text-[#8A8064] truncate">usuário: {u.usuario}</div>
                      </div>
                    </button>
                  </li>
                ))}
              </ul>
            )
          ) : (
            <div>
              <button
                onClick={() => setUsuarioSelecionado(null)}
                className="text-xs text-[#5B5344] mb-4 hover:text-[#22303C]"
              >
                ← Voltar para todos os perfis
              </button>

              {carregandoDetalhe ? (
                <div className="text-center text-sm text-[#8A8064] py-8 flex items-center justify-center gap-2">
                  <Loader2 size={16} className="animate-spin" /> Carregando extrato...
                </div>
              ) : (
                <>
                  {fotoUsuario && (
                    <img src={fotoUsuario} alt="" className="w-14 h-14 rounded-full object-cover mb-4" />
                  )}

                  <button
                    type="button"
                    onClick={() =>
                      baixarExtratoXML(listaOrdenada, `${usuarioSelecionado.nome} ${usuarioSelecionado.sobrenome}`)
                    }
                    disabled={listaOrdenada.length === 0}
                    style={
                      listaOrdenada.length === 0
                        ? { backgroundColor: "#D8CFAF", color: "#8A8064" }
                        : { backgroundColor: "#B8860B", color: "#FFFFFF" }
                    }
                    className="w-full font-semibold text-sm rounded-lg py-2.5 mb-4 flex items-center justify-center gap-2 shadow-sm hover:opacity-90 transition-opacity disabled:cursor-not-allowed"
                  >
                    <Download size={16} /> Baixar planilha (Excel)
                  </button>

                  <div className="bg-[#22303C] text-[#F6F1E4] rounded-xl px-4 py-3 mb-4 font-mono-num text-sm">
                    <div className="flex justify-between py-0.5">
                      <span className="opacity-70">entrou</span>
                      <span className="text-[#8FD6B4]">{formatoReal(totaisUsuario.entradas)}</span>
                    </div>
                    <div className="flex justify-between py-0.5">
                      <span className="opacity-70">saiu</span>
                      <span className="text-[#E8A0A0]">{formatoReal(totaisUsuario.saidas)}</span>
                    </div>
                    <div className="flex justify-between py-0.5 border-t border-white/15 mt-1 pt-1.5">
                      <span className="opacity-70">saldo</span>
                      <span className={totaisUsuario.saldo >= 0 ? "text-[#8FD6B4]" : "text-[#E8A0A0]"}>
                        {formatoReal(totaisUsuario.saldo)}
                      </span>
                    </div>
                  </div>

                  <div className="text-[11px] uppercase tracking-wider text-[#8A8064] font-medium mb-2">
                    Lançamentos {listaOrdenada.length > 0 && `(${listaOrdenada.length})`}
                  </div>

                  {listaOrdenada.length === 0 ? (
                    <div className="text-center text-sm text-[#8A8064] py-8">Sem lançamentos ainda.</div>
                  ) : (
                    <ul className="space-y-2">
                      {listaOrdenada.map((t) => (
                        <li key={t.id} className="bg-white border border-[#E3DCC5] rounded-lg px-3 py-2.5">
                          <div className="flex items-start justify-between gap-2">
                            <div className="flex items-start gap-2 min-w-0">
                              {t.tipo === "entrada" ? (
                                <ArrowDownCircle size={16} className="text-[#2F6B4F] mt-0.5 shrink-0" />
                              ) : (
                                <ArrowUpCircle size={16} className="text-[#8B3A3A] mt-0.5 shrink-0" />
                              )}
                              <div className="min-w-0">
                                <div className="text-sm font-medium text-[#22303C] truncate">
                                  {t.tipo === "entrada" ? t.referente : (t.categoria === "outros" ? t.categoriaCustom : categoriaInfo(t.categoria).label)}
                                </div>
                                <div className="flex items-center gap-1 text-xs text-[#8A8064] mt-0.5">
                                  <User size={11} /> {t.pessoa}
                                  <span className="mx-1">·</span>
                                  <Calendar size={11} /> {formatoDataCurta(t.data)}
                                </div>
                              </div>
                            </div>
                            <span className={`font-mono-num text-sm font-semibold shrink-0 ${t.tipo === "entrada" ? "text-[#2F6B4F]" : "text-[#8B3A3A]"}`}>
                              {t.tipo === "entrada" ? "+" : "−"}{formatoReal(t.valor)}
                            </span>
                          </div>
                        </li>
                      ))}
                    </ul>
                  )}
                </>
              )}
            </div>
          )}
        </div>
      </div>
    </div>
  );
}
