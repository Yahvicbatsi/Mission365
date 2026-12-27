/* ---------- BIBLE ---------- */
const BOOKS = [["Gen","Genèse"],["Exod","Exode"],["Lev","Lévitique"],["Num","Nombres"],["Deut","Deutéronome"],["Josh","Josué"],["Judg","Juges"],["Ruth","Ruth"],["1Sam","1 Samuel"],["2Sam","2 Samuel"],["1Kgs","1 Rois"],["2Kgs","2 Rois"],["1Chr","1 Chroniques"],["2Chr","2 Chroniques"],["Ezra","Esdras"],["Neh","Néhémie"],["Esth","Esther"],["Job","Job"],["Ps","Psaumes"],["Prov","Proverbes"],["Eccl","Ecclésiaste"],["Song","Cantique des Cantiques"],["Isa","Ésaïe"],["Jer","Jérémie"],["Lam","Lamentations"],["Ezek","Ézéchiel"],["Dan","Daniel"],["Hos","Osée"],["Joel","Joël"],["Amos","Amos"],["Obad","Abdias"],["Jonah","Jonas"],["Mic","Michée"],["Nah","Nahum"],["Hab","Habacuc"],["Zeph","Sophonie"],["Hag","Aggée"],["Zech","Zacharie"],["Mal","Malachie"],["Matt","Matthieu"],["Mark","Marc"],["Luke","Luc"],["John","Jean"],["Acts","Actes"],["Rom","Romains"],["1Cor","1 Corinthiens"],["2Cor","2 Corinthiens"],["Gal","Galates"],["Eph","Éphésiens"],["Phil","Philippiens"],["Col","Colossiens"],["1Thess","1 Thessaloniciens"],["2Thess","2 Thessaloniciens"],["1Tim","1 Timothée"],["2Tim","2 Timothée"],["Titus","Tite"],["Phlm","Philémon"],["Heb","Hébreux"],["Jas","Jacques"],["1Pet","1 Pierre"],["2Pet","2 Pierre"],["1John","1 Jean"],["2John","2 Jean"],["3John","3 Jean"],["Jude","Jude"],["Rev","Apocalypse"]];
const BIDX = Object.fromEntries(BOOKS.map((b, i) => [b[0], i]));
const CATALOG = [["lsg", "fr", "Louis Segond 1910"], ["darby-fr", "fr", "Darby (français)"], ["martin1744", "fr", "Martin 1744"], ["kjv", "en", "King James (anglais)"], ["web", "en", "World English Bible"]];
const THEMES = [
  ["Peur et inquiétude", ["Isa 41:10", "Ps 23:4", "2Tim 1:7"]], ["Épreuve et consolation", ["Ps 34:19", "Rom 8:28", "Matt 5:4"]],
  ["Sagesse et décisions", ["Jas 1:5", "Prov 3:5-6", "Prov 9:10"]], ["Paix", ["Phil 4:6-7", "John 14:27", "Isa 26:3"]],
  ["Pardon", ["1John 1:9", "Ps 103:12", "Matt 6:14"]], ["Salut", ["John 3:16", "Rom 10:9", "Eph 2:8-9"]],
  ["Prière", ["Matt 6:6", "1Thess 5:17", "Mark 11:24"]], ["Foi", ["Heb 11:1", "Rom 10:17", "Heb 11:6"]],
  ["Tentation", ["1Cor 10:13", "Jas 4:7", "Matt 26:41"]], ["Famille", ["Josh 24:15", "Prov 22:6", "Ps 127:3"]],
  ["Travail", ["Col 3:23", "Prov 16:3", "Ps 90:17"]], ["Espérance", ["Jer 29:11", "Rom 15:13", "Lam 3:22-23"]],
  ["Amour", ["1Cor 13:4-7", "1John 4:19", "John 13:34"]], ["Évangélisation", ["Matt 28:19-20", "Acts 1:8", "Rom 1:16"]],
];
const bdb = () => new Promise((res, rej) => { const r = indexedDB.open("mission365-bible", 1); r.onupgradeneeded = () => r.result.createObjectStore("v"); r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error); });
const bPut = async (k, v) => { const d = await bdb(); return new Promise((res, rej) => { const t = d.transaction("v", "readwrite"); t.objectStore("v").put(v, k); t.oncomplete = res; t.onerror = () => rej(t.error); }); };
const bDel = async (k) => { const d = await bdb(); return new Promise((res) => { const t = d.transaction("v", "readwrite"); t.objectStore("v").delete(k); t.oncomplete = res; }); };
const bAll = async () => { const d = await bdb(); return new Promise((res, rej) => { const q = d.transaction("v").objectStore("v").getAll(); q.onsuccess = () => res(q.result); q.onerror = () => rej(q.error); }); };
/* Accepte {books:[{chapters:[{verses:[{text}]}]}]} ou [{chapters:[["verset",...]]}] : 66 livres dans l'ordre canonique */
const normBible = (j) => {
  const arr = Array.isArray(j) ? j : j && j.books;
  if (!arr || arr.length !== 66) throw new Error("format");
  return arr.map((b) => b.chapters.map((c) => (c.verses || c).map((v) => (typeof v === "string" ? v : v.text))));
};
const REF = /^(\w+) (\d+):(\d+)(?:-(\d+))?$/;
const plain = (s) => s.normalize("NFD").replace(/[\u0300-\u036f]/g, "").toLowerCase();

function Bible() {
  const [list, setList] = useState(null);
  const [cur, setCur] = useState(null);
  const [tab, setTab] = useState("lire");
  const [adding, setAdding] = useState(false);
  const [bk, setBk] = useState(null);
  const [ch, setCh] = useState(null);
  const [sel, setSel] = useState([]);
  const [q, setQ] = useState("");
  const [hits, setHits] = useState(null);
  const [msg, setMsg] = useState("");
  const reload = async (want) => { const all = await bAll(); setList(all); setCur((c) => want || (all.find((b) => b.abbr === c) ? c : all[0] ? all[0].abbr : null)); };
  useEffect(() => { reload(); }, []);
  if (!list) return <p className="text-stone-400">Chargement…</p>;
  const ver = list.find((b) => b.abbr === cur);
  const open = (bi, c) => { setTab("lire"); setBk(bi); setCh(c); setSel([]); setAdding(false); };
  const save = async (key, name, j) => { await bPut(key, { abbr: key, name, data: normBible(j) }); await reload(key); setAdding(false); setMsg(""); };
  const install = async (c) => {
    setMsg("Téléchargement de " + c[2] + "… (environ 5 Mo)");
    try { const r = await fetch(`https://raw.githubusercontent.com/midvash/bible-data/main/versions/${c[1]}/${c[0]}/${c[0]}.json`); if (!r.ok) throw new Error("http"); await save(c[0], c[2], await r.json()); }
    catch (e) { setMsg("Échec du téléchargement. Vérifiez votre connexion ou importez un fichier."); }
  };
  const importFile = async (e) => {
    const f = e.target.files[0]; if (!f) return;
    try { const j = JSON.parse(await f.text()); await save("u-" + f.name.replace(/\W/g, "").toLowerCase(), (j && (j.name || j.title)) || f.name.replace(/\.json$/i, ""), j); }
    catch (err) { setMsg("Fichier non reconnu : il faut une Bible complète en JSON (66 livres)."); }
  };
  const remove = async (b) => { if (window.confirm(`Supprimer « ${b.name} » de cet appareil ?`)) { await bDel(b.abbr); setCur(null); await reload(); } };
  const refText = (r) => { const m = r.match(REF); if (!m || !ver) return null; const c = ver.data[BIDX[m[1]]][m[2] - 1]; return c ? c.slice(m[3] - 1, +(m[4] || m[3])).join(" ") : null; };
  const refName = (r) => { const m = r.match(REF); return BOOKS[BIDX[m[1]]][1] + " " + m[2] + ":" + m[3] + (m[4] ? "-" + m[4] : ""); };
  const search = () => {
    const n = plain(q.trim()); if (n.length < 3) { setMsg("Tapez au moins 3 lettres."); return; }
    setMsg(""); const out = [];
    ver.data.forEach((b, bi) => b.forEach((c, ci) => c.forEach((t, vi) => { if (out.length < 60 && plain(t).includes(n)) out.push([bi, ci, vi, t]); })));
    setHits(out);
  };
  const verses = ver && bk !== null && ch !== null ? ver.data[bk][ch] : [];
  const share = () => {
    const ns = [...sel].sort((a, b) => a - b);
    const txt = ns.map((n) => n + " " + verses[n - 1]).join("\n") + "\n— " + BOOKS[bk][1] + " " + (ch + 1) + ":" + ns.join(",") + " (" + ver.name + ")";
    if (navigator.share) navigator.share({ text: txt }).catch(() => {});
    else if (navigator.clipboard) navigator.clipboard.writeText(txt).then(() => setMsg("Copié ✓"));
  };
  const btn = "px-3 py-2 rounded-lg border border-stone-300 text-sm text-stone-700 hover:bg-stone-100";
  const picker = (
    <Card className="p-5 space-y-3">
      <p className="text-stone-700 text-sm">Ajouter une version (textes du domaine public). Le téléchargement se fait une seule fois, de préférence en Wi-Fi ; ensuite la Bible fonctionne sans internet.</p>
      <div className="flex flex-wrap gap-2">{CATALOG.map((c) => <button key={c[0]} disabled={list.some((b) => b.abbr === c[0])} onClick={() => install(c)} className={btn + " disabled:opacity-50"}>{list.some((b) => b.abbr === c[0]) ? "✓ " : "⬇️ "}{c[2]}</button>)}</div>
      <label className="block text-sm text-stone-600">Ou importer un fichier .json déjà reçu (autre version, partagée par WhatsApp…) :<input type="file" accept=".json,application/json" onChange={importFile} className="block mt-1 text-sm" /></label>
      {msg && <p className="text-sm text-amber-700">{msg}</p>}
    </Card>
  );
  const tabs = [["lire", "📖 Lire"], ["chercher", "🔍 Chercher"], ["themes", "💡 Thèmes"]];
  return (
    <div className="space-y-4">
      <div className="flex items-center justify-between flex-wrap gap-2">
        <h2 className="text-2xl text-stone-900">Bible</h2>
        <div className="flex gap-2 items-center">
          {list.length > 1 && <select value={cur || ""} onChange={(e) => { setCur(e.target.value); setHits(null); }} className="px-2 py-2 rounded-lg border border-stone-300 text-sm">{list.map((b) => <option key={b.abbr} value={b.abbr}>{b.name}</option>)}</select>}
          <button onClick={() => setAdding(!adding)} className={btn}>{adding ? "Fermer" : "➕ Versions"}</button>
        </div>
      </div>
      {(adding || !ver) && picker}
      {adding && list.length > 0 && <div className="flex flex-wrap gap-2">{list.map((b) => <button key={b.abbr} onClick={() => remove(b)} className="text-xs text-stone-500 underline">Supprimer {b.name}</button>)}</div>}
      {ver && !adding && (
        <>
          <div className="flex gap-2">{tabs.map(([k, l]) => <button key={k} onClick={() => setTab(k)} className={`px-3 py-2 rounded-lg text-sm ${tab === k ? "bg-indigo-950 text-amber-50" : "border border-stone-300 text-stone-700"}`}>{l}</button>)}</div>
          {tab === "lire" && (bk === null ? (
            <Card className="p-4 space-y-3">{[["Ancien Testament", 0, 39], ["Nouveau Testament", 39, 66]].map(([t, a, z]) => (
              <div key={t}><p className="text-xs uppercase text-stone-400 mb-2">{t}</p><div className="flex flex-wrap gap-2">{BOOKS.slice(a, z).map((b, i) => <button key={b[0]} onClick={() => { setBk(a + i); setCh(null); }} className={btn}>{b[1]}</button>)}</div></div>))}
            </Card>
          ) : ch === null ? (
            <Card className="p-4 space-y-3">
              <button onClick={() => setBk(null)} className="text-sm text-amber-700">← Livres</button>
              <p className="text-lg text-stone-800">{BOOKS[bk][1]}</p>
              <div className="flex flex-wrap gap-2">{ver.data[bk].map((_, c) => <button key={c} onClick={() => { setCh(c); setSel([]); }} className="w-11 h-11 rounded-lg border border-stone-300 text-sm hover:bg-amber-50">{c + 1}</button>)}</div>
            </Card>
          ) : (
            <Card className="p-5 space-y-3">
              <div className="flex items-center justify-between"><button onClick={() => setCh(null)} className="text-sm text-amber-700">← {BOOKS[bk][1]}</button><p className="text-stone-800">{BOOKS[bk][1]} {ch + 1}</p></div>
              <div className="space-y-1 text-stone-800">{verses.map((t, i) => <p key={i} onClick={() => setSel(sel.includes(i + 1) ? sel.filter((x) => x !== i + 1) : [...sel, i + 1])} className={`leading-relaxed cursor-pointer rounded px-1 ${sel.includes(i + 1) ? "bg-amber-100" : ""}`}><sup className="text-amber-600 font-semibold mr-1">{i + 1}</sup>{t}</p>)}</div>
              {sel.length > 0 && <button onClick={share} className="w-full bg-amber-500 text-white rounded-lg py-2 font-medium">Partager / copier {sel.length} verset{sel.length > 1 ? "s" : ""}</button>}
              {msg && <p className="text-sm text-emerald-700">{msg}</p>}
              <div className="flex justify-between pt-2">
                <button disabled={ch === 0} onClick={() => { setCh(ch - 1); setSel([]); }} className={btn + " disabled:opacity-30"}>← Précédent</button>
                <button disabled={ch >= ver.data[bk].length - 1} onClick={() => { setCh(ch + 1); setSel([]); }} className={btn + " disabled:opacity-30"}>Suivant →</button>
              </div>
            </Card>
          ))}
          {tab === "chercher" && (
            <div className="space-y-3">
              <div className="flex gap-2"><input value={q} onChange={(e) => setQ(e.target.value)} onKeyDown={(e) => e.key === "Enter" && search()} placeholder="Un mot ou une expression…" className="flex-1 px-3 py-2.5 rounded-xl border border-stone-300 text-sm" /><button onClick={search} className="bg-amber-500 text-white px-4 rounded-xl text-sm">Chercher</button></div>
              {msg && <p className="text-sm text-amber-700">{msg}</p>}
              {hits && <p className="text-xs text-stone-500">{hits.length >= 60 ? "60 premiers résultats" : hits.length + " résultat(s)"}</p>}
              {hits && <Card className="divide-y divide-stone-100">{hits.map(([bi, ci, vi, t], i) => <button key={i} onClick={() => open(bi, ci)} className="block w-full text-left p-4 hover:bg-amber-50"><p className="text-xs font-semibold text-amber-700">{BOOKS[bi][1]} {ci + 1}:{vi + 1}</p><p className="text-sm text-stone-800">{t}</p></button>)}</Card>}
            </div>
          )}
          {tab === "themes" && (
            <div className="space-y-3">{THEMES.map(([t, refs]) => (
              <Card key={t} className="p-4 space-y-2"><p className="text-stone-900 font-medium">{t}</p>
                {refs.map((r) => <div key={r}><button onClick={() => open(BIDX[r.match(REF)[1]], r.match(REF)[2] - 1)} className="text-xs font-semibold text-amber-700">{refName(r)}</button><p className="text-sm text-stone-700">{refText(r)}</p></div>)}
              </Card>))}
            </div>
          )}
        </>
      )}
    </div>
  );
}

