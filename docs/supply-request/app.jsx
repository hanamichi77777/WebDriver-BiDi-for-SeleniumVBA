// Source of the supply-request page, a practice page for browser automation.
// app.js is this file bundled with esbuild. The page text is Japanese on purpose.
import { useEffect, useRef, useState } from "react";
import { createRoot } from "react-dom/client";

// Reproduces a business system that takes time to send its request after the
// "show stock" button is pressed. Nothing appears on screen meanwhile, and the previous
// site's stock stays. When the response arrives, only the stock numbers change.
// The delay differs every time, so a fixed Sleep is not reliable.
const SHOW_DELAY = [800, 2500];   // milliseconds (min, max)
const SUBMIT_DELAY = [800, 2000];
const SITES = [["tokyo", "東京本社"], ["osaka", "大阪支店"]];
const DEPARTMENTS = ["総務部", "経理部", "営業部", "開発部"];

const wait = ([min, max]) =>
  new Promise(done => setTimeout(done, min + Math.random() * (max - min)));

function App() {
  const [site, setSite] = useState("tokyo");
  const [result, setResult] = useState({ status: "idle" });
  const [selected, setSelected] = useState(null);   // { item, key }
  const showSeq = useRef(0);      // sequence number used to discard results of older requests
  const formKey = useRef(0);
  const receiptSeq = useRef(0);

  // Show the Tokyo head office stock first
  useEffect(() => { load("tokyo"); }, []);

  async function show() {
    const target = site;
    const seq = ++showSeq.current;
    await wait(SHOW_DELAY);
    if (seq === showSeq.current) load(target);
  }

  // Replace the stock as soon as the response arrives.
  // This is a static page, so the site is selected here, not on a server.
  async function load(target) {
    const seq = ++showSeq.current;
    let next;
    try {
      const response = await fetch("items.json?site=" + target, { cache: "no-store" });
      if (!response.ok) throw new Error("HTTP " + response.status);
      const items = await response.json();
      next = { status: "done", items: items.map(item => ({ ...item, site: target, stock: item.stock[target] })) };
    } catch (e) {
      next = { status: "error", message: e.message };
    }
    if (seq !== showSeq.current) return;
    setSelected(null);      // the stock changes, so close the open request form
    setResult(next);
  }

  return (
    <>
      <section>
        <h2>在庫</h2>
        <div className="row">
          <label htmlFor="site">拠点</label>
          <select id="site" value={site} onChange={e => setSite(e.target.value)}>
            {SITES.map(([value, name]) => <option key={value} value={value}>{name}</option>)}
          </select>
          <button id="show" type="button" onClick={show}>在庫を表示</button>
        </div>
        <div id="result">
          <Result result={result}
                  onApply={item => setSelected({ item, key: ++formKey.current })} />
        </div>
      </section>
      <div id="panel">
        {selected && <Application key={selected.key} item={selected.item}
          nextReceipt={() => "REQ-" + String(++receiptSeq.current).padStart(4, "0")} />}
      </div>
    </>
  );
}

function Result({ result, onApply }) {
  if (result.status === "idle") return null;
  if (result.status === "error")
    return <p className="error">{`備品データを読み込めませんでした（${result.message}）`}</p>;
  return (
    <table id="items">
      <thead>
        <tr><th>品番</th><th>品名</th><th>分類</th><th className="num">在庫</th><th>操作</th></tr>
      </thead>
      <tbody>
        {result.items.map(item => (
          <tr key={item.code} id={"item-" + item.code}>
            <td>{item.code}</td><td>{item.name}</td><td>{item.category}</td>
            <td className="num">{item.stock}</td>
            <td><button type="button" className="sub" onClick={() => onApply(item)}>申請</button></td>
          </tr>
        ))}
      </tbody>
    </table>
  );
}

function Application({ item, nextReceipt }) {
  const [department, setDepartment] = useState("");
  const [quantity, setQuantity] = useState("");
  const [error, setError] = useState("");
  const [sending, setSending] = useState(false);
  const [receipt, setReceipt] = useState("");
  const box = useRef(null);
  const alive = useRef(true);

  useEffect(() => { box.current.scrollIntoView({ block: "nearest" }); }, [receipt]);
  useEffect(() => { alive.current = true; return () => { alive.current = false; }; }, []);

  async function register() {
    const count = Number(quantity);
    let message = "";
    if (!department) message = "部署を選んでください。";
    else if (!Number.isInteger(count) || count < 1) message = "数量は1以上の整数で入力してください。";
    else if (count > item.stock) message = `在庫（${item.stock}）を超えています。`;
    setError(message);
    if (message) return;
    setSending(true);
    await wait(SUBMIT_DELAY);
    if (alive.current) setReceipt(nextReceipt());   // discard if the stock was reloaded meanwhile
  }

  if (receipt) return (
    <section id="complete" key="complete" ref={box}>
      <h2>申請を受け付けました</h2>
      <p>{`${item.name} × ${Number(quantity)}（${department}）`}</p>
      <p>{"出庫元：" + SITES.find(([value]) => value === item.site)[1]}</p>
      <p>受付番号：<span id="receipt-no">{receipt}</span></p>
    </section>
  );
  return (
    <section id="form" key="form" ref={box}>
      <h2>{"申請内容：" + item.name}</h2>
      <div className="field">
        <label htmlFor="department">部署</label>
        <select id="department" value={department} disabled={sending}
                onChange={e => setDepartment(e.target.value)}>
          <option value="">選択してください</option>
          {DEPARTMENTS.map(name => <option key={name} value={name}>{name}</option>)}
        </select>
      </div>
      <div className="field">
        <label htmlFor="quantity">数量</label>
        <input id="quantity" type="number" min="1" max={item.stock} disabled={sending}
               value={quantity} onChange={e => setQuantity(e.target.value)} />
      </div>
      {error && <p id="error" className="error" role="alert">{error}</p>}
      <button id="submit" type="button" disabled={sending} onClick={register}>
        {sending ? "登録しています…" : "登録"}
      </button>
    </section>
  );
}

createRoot(document.getElementById("root")).render(<App />);
