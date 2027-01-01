// 備品申請（自動化の練習用ページ）の元ソース。app.js はこれを esbuild でまとめたもの。
import { useEffect, useRef, useState } from "react";
import { createRoot } from "react-dom/client";

// 「在庫を表示」を押してから、問い合わせを送るまでに時間がかかる業務システムを再現する。
// その間は画面に何も出ず、前の拠点の在庫が残る。応答が届くと、在庫の数字だけが変わる。
// 待ち時間は毎回変わるので、固定の Sleep では安定しない。
const SHOW_DELAY = [800, 2500];   // ミリ秒（最小, 最大）
const SUBMIT_DELAY = [800, 2000];
const SITES = [["tokyo", "東京本社"], ["osaka", "大阪支店"]];
const DEPARTMENTS = ["総務部", "経理部", "営業部", "開発部"];

const wait = ([min, max]) =>
  new Promise(done => setTimeout(done, min + Math.random() * (max - min)));

function App() {
  const [site, setSite] = useState("tokyo");
  const [result, setResult] = useState({ status: "idle" });
  const [selected, setSelected] = useState(null);   // { item, key }
  const showSeq = useRef(0);      // 古い問い合わせの結果を捨てるための番号
  const formKey = useRef(0);
  const receiptSeq = useRef(0);

  // 最初は東京本社の在庫を表示する
  useEffect(() => { load("tokyo"); }, []);

  async function show() {
    const target = site;
    const seq = ++showSeq.current;
    await wait(SHOW_DELAY);
    if (seq === showSeq.current) load(target);
  }

  // 応答が届いたら、すぐ在庫を入れ替える。
  // 静的なページなので、拠点の選び分けはサーバーではなくここで行う。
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
    setSelected(null);      // 在庫が変わるので、開いている申請欄は閉じる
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
    if (alive.current) setReceipt(nextReceipt());   // 待つ間に在庫を表示し直した場合は捨てる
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
