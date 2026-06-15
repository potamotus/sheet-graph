"""Interactive sheet-level graph window from graph.py output.

Static (offline, from the .md graph.py already wrote):
  python3 graph_view.py <name>_graph.md [-o out.html]

Live (auto-updates as the model changes — pulls the source on a timer, page hot-reloads):
  python3 graph_view.py <url|id|file.xlsx> --serve [PORT] [--interval N]

The whole model as a clickable left-to-right layered graph (like a Mermaid flowchart LR):
node size = formula count, every edge carries its weight, click a sheet to highlight its
outgoing (прямые) and incoming (обратные) links and list both in the side panel.
Back-edges — the weaker direction of a mutual pair (e.g. Balance Sheet 58 -> P&L vs
P&L 59 -> Balance Sheet) — are drawn dashed below the row so both weights stay visible.
Live mode is cheap: one read of the sheet per interval (the same call graph.py makes once),
regex over it, no LLM; polling every 20 sec is negligible against Google's read quota."""
import sys, os, re, json, argparse

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from graph import load_google, load_xlsx, build_edges  # noqa: E402

DATA_MARKER = "/*__DATA__*/null"
LIVE_MARKER = "/*__LIVE__*/false"
INT_MARKER = "/*__INTERVAL__*/0"


def parse_md(path):
    text = open(path, encoding="utf-8").read()
    title = "Граф модели"
    m = re.search(r"# Граф зависимостей:\s*(.+)", text)
    if m:
        title = m.group(1).strip()
    nodes = [{"name": nm, "formulas": int(c)}
             for nm, c in re.findall(r'S\d+\["(.+?)<br/>(\d+)\s*формул', text)]
    edges = [{"src": a.strip(), "dst": b.strip(), "w": int(w)}
             for a, b, w in re.findall(r"^- (.+?) -> (.+?): (\d+)\s*$", text, re.M)]
    if not nodes or not edges:
        sys.exit(f"Не удалось разобрать узлы/рёбра из {path}. Это вывод graph.py (.md)?")
    return title, nodes, edges


def sheets_to_payload(data):
    """data: {sheet -> [formula strings]} (graph.py format) -> ({nodes}, {edges}).
    Shared so explore.py can build the same graph from its single fetch."""
    nodes = [{"name": t, "formulas": len(v)} for t, v in data.items()]
    edges = [{"src": a, "dst": b, "w": w} for (a, b), w in build_edges(data).items()]
    return nodes, edges


def extract(source, max_cols, max_rows):
    """Live path: pull the source and build sheet nodes + cross-sheet edges, like graph.py."""
    if os.path.exists(source) and source.lower().endswith((".xlsx", ".xlsm")):
        title, data = load_xlsx(source)
    else:
        m = re.search(r"/d/([A-Za-z0-9_-]{20,})", source)
        title, data = load_google(m.group(1) if m else source, max_cols, max_rows)
    nodes, edges = sheets_to_payload(data)
    return title, nodes, edges


TEMPLATE = r"""<!doctype html>
<html lang="ru"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>__TITLE__</title>
<style>
  *{box-sizing:border-box}
  html,body{margin:0;height:100%;background:#0f1115;color:#e6e8ee;
            font:14px/1.4 -apple-system,BlinkMacSystemFont,"Segoe UI",Roboto,sans-serif}
  #wrap{display:flex;height:100%}
  #stage{flex:1;position:relative;overflow:hidden}
  svg{width:100%;height:100%;display:block}
  #side{width:340px;flex:none;background:#171a21;border-left:1px solid #2a2f3a;
        padding:16px 16px 24px;overflow:auto}
  h1{font-size:15px;margin:0 0 2px}
  .sub{color:#9aa3b2;font-size:12px;margin-bottom:14px}
  .hint{color:#9aa3b2;font-size:12px}
  .selname{font-size:16px;font-weight:600;margin:2px 0 2px}
  .selmeta{color:#9aa3b2;font-size:12px;margin-bottom:14px}
  .grp{margin:0 0 16px}
  .grp h2{font-size:12px;text-transform:uppercase;letter-spacing:.04em;margin:0 0 8px;
          color:#9aa3b2;display:flex;align-items:center;gap:8px}
  .dot{width:10px;height:10px;border-radius:50%}
  .row{display:flex;justify-content:space-between;gap:10px;padding:5px 8px;border-radius:6px;
       cursor:pointer;align-items:center}
  .row:hover{background:#222633}
  .row .nm{white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
  .row .w{font-variant-numeric:tabular-nums;color:#e6e8ee;font-weight:600;flex:none}
  .row .w small{color:#9aa3b2;font-weight:400}
  .legend{position:absolute;left:14px;bottom:14px;background:rgba(23,26,33,.9);
          border:1px solid #2a2f3a;border-radius:8px;padding:10px 12px;font-size:12px;color:#9aa3b2}
  .legend b{color:#e6e8ee;font-weight:600}
  .legend .lr{display:flex;align-items:center;gap:8px;margin:3px 0}
  .ctrl{position:absolute;right:14px;top:14px;background:rgba(23,26,33,.9);
        border:1px solid #2a2f3a;border-radius:8px;padding:10px 12px;font-size:12px;color:#9aa3b2}
  .ctrl label{display:flex;align-items:center;gap:8px;cursor:pointer}
  .ctrl input[type=range]{width:120px}
  #live{position:absolute;left:14px;top:14px;font-size:12px;color:#6ad07a;display:none;
        background:rgba(23,26,33,.9);border:1px solid #2a2f3a;border-radius:8px;padding:6px 10px}
  .navlink{position:absolute;left:120px;top:14px;font-size:12px;color:#cdd3df;text-decoration:none;
           background:rgba(23,26,33,.9);border:1px solid #2a2f3a;border-radius:8px;padding:6px 10px}
  .navlink:hover{border-color:#4f9cf9;color:#fff}
  #updBadge{position:absolute;left:50%;transform:translateX(-50%);top:14px;cursor:pointer;
            background:#37527a;color:#fff;border-radius:8px;padding:7px 14px;font-size:13px;
            box-shadow:0 4px 16px rgba(0,0,0,.4)}
  text{user-select:none}
  .nlabel{font-weight:600;fill:#e6e8ee;font-size:13px}
  .ncount{fill:#9aa3b2;font-size:11px}
  .wlabel{fill:#cdd3df;font-size:11px;font-variant-numeric:tabular-nums}
  .dim{opacity:.12}
  rect,.edge,text{transition:opacity .15s}
</style></head>
<body>
<div id="wrap">
  <div id="stage">
    <svg id="svg"></svg>
    <div id="live"></div>
    <!--NAV-->
    <div class="ctrl">
      <label><input type="checkbox" id="wtoggle"> показывать веса всех рёбер</label>
      <label style="margin-top:6px">мин. вес ребра: <span id="minval">1</span></label>
      <input type="range" id="minw" min="1" max="120" value="1">
    </div>
    <div class="legend">
      <div class="lr"><span class="dot" style="background:#4f9cf9"></span> <b>прямая</b> — лист ссылается ВЫХОДЯЩЕ</div>
      <div class="lr"><span class="dot" style="background:#f5a35a"></span> <b>обратная</b> — на лист ссылаются ВХОДЯЩЕ</div>
      <div class="lr">наведи на лист — его связи и веса • клик — закрепить и список в панели</div>
      <div class="lr">пунктир — обратное ребро (слабая сторона взаимной пары)</div>
      <div class="lr">размер узла — число формул • колонки слева направо — порядок расчёта</div>
    </div>
  </div>
  <div id="side">
    <h1>__TITLE__</h1>
    <div class="sub" id="subtotals"></div>
    <div id="detail"><div class="hint">Наведи на лист — подсветить его прямые (исходящие) и обратные (входящие) связи с весами. Клик — закрепить и показать списком. Клик по фону — сброс. Двунаправленные пары (напр. P&amp;L 59 ↔ Balance Sheet 58) показаны прямым ребром и встречным пунктиром.</div></div>
  </div>
</div>
<script>
const DATA = /*__DATA__*/null;
const LIVE = /*__LIVE__*/false;
const POLL = /*__INTERVAL__*/0;
const NS="http://www.w3.org/2000/svg";
const svg=document.getElementById("svg");
const FWD="#4f9cf9", BWD="#f5a35a", BASE="#5b6373";
let W=0,H=0, minW=1, showW=false, sel=null, hov=null;

const nodes=DATA.nodes, edges=DATA.edges;
const idx={}; nodes.forEach((n,i)=>idx[n.name]=i);
const maxF=Math.max(1,...nodes.map(n=>n.formulas));
const maxW=Math.max(1,...edges.map(e=>e.w));
const out={},inn={}; nodes.forEach(n=>{out[n.name]=[];inn[n.name]=[];});
edges.forEach(e=>{ out[e.src].push(e); inn[e.dst].push(e); });
edges.forEach(e=>{ const rev=edges.find(x=>x.src===e.dst&&x.dst===e.src);
  e.back = !!rev && (e.w<rev.w || (e.w===rev.w && idx[e.src]>idx[e.dst])); });

function layers(){
  const L={}; nodes.forEach(n=>L[n.name]=0);
  for(let it=0;it<nodes.length;it++){ let ch=false;
    edges.forEach(e=>{ if(e.back) return;
      if(L[e.dst] < L[e.src]+1){ L[e.dst]=L[e.src]+1; ch=true; } });
    if(!ch) break; }
  return L;
}
function layout(){
  const r=svg.getBoundingClientRect(); W=r.width; H=r.height;
  const L=layers(); const cols={}; let maxL=0;
  nodes.forEach(n=>{ n.w=Math.max(108,n.name.length*7.6+40); n.h=44;
    (cols[L[n.name]]=cols[L[n.name]]||[]).push(n); if(L[n.name]>maxL)maxL=L[n.name]; });
  const padX=90, padTop=28, padBot=88;
  const colW=(W-2*padX)/Math.max(1,maxL);
  for(let l=0;l<=maxL;l++){ const c=cols[l]||[]; const gap=(H-padTop-padBot)/c.length;
    c.forEach((n,i)=>{ n.cx=padX+l*colW; n.cy=padTop+gap*(i+0.5); }); }
}
function el(t,at){const e=document.createElementNS(NS,t);for(const k in at)e.setAttribute(k,at[k]);return e;}

function epath(e){
  const s=nodes[idx[e.src]], d=nodes[idx[e.dst]];
  if(!e.back){
    const x0=s.cx+s.w/2, y0=s.cy, x1=d.cx-d.w/2, y1=d.cy, mx=(x0+x1)/2;
    return {p:`M${x0},${y0} C${mx},${y0} ${mx},${y1} ${x1},${y1}`, lx:mx, ly:(y0+y1)/2-4, dash:false};
  }
  const x0=s.cx-s.w/2, y0=s.cy, x1=d.cx+d.w/2, y1=d.cy;
  const dip=Math.max(y0,y1)+44+Math.abs(idx[e.src]-idx[e.dst])*5;
  return {p:`M${x0},${y0} C${x0-40},${dip} ${x1+40},${dip} ${x1},${y1}`, lx:(x0+x1)/2, ly:dip+2, dash:true};
}

function label(g,x,y,txt,fill){
  const s=String(txt), w=s.length*7+8;
  g.appendChild(el("rect",{x:x-w/2,y:y-9,width:w,height:15,rx:4,fill:"#0f1115",opacity:.82}));
  const t=el("text",{x,y:y+2,"text-anchor":"middle",class:"wlabel"});
  if(fill) t.setAttribute("fill",fill);
  t.textContent=s; g.appendChild(t);
}

function render(){
  layout();
  svg.innerHTML="";
  const focus = hov || sel;
  const defs=el("defs");
  [["arr",BASE],["arrF",FWD],["arrB",BWD]].forEach(([id,c])=>{
    const m=el("marker",{id,viewBox:"0 0 10 10",refX:9,refY:5,markerWidth:7,markerHeight:7,orient:"auto-start-reverse"});
    m.appendChild(el("path",{d:"M0,0 L10,5 L0,10 z",fill:c})); defs.appendChild(m); });
  svg.appendChild(defs);
  const gE=el("g"), gW=el("g"), gN=el("g");
  svg.appendChild(gE); svg.appendChild(gW); svg.appendChild(gN);

  edges.forEach(e=>{
    if(e.w<minW) return;
    const a=epath(e);
    const isF=focus&&e.src===focus, isB=focus&&e.dst===focus;
    let col=BASE, mk="arr", op=focus?.05:.22;
    if(isF){col=FWD;mk="arrF";op=1;} else if(isB){col=BWD;mk="arrB";op=1;}
    const wgt=(isF||isB?1.4:1)*(1+2.2*Math.sqrt(e.w/maxW));
    const path=el("path",{d:a.p,fill:"none",stroke:col,"stroke-width":wgt,
      "marker-end":`url(#${mk})`,opacity:op,class:"edge"});
    if(a.dash) path.setAttribute("stroke-dasharray","5 4");
    gE.appendChild(path);
    if(showW || isF || isB) label(gW, a.lx, a.ly, e.w, isF?FWD:(isB?BWD:"#aeb6c6"));
  });

  nodes.forEach(n=>{
    const g=el("g",{cursor:"pointer"});
    const rel=!focus || n.name===focus || out[focus].some(e=>e.dst===n.name) || inn[focus].some(e=>e.src===n.name);
    if(focus&&!rel) g.setAttribute("class","dim");
    const isSel=n.name===sel, isFoc=n.name===focus;
    g.appendChild(el("rect",{x:n.cx-n.w/2,y:n.cy-n.h/2,width:n.w,height:n.h,rx:9,
      fill:isFoc?"#37527a":"#222836",
      stroke:isSel?FWD:(isFoc?"#6f9bdc":"#3a4252"),"stroke-width":isSel?2.5:(isFoc?2:1.4)}));
    const t1=el("text",{x:n.cx,y:n.cy-2,"text-anchor":"middle",class:"nlabel"}); t1.textContent=n.name;
    const t2=el("text",{x:n.cx,y:n.cy+13,"text-anchor":"middle",class:"ncount"}); t2.textContent=n.formulas+" форм.";
    g.appendChild(t1); g.appendChild(t2);
    g.addEventListener("mouseenter",()=>{ if(hov!==n.name){hov=n.name;render();} });
    g.addEventListener("mouseleave",()=>{ if(hov===n.name){hov=null;render();} });
    g.addEventListener("click",ev=>{ev.stopPropagation();select(n.name===sel?null:n.name);});
    gN.appendChild(g);
  });
}

function fmt(list,kind){
  return list.slice().sort((a,b)=>b.w-a.w).map(e=>{
    const other = kind==="out"? e.dst : e.src;
    const back = edges.find(x=>x.src===e.dst && x.dst===e.src);
    const bw = back? ` <small>↩ ${back.w}</small>`:"";
    return `<div class="row" data-go="${other}"><span class="nm">${other}</span><span class="w">${e.w}${bw}</span></div>`;
  }).join("") || `<div class="hint" style="padding:4px 8px">нет</div>`;
}
function select(name){
  sel=name||null; render();
  const d=document.getElementById("detail");
  if(!sel){ d.innerHTML=`<div class="hint">Наведи на лист — связи и веса. Клик — закрепить и показать списком. Клик по фону — сброс.</div>`; return; }
  const n=nodes[idx[sel]];
  const oSum=out[sel].reduce((s,e)=>s+e.w,0), iSum=inn[sel].reduce((s,e)=>s+e.w,0);
  d.innerHTML=
    `<div class="selname">${sel}</div>`+
    `<div class="selmeta">${n.formulas} формул • исходит ${oSum} ссылок в ${out[sel].length} листов • входит ${iSum} из ${inn[sel].length}</div>`+
    `<div class="grp"><h2><span class="dot" style="background:${FWD}"></span>Прямые — ссылается на</h2>${fmt(out[sel],"out")}</div>`+
    `<div class="grp"><h2><span class="dot" style="background:${BWD}"></span>Обратные — ссылаются сюда</h2>${fmt(inn[sel],"in")}</div>`;
  d.querySelectorAll(".row").forEach(r=>r.addEventListener("click",()=>select(r.dataset.go)));
}

document.getElementById("subtotals").textContent =
  `${nodes.length} листов • ${nodes.reduce((s,n)=>s+n.formulas,0)} формул • ${edges.length} рёбер`;
const slider=document.getElementById("minw"); slider.max=maxW;
svg.addEventListener("click",()=>select(null));
document.getElementById("wtoggle").addEventListener("change",e=>{showW=e.target.checked;render();});
slider.addEventListener("input",e=>{minW=+e.target.value;document.getElementById("minval").textContent=minW;render();});
window.addEventListener("resize",render);
render();

if(LIVE){
  const box=document.getElementById("live"); box.style.display="block"; box.textContent="● живой режим";
  const saved=sessionStorage.getItem("sg_sel"); sessionStorage.removeItem("sg_sel");
  if(saved && idx[saved]!==undefined) select(saved);
  window.addEventListener("beforeunload",()=>{ try{ if(sel) sessionStorage.setItem("sg_sel", sel); }catch(_){} });
  let badge=null;
  setInterval(async()=>{ try{
    const r=await fetch("version",{cache:"no-store"}); const j=await r.json();
    if(j.v && j.v!==LIVE && !badge){
      badge=document.createElement("div"); badge.id="updBadge";
      badge.textContent="Модель изменилась — обновить (клик)";
      badge.addEventListener("click",()=>location.reload());
      document.getElementById("stage").appendChild(badge);
    }
  }catch(_){} }, (POLL||20)*1000);
}
</script>
</body></html>
"""


def fill(template, title, nodes, edges, live=None, interval=0):
    dj = json.dumps({"nodes": nodes, "edges": edges}, ensure_ascii=False)
    html = template.replace("__TITLE__", title).replace(DATA_MARKER, dj, 1)
    if live is not None:
        html = html.replace(LIVE_MARKER, f'"{live}"', 1).replace(INT_MARKER, str(interval), 1)
    return html


def serve(source, port, interval, max_cols, max_rows):
    import threading, hashlib, time
    from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
    state = {"v": "", "html": b""}
    lock = threading.Lock()

    def refresh():
        title, nodes, edges = extract(source, max_cols, max_rows)
        dj = json.dumps({"nodes": nodes, "edges": edges}, ensure_ascii=False)
        v = hashlib.sha1(dj.encode()).hexdigest()[:12]
        with lock:
            if v == state["v"]:
                return False
            state["v"] = v
            state["html"] = fill(TEMPLATE, title, nodes, edges, live=v, interval=interval).encode("utf-8")
            return True

    refresh()

    def loop():
        while True:
            time.sleep(interval)
            try:
                if refresh():
                    print(f"модель изменилась, версия {state['v']}", flush=True)
            except Exception as e:
                print(f"ошибка обновления (оставляю прежние данные): {e}", file=sys.stderr, flush=True)

    threading.Thread(target=loop, daemon=True).start()

    class H(BaseHTTPRequestHandler):
        def do_GET(self):
            with lock:
                if self.path in ("/", "/index.html"):
                    body, ct = state["html"], "text/html; charset=utf-8"
                elif self.path == "/version":
                    body, ct = json.dumps({"v": state["v"]}).encode(), "application/json"
                else:
                    self.send_response(404); self.end_headers(); return
            self.send_response(200)
            self.send_header("Content-Type", ct)
            self.send_header("Cache-Control", "no-store")
            self.send_header("Content-Length", str(len(body)))
            self.end_headers()
            self.wfile.write(body)

        def log_message(self, *a):
            pass

    print(f"живой режим графа листов: http://127.0.0.1:{port} "
          f"(проверка модели каждые {interval} сек, Ctrl+C — стоп)")
    ThreadingHTTPServer(("127.0.0.1", port), H).serve_forever()


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("source", help="<name>_graph.md от graph.py (статика) ИЛИ url/id/.xlsx (с --serve)")
    ap.add_argument("-o", "--out", default=None)
    ap.add_argument("--serve", nargs="?", const=8078, type=int, default=None, metavar="PORT",
                    help="живой режим: сервер с авто-обновлением при изменении модели")
    ap.add_argument("--interval", type=int, default=20, help="период проверки в живом режиме, сек")
    ap.add_argument("--max-cols", type=int, default=60)
    ap.add_argument("--max-rows", type=int, default=400)
    args = ap.parse_args()

    if args.serve is not None:
        serve(args.source, args.serve, args.interval, args.max_cols, args.max_rows)
        return

    title, nodes, edges = parse_md(args.source)
    out = args.out or re.sub(r"\.md$", "", args.source) + ".html"
    open(out, "w", encoding="utf-8").write(fill(TEMPLATE, title, nodes, edges))
    print(f"листов: {len(nodes)}, рёбер: {len(edges)} -> {out}")


if __name__ == "__main__":
    main()
