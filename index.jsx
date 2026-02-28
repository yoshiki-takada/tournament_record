import { useState, useMemo, useRef, useEffect } from "react";

// SheetJS (xlsx) for Excel export - loaded dynamically
let XLSX = null;
function loadSheetJS() {
  return new Promise((resolve) => {
    if (XLSX) { resolve(XLSX); return; }
    const s = document.createElement("script");
    s.src = "https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js";
    s.onload = () => { XLSX = window.XLSX; resolve(XLSX); };
    document.head.appendChild(s);
  });
}

/* ═══════════════════════════════════════════════════════════════
   居合道大会管理システム v5
   CSV: 番号,苗字,名前,所属,試合人数
   - 試合人数2→2人制, 3→三つ巴
   - スコア合計=3 必須チェック（3本制）
   - 三つ巴も本数入力（0-0-3, 0-1-2等）、1-1-1の時だけ勝者選択
   - 敗者グレーアウト
   - 手動編集：形式変更・選手入替・BYE追加削除
═══════════════════════════════════════════════════════════════ */

const RANKS = ["段外","初段","二段","三段","四段","五段","六段"];

/* ── CSS ── */
const CSS = `
@import url('https://fonts.googleapis.com/css2?family=Noto+Serif+JP:wght@400;600;700&family=Noto+Sans+JP:wght@300;400;500&display=swap');
*{box-sizing:border-box;margin:0;padding:0;}
body{font-family:'Noto Sans JP',sans-serif;background:#ebebeb;color:#111;font-size:13px;}

.hdr{background:#111;color:#fff;padding:11px 22px;display:flex;align-items:center;gap:14px;border-bottom:2px solid #444;}
.hdr-title{font-family:'Noto Serif JP',serif;font-size:17px;font-weight:700;letter-spacing:4px;}
.hdr-sub{font-size:10px;color:#aaa;letter-spacing:2px;margin-top:2px;}
.hdr-r{margin-left:auto;display:flex;gap:8px;}

.tabs{background:#fff;border-bottom:2px solid #222;display:flex;padding:0 18px;}
.tab{padding:10px 20px;font-family:'Noto Serif JP',serif;font-size:13px;letter-spacing:2px;cursor:pointer;border:none;background:none;color:#999;border-bottom:3px solid transparent;margin-bottom:-2px;transition:all .15s;}
.tab.on{color:#111;border-bottom-color:#111;font-weight:700;}
.tab:hover:not(.on){color:#333;background:#f5f5f5;}

.page{padding:18px 22px;max-width:1600px;margin:0 auto;}

.card{background:#fff;border:1px solid #ccc;padding:18px;margin-bottom:14px;}
.card-ttl{font-family:'Noto Serif JP',serif;font-size:13px;font-weight:700;letter-spacing:2px;margin-bottom:13px;border-bottom:2px solid #111;padding-bottom:6px;}

.frow{display:flex;flex-direction:column;gap:4px;margin-bottom:11px;}
.frow label{font-size:11px;color:#777;letter-spacing:1px;}
.frow select,.frow input{padding:7px 10px;border:1.5px solid #ccc;background:#fff;font-family:'Noto Sans JP',sans-serif;font-size:13px;color:#111;outline:none;transition:border-color .15s;}
.frow select:focus,.frow input:focus{border-color:#111;}
.csv-box{width:100%;min-height:180px;padding:10px;font-family:monospace;font-size:11px;border:1.5px solid #ccc;background:#fafafa;resize:vertical;outline:none;line-height:1.7;}
.csv-box:focus{border-color:#111;}

.btn{padding:7px 16px;border:2px solid #111;font-family:'Noto Sans JP',sans-serif;font-size:12px;letter-spacing:1px;cursor:pointer;font-weight:500;transition:all .15s;background:#111;color:#fff;}
.btn:hover{background:#333;}
.btn-out{background:#fff;color:#111;}
.btn-out:hover{background:#f0f0f0;}
.btn-sm{padding:3px 10px;font-size:11px;}
.btn-xs{padding:2px 7px;font-size:10px;border-width:1px;}
.btn:disabled{opacity:.3;cursor:not-allowed;}
.btn-warn{background:#fff;color:#c00;border-color:#c00;}
.btn-warn:hover{background:#fff0f0;}

.tbl{width:100%;border-collapse:collapse;font-size:12px;}
.tbl th{background:#111;color:#fff;padding:7px 10px;text-align:left;letter-spacing:1px;font-family:'Noto Serif JP',serif;font-weight:600;}
.tbl td{padding:6px 10px;border-bottom:1px solid #ddd;vertical-align:middle;}
.tbl tr:hover td{background:#f8f8f8;}

/* ── BRACKET ── */
.b-wrap{overflow-x:auto;padding-bottom:12px;}
.b-root{display:inline-flex;align-items:stretch;gap:0;border:1px solid #999;background:#fff;}
.b-col{display:flex;flex-direction:column;border-right:1px solid #999;}
.b-col:last-child{border-right:none;}
.b-col-hdr{font-family:'Noto Serif JP',serif;font-size:11px;letter-spacing:2px;text-align:center;padding:6px 4px;background:#222;color:#fff;border-bottom:1px solid #999;white-space:nowrap;}
.b-body{display:flex;flex-direction:column;flex:1;}

/* match block */
.mb{display:flex;flex-direction:column;flex:none;border-bottom:2px solid #888;position:relative;cursor:pointer;transition:background .1s;min-height:48px;}
.mb:last-child{border-bottom:none;}
.mb:hover{background:#f5f5f5;}
.mb.done{background:#f9f9f9;}
.mb.inactive{cursor:default;background:#f7f7f7;}
.mb.inactive:hover{background:#f7f7f7;}
.mb.sel{outline:2px solid #111;outline-offset:-2px;}
.mb.editing{outline:2px dashed #888;outline-offset:-2px;background:#fffef5;}

/* player row */
.pr{display:flex;align-items:center;padding:5px 6px 5px 8px;gap:4px;border-bottom:1px solid #eee;flex:1;min-height:22px;}
.pr:last-child{border-bottom:none;}
.pr.loser{background:#d8d8d8;}
.pr.winner{background:#fff;}
.pr-no{font-size:10px;color:#aaa;min-width:22px;font-family:monospace;}
.pr-name{flex:1;font-size:12px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;max-width:130px;}
.pr.winner .pr-name{font-weight:700;}
.pr-org{font-size:10px;color:#888;white-space:nowrap;max-width:70px;overflow:hidden;text-overflow:ellipsis;}
.pr-score{font-size:11px;font-weight:700;min-width:14px;text-align:right;color:#333;}
.pr-arrow{font-size:10px;color:#333;margin-left:2px;}
.pr.bye{color:#bbb;font-style:italic;}

.mb-tag{position:absolute;top:2px;right:3px;font-size:8px;letter-spacing:1px;color:#888;}
.mb-tag.trio{color:#111;font-weight:700;}
.mb-no{position:absolute;bottom:2px;left:3px;font-size:8px;color:#ccc;}

/* edit badge */
.edit-badge{
  display:inline-block;background:#111;color:#fff;
  font-size:9px;padding:1px 5px;letter-spacing:1px;margin-left:6px;vertical-align:middle;
}

/* ── PANEL ── */
.overlay{position:fixed;inset:0;background:rgba(0,0,0,.4);z-index:99;}
.panel{position:fixed;right:0;top:0;bottom:0;width:360px;background:#fff;border-left:3px solid #111;z-index:100;display:flex;flex-direction:column;animation:si .2s ease;}
@keyframes si{from{transform:translateX(360px)}to{transform:translateX(0)}}
.panel-hdr{background:#111;color:#fff;padding:13px 16px;font-family:'Noto Serif JP',serif;font-size:13px;letter-spacing:2px;display:flex;align-items:center;justify-content:space-between;}
.panel-close{background:none;border:none;color:#fff;font-size:17px;cursor:pointer;}
.panel-body{flex:1;overflow-y:auto;padding:15px;}
.panel-foot{padding:12px 15px;border-top:1px solid #ddd;display:flex;gap:8px;}

.pbox{border:1px solid #ddd;padding:11px;margin-bottom:11px;}
.pbox-name{font-family:'Noto Serif JP',serif;font-size:14px;font-weight:700;margin-bottom:8px;border-bottom:1px solid #eee;padding-bottom:5px;display:flex;justify-content:space-between;align-items:center;}
.pbox-org{font-size:11px;color:#888;font-weight:400;}
.sub-lbl{font-size:11px;color:#888;letter-spacing:1px;margin-bottom:5px;}

.judges{display:flex;gap:10px;flex-wrap:wrap;margin-top:4px;}
.jbtn{display:flex;flex-direction:column;align-items:center;gap:3px;cursor:pointer;}
.jcircle{width:40px;height:40px;border-radius:50%;border:2px solid #ccc;background:#fff;display:flex;align-items:center;justify-content:center;font-size:12px;font-weight:700;font-family:'Noto Serif JP',serif;transition:all .12s;color:#888;}
.jcircle.v{border-color:#111;background:#111;color:#fff;}
.jlbl{font-size:9px;color:#888;}

.score-row{display:flex;gap:6px;margin-top:4px;}
.sbtn{width:42px;height:42px;border:2px solid #ccc;background:#fff;font-size:16px;font-weight:700;cursor:pointer;font-family:'Noto Serif JP',serif;color:#888;transition:all .12s;}
.sbtn:hover{border-color:#111;color:#111;}
.sbtn.a{background:#111;border-color:#111;color:#fff;}

.verdict{border:1.5px solid #111;padding:10px 12px;margin-top:11px;background:#f8f8f8;font-family:'Noto Serif JP',serif;font-size:13px;}
.verdict-win{font-weight:700;margin-top:5px;}
.verdict-err{color:#c00;font-size:12px;margin-top:6px;border:1px solid #c00;padding:6px 10px;background:#fff0f0;}

.info{font-size:11px;color:#888;line-height:1.8;}
.badge{display:inline-block;padding:1px 7px;font-size:10px;font-weight:700;letter-spacing:1px;border:1px solid #111;}
.badge-fill{background:#111;color:#fff;}
.w-banner{background:#111;color:#fff;text-align:center;padding:13px;margin-bottom:16px;font-family:'Noto Serif JP',serif;font-size:17px;letter-spacing:5px;}

/* EDIT PANEL specifics */
.edit-section{margin-bottom:16px;}
.edit-section-ttl{font-family:'Noto Serif JP',serif;font-size:12px;font-weight:700;letter-spacing:1px;margin-bottom:8px;border-bottom:1px solid #ddd;padding-bottom:4px;}
.player-select{width:100%;padding:6px 8px;border:1.5px solid #ccc;font-family:'Noto Sans JP',sans-serif;font-size:12px;outline:none;}
.player-select:focus{border-color:#111;}
.slot-row{display:flex;align-items:center;gap:8px;margin-bottom:6px;}
.slot-label{font-size:12px;color:#666;min-width:50px;}

@media print{
  .no-print{display:none!important;}
  .tabs{display:none;}
  .hdr{background:#fff;color:#000;border-bottom:1.5px solid #000;}
  .hdr-title{color:#000;}
  body{background:#fff;}
  .page{padding:6px;}
  .b-wrap{overflow:visible;}
  .b-root{border:1px solid #000;}
  .b-col-hdr{background:#333;color:#fff;-webkit-print-color-adjust:exact;print-color-adjust:exact;}
  .pr.winner{background:#ddd;-webkit-print-color-adjust:exact;print-color-adjust:exact;}
  .pr.loser{opacity:.4;-webkit-print-color-adjust:exact;print-color-adjust:exact;}
  .mb{page-break-inside:avoid;}
}
`;

/* ── HELPERS ── */
const rname = (rIdx, total) => {
  const r = total - rIdx;
  if (r === 1) return "決　勝";
  if (r === 2) return "準決勝";
  if (r === 3) return "準々決勝";
  return `第${rIdx+1}回戦`;
};

/* buildBracket
   CSV の試合人数の数値でグループを決める:
   　1 → その選手1人でシード試合（BYE と対戦、自動勝ち上がり）
   　2 → 同じ 2 が2人続いたら2人制の試合
   　3 → 同じ 3 が3人続いたら三つ巴
   上から順に消費してラウンド0を作る。
   2回戦以降は勝者同士のみ。
*/
function buildBracket(players) {
  if (!players || players.length === 0) return [];

  const round0 = [];
  let mid = 1;
  let i = 0;

  while (i < players.length) {
    const cur = players[i];

    if (cur.matchType === 1) {
      // シード: 1人 vs BYE
      round0.push({ id: `m${mid++}`, type: 2, slots: [cur.id, "BYE"], isSeedMatch: true });
      i += 1;
    } else if (cur.matchType === 3 && i + 2 < players.length &&
               players[i+1].matchType === 3 && players[i+2].matchType === 3) {
      // 三つ巴: 3連続の3
      round0.push({ id: `m${mid++}`, type: 3, slots: [cur.id, players[i+1].id, players[i+2].id] });
      i += 3;
    } else if (cur.matchType === 2 && i + 1 < players.length &&
               players[i+1].matchType === 2) {
      // 2人制: 2連続の2
      round0.push({ id: `m${mid++}`, type: 2, slots: [cur.id, players[i+1].id] });
      i += 2;
    } else {
      // 余り・想定外 → BYE と対戦
      round0.push({ id: `m${mid++}`, type: 2, slots: [cur.id, "BYE"] });
      i += 1;
    }
  }

  // 2回戦以降: 勝者同士
  const rounds = [round0];
  let prev = round0;
  while (prev.length > 1) {
    const next = [];
    for (let j = 0; j < prev.length; j += 2) {
      next.push({
        id: `m${mid++}`, type: 2,
        slots: [null, null],
        srcA: prev[j].id,
        srcB: prev[j+1]?.id || null,
      });
    }
    rounds.push(next);
    prev = next;
  }
  return rounds;
}

function getWinner(matchId, results, resolved) {
  if (results[matchId]?.winner) return results[matchId].winner;
  const slots = resolved[matchId] || [];
  if (slots[0] === "BYE" && slots[1] && slots[1] !== "BYE") return slots[1];
  if (slots[1] === "BYE" && slots[0] && slots[0] !== "BYE") return slots[0];
  return null;
}

function resolveAll(rounds, results) {
  const map = {};

  rounds.forEach((round, rIdx) => {
    round.forEach(match => {
      if (rIdx === 0) {
        map[match.id] = match.slots;
        return;
      }
      const a = match.srcA ? (getWinner(match.srcA, results, map) ?? null) : null;
      const b = match.srcB ? (getWinner(match.srcB, results, map) ?? null) : null;
      map[match.id] = [a, b];
    });
  });

  return map;
}

function getPlayer(id, players) {
  if (!id || id === "BYE") return null;
  return players.find(p => p.id === id) || null;
}
function displayName(id, players) {
  if (!id) return "未定";
  if (id === "BYE") return "（不戦勝）";
  const p = getPlayer(id, players);
  return p ? `${p.sei} ${p.mei}` : id;
}

/* ═══ APP ═══ */
export default function IaidoApp() {
  const [tab, setTab] = useState("setup");
  const [rank, setRank] = useState("初段");
  const [csvText, setCsvText] = useState("");
  const [fileName, setFileName] = useState("");
  const [csvErr, setCsvErr] = useState("");
  const [players, setPlayers] = useState([]);
  const [rounds, setRounds] = useState([]);
  const [results, setResults] = useState({});
  const fileInputRef = useRef(null);

  /* parse CSV text → set players */
  const parseCsvText = (text) => {
    setCsvErr("");
    const lines = (text||"").trim().split(/\r?\n/).filter(l=>l.trim());
    if (lines.length < 2) { setCsvErr("データが見つかりません。ヘッダー行 + 1行以上必要です。"); return; }
    const hdr = lines[0].split(',').map(h=>h.trim());
    const idx = k => hdr.findIndex(h=>h===k);
    const ni=idx('番号'), si=idx('苗字'), mi=idx('名前'), oi=idx('所属'), ti=idx('試合人数');
    if ([ni,si,mi,ti].some(i=>i<0)) {
      setCsvErr("列名が見つかりません。番号・苗字・名前・所属・試合人数 が必要です。"); return;
    }
    const parsed = [];
    for (let i=1; i<lines.length; i++) {
      const c = lines[i].split(',').map(s=>s.trim());
      const sei = c[si]||"", mei = c[mi]||"";
      if (!sei && !mei) continue;
      parsed.push({
        id:`p${i}`, no:c[ni]||String(i),
        sei, mei,
        org: oi>=0 ? (c[oi]||"") : "",
        matchType: c[ti]!==undefined ? (parseInt(c[ti])??2) : 2,
      });
    }
    if (parsed.length === 0) { setCsvErr("有効なデータ行がありません。"); return; }
    setPlayers(parsed);
  };

  /* legacy parseCSV kept for manual textarea edits */
  const parseCSV = () => parseCsvText(csvText);

  // Entry panel
  const [sel, setSel] = useState(null);
  const [scores, setScores] = useState([null,null,null]); // up to 3 slots (unified for both types)
  const [tiebreakerWinner, setTiebreakerWinner] = useState(null); // for 1-1-1
  const [entryErr, setEntryErr] = useState("");

  // Edit mode
  const [editMode, setEditMode] = useState(false);
  const [editSel, setEditSel] = useState(null); // {match, rIdx}

  const generate = () => {
    if (!players.length) return;
    setRounds(buildBracket(players));
    setResults({});
    setSel(null); setEditSel(null); setEditMode(false);
    setTab("bracket");
  };

  /* ── Excel export ── */
  const exportExcel = async () => {
    const XL = await loadSheetJS();
    const wb = XL.utils.book_new();

    // ── Sheet 1: 入賞者 ──
    const total = rounds.length;
    const finalMatch = total > 0 ? rounds[total-1]?.[0] : null;
    const finalRes = finalMatch ? results[finalMatch.id] : null;
    const champion = finalRes?.winner || null;
    const finalSlots = finalMatch ? (resolved[finalMatch.id]||finalMatch.slots||[]) : [];
    const runnerUp = finalRes ? finalSlots.find(id=>id&&id!=="BYE"&&id!==champion)||null : null;
    const thirdPlaces = [];
    if (total >= 2) {
      (rounds[total-2]||[]).forEach(match => {
        const r = results[match.id]; if(!r) return;
        const sl = resolved[match.id]||match.slots||[];
        const loser = sl.find(id=>id&&id!=="BYE"&&id!==r.winner);
        if (loser) thirdPlaces.push(loser);
      });
    }
    const rankRows = [
      { label:"優勝",   id: champion },
      { label:"準優勝", id: runnerUp },
      ...thirdPlaces.map(id=>({ label:"第3位", id })),
    ].filter(r=>r.id);

    const awardData = [["結果","番号","苗字","名前","所属"]];
    rankRows.forEach(row => {
      const p = getPlayer(row.id, players);
      awardData.push([row.label, p?.no||"", p?.sei||"", p?.mei||"", p?.org||""]);
    });
    const ws1 = XL.utils.aoa_to_sheet(awardData);
    ws1["!cols"] = [{wch:8},{wch:6},{wch:10},{wch:10},{wch:16}];
    XL.utils.book_append_sheet(wb, ws1, "入賞者");

    // ── Sheet 2: 試合結果一覧 ──
    const matchData = [["試合No.","回戦","形式","選手1番号","選手1苗字","選手1名前","選手1所属","スコア","選手2番号","選手2苗字","選手2名前","選手2所属","勝者苗字","勝者名前","勝者所属"]];
    rounds.forEach((round, rIdx) => {
      round.forEach(match => {
        const r = results[match.id]; if(!r) return;
        const slots = resolved[match.id]||match.slots||[];
        const real = slots.filter(id=>id&&id!=="BYE");
        const score = match.type===3
          ? real.map(id=>`${getPlayer(id,players)?.sei||id}:${r.tally?.[id]||0}`).join(" ")
          : `${r.p1v}-${r.p2v}`;
        const wp = getPlayer(r.winner, players);
        if (match.type === 3) {
          // 三つ巴: 3選手を1行に
          const ps = real.map(id=>getPlayer(id,players));
          matchData.push([
            match.id.replace("m",""), rname(rIdx,rounds.length), "三つ巴",
            ps[0]?.no||"", ps[0]?.sei||"", ps[0]?.mei||"", ps[0]?.org||"",
            score,
            ps[1]?.no||"", ps[1]?.sei||"", ps[1]?.mei||"", ps[1]?.org||"",
            wp?.sei||"", wp?.mei||"", wp?.org||""
          ]);
        } else {
          const p1 = getPlayer(real[0], players);
          const p2 = getPlayer(real[1], players);
          matchData.push([
            match.id.replace("m",""), rname(rIdx,rounds.length), "2人制",
            p1?.no||"", p1?.sei||"", p1?.mei||"", p1?.org||"",
            score,
            p2?.no||"", p2?.sei||"", p2?.mei||"", p2?.org||"",
            wp?.sei||"", wp?.mei||"", wp?.org||""
          ]);
        }
      });
    });
    const ws2 = XL.utils.aoa_to_sheet(matchData);
    ws2["!cols"] = [{wch:8},{wch:10},{wch:8},{wch:6},{wch:10},{wch:10},{wch:14},{wch:12},{wch:6},{wch:10},{wch:10},{wch:14},{wch:10},{wch:10},{wch:14}];
    XL.utils.book_append_sheet(wb, ws2, "試合結果一覧");

    // ダウンロード
    XL.writeFile(wb, `試合結果_${rank}の部.xlsx`);
  };

  const resolved = useMemo(()=>resolveAll(rounds, results),[rounds,results]);

  /* click match (result entry) */
  const clickMatch = (match) => {
    if (editMode) return;
    const slots = resolved[match.id] || match.slots || [];
    const real = slots.filter(id=>id&&id!=="BYE");
    if (real.length < 2) return;
    setSel({ match, slots });
    const r = results[match.id];
    if (r) {
      setScores(r.scores || [null,null,null]);
      setTiebreakerWinner(r.tiebreakerWinner || null);
    } else {
      setScores([null,null,null]);
      setTiebreakerWinner(null);
    }
    setEntryErr("");
  };

  /* save result */
  const save = () => {
    if (!sel) return;
    const {match, slots} = sel;
    const real = slots.filter(id=>id&&id!=="BYE");
    const playerScores = real.map((_,i) => scores[i]); // scores per real player

    // All scores must be filled
    if (playerScores.some(s => s === null)) {
      setEntryErr("全選手の旗数を入力してください。"); return;
    }
    // Total must be 3
    const total = playerScores.reduce((a,b)=>a+b, 0);
    if (total !== 3) {
      setEntryErr(`旗数の合計が${total}本です。合計3本になるよう入力してください。`); return;
    }

    const isTie1v1 = match.type === 2 && playerScores[0] === playerScores[1]; // 1.5-1.5 impossible with ints, but same
    const isTie3way = match.type === 3 && playerScores[0] === 1 && playerScores[1] === 1 && playerScores[2] === 1;

    if (isTie1v1) {
      setEntryErr("同点の場合は再試合が必要です。"); return;
    }
    if (isTie3way && !tiebreakerWinner) {
      setEntryErr("1-1-1のため、勝者を選択してください。"); return;
    }

    let winner;
    if (isTie3way) {
      winner = tiebreakerWinner;
    } else {
      // Winner = player with most scores
      let maxScore = -1, winnerIdx = 0;
      playerScores.forEach((s,i) => { if(s > maxScore){ maxScore=s; winnerIdx=i; } });
      winner = real[winnerIdx];
    }

    // Build tally for display (reuse for both types)
    const tally = {};
    real.forEach((id,i) => { tally[id] = playerScores[i]; });

    setResults(p=>({...p,[match.id]:{
      winner,
      scores: [...scores],
      tally,
      isTie3way,
      tiebreakerWinner: isTie3way ? tiebreakerWinner : null,
      // legacy fields for 2-person display
      p1v: playerScores[0],
      p2v: playerScores[1] ?? null,
    }}));
    setEntryErr("");
    setSel(null);
  };

  /* final winner */
  const finalMatch = rounds.length>0 ? rounds[rounds.length-1]?.[0] : null;
  const finalWinner = finalMatch ? getWinner(finalMatch.id,results,resolved) : null;

  /* ── EDIT MODE ── */
  const openEdit = (match, rIdx) => {
    if (!editMode) return;
    setEditSel({ match: JSON.parse(JSON.stringify(match)), rIdx });
  };

  const applyEdit = () => {
    if (!editSel) return;
    const {match, rIdx} = editSel;
    setRounds(prev => {
      const next = prev.map((r,ri) => ri!==rIdx ? r : r.map(m => m.id===match.id ? {...match} : m));
      return next;
    });
    // Clear downstream results affected by this match
    setResults(prev => {
      const cleared = {...prev};
      // Remove result for this match and all later rounds
      rounds.forEach((r,ri) => {
        if (ri>=rIdx) r.forEach(m => { delete cleared[m.id]; });
      });
      return cleared;
    });
    setEditSel(null);
  };

  // All available player options (including BYE) for edit panel
  const playerOptions = [
    {id:"BYE", label:"（不戦勝）"},
    ...players.map(p=>({id:p.id, label:`${p.no}. ${p.sei} ${p.mei}　${p.org}`}))
  ];

  /* ── RENDER BRACKET ── */
  const renderBracket = () => {
    if (!rounds.length) return (
      <div className="card" style={{textAlign:"center",padding:40}}>
        <div style={{fontFamily:"'Noto Serif JP',serif",fontSize:14,color:"#888",letterSpacing:2}}>
          設定タブで参加者を登録してトーナメントを生成してください
        </div>
      </div>
    );

    const total = rounds.length;
    const ROW_H = 24;   // px per player row
    const MATCH_PAD = 8; // vertical padding inside a match block

    // Calculate the total height of round 0 (this becomes the fixed column height)
    const round0TotalH = rounds[0].reduce((sum, m) => {
      const rows = m.type === 3 ? 3 : 2;
      return sum + rows * ROW_H + MATCH_PAD;
    }, 0);

    return (
      <div className="b-wrap">
        <div className="b-root">
          {rounds.map((round, rIdx) => {
            const colW = rIdx === 0 ? 230 : 210;
            const matchCount = round.length;

            return (
              <div key={rIdx} className="b-col" style={{width:colW}}>
                <div className="b-col-hdr">{rname(rIdx,total)}</div>
                {/* Fixed-height column body, matches share space equally */}
                <div className="b-body" style={{height: round0TotalH}}>
                  {round.map((match) => {
                    const slots = resolved[match.id]||match.slots||[];
                    const real = slots.filter(id=>id&&id!=="BYE");
                    const r = results[match.id];
                    const winner = getWinner(match.id,results,resolved);
                    const isByeMatch = slots.includes("BYE");
                    const isSeedMatch = !!match.isSeedMatch;
                    const notReady = rIdx > 0 && slots.filter(id=>id&&id!=="BYE").length < 2;
                    const inactive = (isByeMatch && !results[match.id]) || notReady;
                    const isEditing = editSel?.match?.id===match.id;
                    const isSel = sel?.match?.id===match.id;
                    // Each match gets equal share of the column height
                    const mh = Math.floor(round0TotalH / matchCount);

                    return (
                      <div
                        key={match.id}
                        className={`mb ${r?"done":""} ${inactive?"inactive":""} ${isSel?"sel":""} ${isEditing?"editing":""}`}
                        style={{height:mh, minHeight:mh, flex:"none"}}
                        onClick={()=>{
                          if(editMode) openEdit(match,rIdx);
                          else if(!inactive) clickMatch(match);
                        }}
                      >
                        {slots.map((pid,pi)=>{
                          const p = getPlayer(pid,players);
                          const isBye = pid==="BYE";
                          const isW = winner===pid;
                          const isL = (results[match.id] || isByeMatch) && !isW && pid && !isBye;
                          const isSeedPlayer = isSeedMatch && pid && pid !== "BYE";
                          let sc=null;
                          if(r){
                            if(match.type===3) sc=r.tally?.[pid]??0;
                            else sc= pi===0?r.p1v:r.p2v;
                          }
                          return (
                            <div key={pi} className={`pr ${isW?"winner":""} ${isL?"loser":""} ${isBye?"bye":""}`}
                              style={{flex:1}}>
                              <span className="pr-no">{p?p.no:""}</span>
                              <span className="pr-name">
                                {!pid?"未定":isBye?"（不戦勝）":`${p?.sei||""} ${p?.mei||""}`}
                                {isSeedPlayer&&!isBye&&pid&&<span style={{fontSize:9,marginLeft:4,background:"#111",color:"#fff",padding:"0 4px",letterSpacing:1}}>シード</span>}
                              </span>
                              {p&&<span className="pr-org">{p.org}</span>}
                              {sc!==null&&!isBye&&<span className="pr-score">{sc}</span>}
                              {isW&&!isBye&&<span className="pr-arrow">◀</span>}
                            </div>
                          );
                        })}
                        <div className="mb-no">{match.id.replace("m","")}</div>
                      </div>
                    );
                  })}
                </div>
              </div>
            );
          })}
        </div>
      </div>
    );
  };

  return (
    <>
      <style>{CSS}</style>

      {/* HEADER */}
      <div className="hdr no-print">
        <div>
          <div className="hdr-title">試合結果記録　アプリケーション</div>
          <div className="hdr-sub">IAIDO MATCH RESULT RECORDER</div>
        </div>
        <div className="hdr-r">
          <button className="btn btn-sm" onClick={()=>window.print()}>印刷</button>
        </div>
      </div>

      {/* TABS */}
      <div className="tabs no-print">
        {[["setup","設定・参加者"],["bracket","トーナメント表"],["results","結果一覧"]].map(([id,lbl])=>(
          <button key={id} className={`tab ${tab===id?"on":""}`} onClick={()=>setTab(id)}>{lbl}</button>
        ))}
      </div>

      <div className="page">

        {/* ══ SETUP ══ */}
        {tab==="setup" && (
          <div style={{display:"grid",gridTemplateColumns:"260px 1fr",gap:18}}>
            <div>
              <div className="card">
                <div className="card-ttl">大会情報</div>
                <div className="frow">
                  <label>段位</label>
                  <select value={rank} onChange={e=>setRank(e.target.value)}>
                    {RANKS.map(r=><option key={r}>{r}</option>)}
                  </select>
                </div>
                <div className="info" style={{marginTop:6}}>
                  審判：3人固定 / 3本制<br/>
                  試合人数：1=シード、2=2人制、3=三つ巴
                </div>
              </div>
            </div>
            <div>
              <div className="card">
                <div className="card-ttl">参加者CSV取込</div>
                <div className="info" style={{marginBottom:12}}>
                  列順：<code>番号, 苗字, 名前, 所属, 試合人数</code><br/>
                  試合人数：<strong>1</strong>=シード（1人でBYEと対戦）、<strong>2</strong>=2人制（2が2連続で1試合）、<strong>3</strong>=三つ巴（3が3連続で1試合）
                </div>

                {/* hidden file input */}
                <input
                  type="file"
                  accept=".csv,text/csv"
                  style={{display:"none"}}
                  ref={fileInputRef}
                  onChange={e=>{
                    const file = e.target.files?.[0];
                    if (!file) return;
                    const reader = new FileReader();
                    reader.onload = ev => {
                      const text = ev.target.result;
                      setCsvText(text);
                      setPlayers([]);
                      setFileName(file.name);
                      // auto-parse after load
                      parseCsvText(text);
                    };
                    reader.readAsText(file, "UTF-8");
                    // reset so same file can be re-selected
                    e.target.value = "";
                  }}
                />

                {/* Upload button */}
                <div style={{marginBottom:10}}>
                  <button
                    className="btn"
                    style={{width:"100%",padding:"12px",fontSize:13,letterSpacing:2,display:"flex",alignItems:"center",justifyContent:"center",gap:8}}
                    onClick={()=>fileInputRef.current?.click()}
                  >
                    <span style={{fontSize:16}}>📂</span> CSVファイルを選択
                  </button>
                </div>

                {/* File name + status */}
                {fileName && (
                  <div style={{padding:"8px 12px",background:"#f5f5f5",border:"1px solid #ddd",fontSize:12,color:"#555",marginBottom:8,display:"flex",alignItems:"center",gap:8}}>
                    <span style={{fontFamily:"monospace"}}>📄 {fileName}</span>
                    {players.length>0 && <span className="badge badge-fill" style={{marginLeft:"auto"}}>{players.length}名取込済</span>}
                  </div>
                )}

                {/* Error */}
                {csvErr && (
                  <div style={{padding:"7px 12px",background:"#fff0f0",border:"1px solid #c00",color:"#c00",fontSize:12,marginBottom:8}}>
                    {csvErr}
                  </div>
                )}

                {/* Preview of raw text (collapsible feel) */}
                {csvText && (
                  <details style={{marginBottom:10}}>
                    <summary style={{fontSize:11,color:"#888",cursor:"pointer",userSelect:"none",padding:"4px 0"}}>
                      CSVプレビュー（クリックで展開）
                    </summary>
                    <textarea
                      className="csv-box"
                      value={csvText}
                      onChange={e=>{setCsvText(e.target.value);setPlayers([]);setFileName("");}}
                      rows={8}
                      style={{marginTop:6}}
                    />
                  </details>
                )}

                {/* トーナメント生成ボタン */}
                <button
                  className="btn"
                  style={{
                    width:"100%",padding:"10px",fontSize:13,letterSpacing:2,
                    background: players.length>0?"#111":"#fff",
                    color: players.length>0?"#fff":"#bbb",
                    borderColor: players.length>0?"#111":"#ccc",
                    cursor: players.length>0?"pointer":"not-allowed",
                    transition:"all .2s",
                  }}
                  disabled={players.length===0}
                  onClick={generate}
                >
                  {players.length>0 ? "トーナメント生成 →" : "トーナメント生成（CSV取込後に活性）"}
                </button>
              </div>
              {players.length>0 && (
                <div className="card">
                  <div className="card-ttl">参加者一覧</div>
                  <table className="tbl">
                    <thead><tr><th>番号</th><th>苗字</th><th>名前</th><th>所属</th><th>試合人数</th></tr></thead>
                    <tbody>
                      {players.map(p=>(
                        <tr key={p.id}>
                          <td>{p.no}</td><td>{p.sei}</td><td>{p.mei}</td><td>{p.org}</td>
                          <td><span className={p.matchType===1?"badge badge-fill":p.matchType===3?"badge badge-fill":"badge"}>
                            {p.matchType===1?"シード":`${p.matchType}人制`}
                          </span></td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              )}
            </div>
          </div>
        )}

        {/* ══ BRACKET ══ */}
        {tab==="bracket" && (
          <>
            {/* Print title */}
            <div style={{textAlign:"center",marginBottom:14}}>
              <div style={{fontFamily:"'Noto Serif JP',serif",fontSize:20,fontWeight:700,letterSpacing:5}}>
                居合道大会　{rank}の部
              </div>
            </div>

            {finalWinner && <div className="w-banner no-print">優勝：{displayName(finalWinner,players)}</div>}

            {/* Edit mode toggle */}
            <div className="no-print" style={{marginBottom:12,display:"flex",gap:10,alignItems:"center"}}>
              <button
                className={`btn btn-sm ${editMode?"btn-warn btn-out":""}`}
                onClick={()=>{setEditMode(m=>!m);setEditSel(null);}}>
                {editMode?"✕ 編集モード終了":"✎ トーナメント手動編集"}
              </button>
              {editMode && <span className="info">試合枠をクリックして選手・形式を変更できます</span>}
            </div>

            {renderBracket()}

            {rounds.length>0 && !editMode && (
              <div className="info no-print" style={{marginTop:10}}>
                試合枠をクリックして結果を入力。◀ が勝者です。
              </div>
            )}
          </>
        )}

        {/* ══ RESULTS ══ */}
        {tab==="results" && (
          <>
            {/* ── 入賞者一覧 ── */}
            {(() => {
              if (rounds.length === 0) return null;
              const total = rounds.length;

              // 決勝
              const finalMatch = rounds[total-1]?.[0];
              const finalRes = finalMatch ? results[finalMatch.id] : null;
              const champion = finalRes?.winner || null;

              // 準優勝：決勝の敗者
              const finalSlots = finalMatch ? (resolved[finalMatch.id]||finalMatch.slots||[]) : [];
              const runnerUp = finalRes
                ? finalSlots.find(id=>id&&id!=="BYE"&&id!==champion) || null
                : null;

              // 3位：準決勝の敗者2人
              const thirdPlaces = [];
              if (total >= 2) {
                const semiMatches = rounds[total-2] || [];
                semiMatches.forEach(match => {
                  const r = results[match.id];
                  if (!r) return;
                  const slots = resolved[match.id]||match.slots||[];
                  const loser = slots.find(id=>id&&id!=="BYE"&&id!==r.winner);
                  if (loser) thirdPlaces.push(loser);
                });
              }

              const rankRows = [
                { label:"優　勝", id: champion },
                { label:"準優勝", id: runnerUp },
                ...thirdPlaces.map(id=>({ label:"第３位", id })),
              ];

              const hasAny = rankRows.some(r=>r.id);
              if (!hasAny) return null;

              return (
                <div className="card" style={{marginBottom:16}}>
                  <div className="card-ttl">入賞者　—　{rank}の部</div>
                  <table className="tbl">
                    <thead>
                      <tr><th style={{width:90}}>結果</th><th>苗字</th><th>名前</th><th>所属</th></tr>
                    </thead>
                    <tbody>
                      {rankRows.map((row,i)=>{
                        const p = getPlayer(row.id, players);
                        return (
                          <tr key={i} style={{background: i===0?"#f0f0f0":"#fff"}}>
                            <td style={{fontFamily:"'Noto Serif JP',serif",fontWeight:700,letterSpacing:2,fontSize:13}}>
                              {row.id ? row.label : "—"}
                            </td>
                            <td style={{fontWeight: i===0?700:400}}>{p?.sei||"—"}</td>
                            <td style={{fontWeight: i===0?700:400}}>{p?.mei||"—"}</td>
                            <td style={{color:"#666"}}>{p?.org||"—"}</td>
                          </tr>
                        );
                      })}
                    </tbody>
                  </table>
                </div>
              );
            })()}

            {/* ── 全試合結果 ── */}
            <div className="card">
            <div className="card-ttl" style={{display:"flex",alignItems:"center",justifyContent:"space-between"}}>
              <span>試合結果一覧　—　{rank}の部</span>
              {Object.keys(results).length>0 && (
                <button className="btn btn-sm" onClick={exportExcel} style={{fontFamily:"'Noto Sans JP',sans-serif",letterSpacing:1}}>
                  📥 Excelダウンロード
                </button>
              )}
            </div>
            {Object.keys(results).length===0
              ? <div className="info">まだ結果が入力されていません。</div>
              : (
                <table className="tbl">
                  <thead><tr><th>No.</th><th>回戦</th><th>形式</th><th>試合者</th><th>スコア</th><th>勝者</th></tr></thead>
                  <tbody>
                    {rounds.map((round,rIdx)=>round.map(match=>{
                      const r=results[match.id]; if(!r) return null;
                      const slots=resolved[match.id]||match.slots||[];
                      const real=slots.filter(id=>id&&id!=="BYE");
                      return (
                        <tr key={match.id}>
                          <td>{match.id.replace("m","")}</td>
                          <td>{rname(rIdx,rounds.length)}</td>
                          <td><span className={match.type===3?"badge badge-fill":"badge"}>{match.type===3?"三つ巴":"2人制"}</span></td>
                          <td>{real.map(id=>{const p=getPlayer(id,players);return p?`${p.no}.${p.sei}`:id;}).join("　vs　")}</td>
                          <td style={{fontFamily:"monospace",fontWeight:700}}>
                            {match.type===3
                              ? real.map(id=>`${getPlayer(id,players)?.sei||id}:${r.tally?.[id]||0}`).join(" ")
                              : `${r.p1v}－${r.p2v}`}
                          </td>
                          <td style={{fontWeight:700}}>{displayName(r.winner,players)}</td>
                        </tr>
                      );
                    }))}
                  </tbody>
                </table>
              )}
            </div>
          </>
        )}
      </div>

      {/* ══ RESULT ENTRY PANEL ══ */}
      {sel && (
        <>
          <div className="overlay no-print" onClick={()=>setSel(null)}/>
          <div className="panel no-print">
            <div className="panel-hdr">
              <span>{sel.match.type===3?"三つ巴　結果入力":"2人制　結果入力"}</span>
              <button className="panel-close" onClick={()=>setSel(null)}>✕</button>
            </div>
            <div className="panel-body">
              {(() => {
                const real = sel.slots.filter(id=>id&&id!=="BYE");
                const filledScores = real.map((_,i)=>scores[i]).filter(s=>s!==null);
                const total = filledScores.reduce((a,b)=>a+b,0);
                const allFilled = real.every((_,i)=>scores[i]!==null);
                const isTie3way = sel.match.type===3 && allFilled && scores[0]===1 && scores[1]===1 && scores[2]===1;
                const totalOk = allFilled && total===3;

                return (
                  <>
                    <div className="info" style={{marginBottom:12}}>
                      旗数の合計が必ず<strong>3本</strong>になるよう入力してください。
                      {sel.match.type===3 && <span>　（例：3-0-0、2-1-0、1-1-1）</span>}
                    </div>

                    {real.map((pid, pi) => {
                      const p = getPlayer(pid, players);
                      return (
                        <div className="pbox" key={pid}>
                          <div className="pbox-name">
                            <span>{p ? p.no : ""}.　{displayName(pid, players)}</span>
                            <span className="pbox-org">{p?.org}</span>
                          </div>
                          <div className="sub-lbl">取得旗数</div>
                          <div className="score-row">
                            {[0,1,2,3].map(v=>(
                              <button key={v}
                                className={`sbtn ${scores[pi]===v?"a":""}`}
                                onClick={()=>{
                                  const ns=[...scores]; ns[pi]=v; setScores(ns);
                                  setTiebreakerWinner(null); // reset on score change
                                  setEntryErr("");
                                }}>
                                {v}
                              </button>
                            ))}
                          </div>
                        </div>
                      );
                    })}

                    {/* Total indicator */}
                    {allFilled && (
                      <div className="verdict">
                        <div style={{display:"flex",justifyContent:"space-between",marginBottom:6}}>
                          <span>合計</span>
                          <span style={{fontWeight:700,color: totalOk?"#111":"#c00"}}>
                            {total}本　{totalOk?"✓":"← 3本にしてください"}
                          </span>
                        </div>

                        {/* Normal win */}
                        {totalOk && !isTie3way && (()=>{
                          let maxS=-1, winIdx=0;
                          real.forEach((_,i)=>{ if((scores[i]??-1)>maxS){maxS=scores[i];winIdx=i;} });
                          // 2人制で同点チェック
                          if(sel.match.type===2 && scores[0]===scores[1]) return (
                            <div style={{color:"#c00",marginTop:4}}>同点のため再試合が必要です</div>
                          );
                          return (
                            <div className="verdict-win">
                              勝者：{displayName(real[winIdx], players)}
                              　（{real.map((_,i)=>scores[i]).join("－")}）
                            </div>
                          );
                        })()}

                        {/* 1-1-1 tiebreaker */}
                        {isTie3way && (
                          <div style={{marginTop:6}}>
                            <div className="sub-lbl" style={{marginBottom:8}}>
                              ⚠ 1-1-1　— 勝者を選択してください
                            </div>
                            <div style={{display:"flex",flexDirection:"column",gap:6}}>
                              {real.map(pid=>(
                                <button key={pid}
                                  className={`btn btn-sm ${tiebreakerWinner===pid?"":"btn-out"}`}
                                  style={{textAlign:"left",padding:"8px 12px"}}
                                  onClick={()=>{ setTiebreakerWinner(pid); setEntryErr(""); }}>
                                  {tiebreakerWinner===pid?"◀ ":""}{displayName(pid,players)}
                                </button>
                              ))}
                            </div>
                            {tiebreakerWinner && (
                              <div className="verdict-win" style={{marginTop:8}}>
                                勝者：{displayName(tiebreakerWinner, players)}（1-1-1）
                              </div>
                            )}
                          </div>
                        )}
                      </div>
                    )}

                    {entryErr && <div className="verdict-err">{entryErr}</div>}
                  </>
                );
              })()}
            </div>
            <div className="panel-foot">
              <button className="btn" style={{flex:1}} onClick={save}>結果を確定</button>
              <button className="btn btn-out" onClick={()=>setSel(null)}>キャンセル</button>
            </div>
          </div>
        </>
      )}

      {/* ══ EDIT PANEL ══ */}
      {editSel && (
        <>
          <div className="overlay no-print" onClick={()=>setEditSel(null)}/>
          <div className="panel no-print">
            <div className="panel-hdr">
              <span>試合編集　— {editSel.match.id.replace("m","試合")}</span>
              <button className="panel-close" onClick={()=>setEditSel(null)}>✕</button>
            </div>
            <div className="panel-body">

              {/* 試合形式 */}
              <div className="edit-section">
                <div className="edit-section-ttl">試合形式</div>
                <div style={{display:"flex",gap:10}}>
                  {[2,3].map(t=>(
                    <button key={t}
                      className={`btn btn-sm ${editSel.match.type===t?"":"btn-out"}`}
                      onClick={()=>{
                        const m={...editSel.match, type:t};
                        if(t===3&&m.slots.length<3) m.slots=[...m.slots,null];
                        if(t===2&&m.slots.length>2) m.slots=m.slots.slice(0,2);
                        setEditSel({...editSel, match:m});
                      }}>
                      {t===3?"三つ巴（3人制）":"2人制"}
                    </button>
                  ))}
                </div>
              </div>

              {/* 選手スロット */}
              <div className="edit-section">
                <div className="edit-section-ttl">試合者</div>
                {editSel.match.slots.map((pid, si)=>(
                  <div className="slot-row" key={si}>
                    <span className="slot-label">選手{si+1}</span>
                    <select
                      className="player-select"
                      value={pid||""}
                      onChange={e=>{
                        const ns=[...editSel.match.slots];
                        ns[si]=e.target.value||null;
                        setEditSel({...editSel, match:{...editSel.match, slots:ns}});
                      }}>
                      <option value="">（未設定）</option>
                      {playerOptions.map(o=>(
                        <option key={o.id} value={o.id}>{o.label}</option>
                      ))}
                    </select>
                  </div>
                ))}
              </div>

              <div className="info">
                ※ この試合以降の結果はリセットされます。
              </div>
            </div>
            <div className="panel-foot">
              <button className="btn" style={{flex:1}} onClick={applyEdit}>変更を適用</button>
              <button className="btn btn-out" onClick={()=>setEditSel(null)}>キャンセル</button>
            </div>
          </div>
        </>
      )}
    </>
  );
}
