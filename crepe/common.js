/* お客さん用とスタッフ用で共通の小道具 */
function ymd(d){d=d||new Date();return d.getFullYear()+String(d.getMonth()+1).padStart(2,"0")+String(d.getDate()).padStart(2,"0")}
// 日替わりQRの照合用。合言葉はページの中にあるので「強い鍵」ではなく、前の日のQRの写真で押せないようにするためのもの
function qrSig(loc,day,spot){const s=loc+"|"+day+"|"+(spot||"")+"|"+CARD.secret;let h=2166136261;
  for(const ch of s){h^=ch.codePointAt(0);h=Math.imul(h,16777619)>>>0}return h.toString(36).slice(-6)}
// order：スタッフが押した注文（"メニュー番号x個数" を . でつなぐ）、code：照合番号。どちらも合言葉の照合に含める
function stampUrl(loc,day,spot,order,code){const u=new URL("index.html",location.href);u.search="";u.hash="";
  u.searchParams.set("l",loc);u.searchParams.set("d",day);if(spot)u.searchParams.set("p",spot);
  if(order)u.searchParams.set("o",order);if(code)u.searchParams.set("c",code);
  u.searchParams.set("k",qrSig(loc,day,(spot||"")+(order||code?"|"+(order||"")+"|"+(code||""):"")));return u.href}
// メニューを1列に並べたもの（番号でQRに入れる）
function menuFlat(){return CARD.menu.flatMap(g=>g.items)}
function decodeOrder(o){const flat=menuFlat(),out=[];String(o||"").split(".").filter(Boolean).forEach(p=>{const [i,n]=p.split("x");const name=flat[+i];if(name)out.push({name,n:Math.max(1,Math.min(99,+n||1))})});return out}
function esc(s){return String(s??"").replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]))}

/* ---------- スマホから変えられる設定（特典・メニューなど） ----------
   スタッフ画面の「特典・メニューの設定」で変えた内容は、お店のシートの「設定」タブに保存され、
   お客さんのページは開いたときにそれを読んで config.js の値に上書きします。
   trackUrl が空（デモ）のときは、そのスマホの中だけに保存します。 */
const CFG_KEY="crepe-card-cfg", CFG_FIELDS=["reward","goal","menu","reasons","staffPin","minGapHours","photos"];
function cfgClean(o){const c={};if(!o||typeof o!=="object")return c;
  if(typeof o.reward==="string"&&o.reward.trim())c.reward=o.reward.trim().slice(0,40);
  if(+o.goal>=2&&+o.goal<=30)c.goal=Math.round(+o.goal);
  if(/^\d{4}$/.test(String(o.staffPin||"")))c.staffPin=String(o.staffPin);
  if(o.minGapHours!==undefined&&o.minGapHours!==""&&+o.minGapHours>=0&&+o.minGapHours<=24)c.minGapHours=+o.minGapHours;
  if(Array.isArray(o.reasons)){const r=o.reasons.map(x=>String(x).trim().slice(0,30)).filter(Boolean).slice(0,20);if(r.length)c.reasons=r}
  if(Array.isArray(o.menu)){const m=o.menu.map(g=>({group:String(g&&g.group||"").trim().slice(0,20)||"メニュー",items:(g&&Array.isArray(g.items)?g.items:[]).map(x=>String(x).trim().slice(0,30)).filter(Boolean).slice(0,40)})).filter(g=>g.items.length).slice(0,10);if(m.length)c.menu=m}
  // 商品の写真：{商品名: 画像のURL}。本番はお店のGoogleドライブの画像、デモはスマホの中の画像
  if(o.photos&&typeof o.photos==="object"){const names=(c.menu||CARD.menu||[]).flatMap(g=>g.items),p={};
    Object.keys(o.photos).forEach(k=>{const v=String(o.photos[k]||"");if(names.includes(k)&&(/^https:\/\/[^\s"'<>]+$/.test(v)||(/^data:image\/(jpeg|png|webp);base64,[A-Za-z0-9+\/=]+$/.test(v)&&v.length<400000)))p[k]=v});c.photos=p}
  return c}
function photoOf(name){return (CARD.photos||{})[name]||""}
function cfgApply(o){const c=cfgClean(o);CFG_FIELDS.forEach(k=>{if(c[k]!==undefined)CARD[k]=c[k]});return c}
function cfgCached(){try{return JSON.parse(localStorage.getItem(CFG_KEY)||"null")}catch(e){return null}}
function cfgStore(o){try{localStorage.setItem(CFG_KEY,JSON.stringify(cfgClean(o)))}catch(e){}}
// お店のシートから最新の設定を読む。変わっていれば true
async function cfgLoad(ms){if(!CARD.trackUrl)return false;
  try{const ctl=new AbortController(),t=setTimeout(()=>ctl.abort(),ms||4000);
    const r=await fetch(CARD.trackUrl+(CARD.trackUrl.includes("?")?"&":"?")+"cfg=1&_="+Date.now(),{signal:ctl.signal});clearTimeout(t);
    const j=await r.json();if(!j||!j.ok||!j.cfg)return false;
    const before=JSON.stringify(cfgCached()||{}),c=cfgClean(j.cfg);cfgStore(c);cfgApply(c);return JSON.stringify(c)!==before}catch(e){return false}}
cfgApply(cfgCached());

/* ---------- カードの引き継ぎ ----------
   引き継ぎ番号：お客さんの匿名IDの最後の6文字（大文字）。スタッフ画面で探して、その日だけ使えるQRを出す */
function handoverCode(id){return String(id||"").slice(-6).toUpperCase()}
function restoreUrl(code,day){const u=new URL("index.html",location.href);u.search="";u.hash="";
  u.searchParams.set("r",code);u.searchParams.set("d",day);u.searchParams.set("k",qrSig("restore",day,code));return u.href}
async function findCard(code){const r=await fetch(CARD.trackUrl+(CARD.trackUrl.includes("?")?"&":"?")+"restore="+encodeURIComponent(code)+"&_="+Date.now());return r.json()}
