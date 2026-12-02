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
