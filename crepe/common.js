/* お客さん用とスタッフ用で共通の小道具 */
function ymd(d){d=d||new Date();return d.getFullYear()+String(d.getMonth()+1).padStart(2,"0")+String(d.getDate()).padStart(2,"0")}
// 日替わりQRの照合用。合言葉はページの中にあるので「強い鍵」ではなく、前の日のQRの写真で押せないようにするためのもの
function qrSig(loc,day,spot){const s=loc+"|"+day+"|"+(spot||"")+"|"+CARD.secret;let h=2166136261;
  for(const ch of s){h^=ch.codePointAt(0);h=Math.imul(h,16777619)>>>0}return h.toString(36).slice(-6)}
function stampUrl(loc,day,spot){const u=new URL("index.html",location.href);u.search="";u.hash="";
  u.searchParams.set("l",loc);u.searchParams.set("d",day);if(spot)u.searchParams.set("p",spot);u.searchParams.set("k",qrSig(loc,day,spot));return u.href}
function esc(s){return String(s??"").replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]))}
