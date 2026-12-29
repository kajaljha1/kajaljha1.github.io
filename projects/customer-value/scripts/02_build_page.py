"""Puts the results into one web page that works without a server or an internet connection.   python 02_build_page.py"""
from pathlib import Path
here = Path(__file__).resolve().parents[1]
PAGE = r"""<!DOCTYPE html>
<html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<title>Which customers are slipping away?</title>
<meta name="description" content="Interactive customer analysis built on the public Online Retail dataset.">
<style>
:root{--ink:#1F2D3D;--grey:#5F6B7A;--line:#E1E6ED;--pale:#F4F6F9;--blue:#1D6FD0;--mute:#A9B4C2;--warn:#B3261E}
*{box-sizing:border-box}body{margin:0;font:16px/1.5 system-ui,"Segoe UI",sans-serif;color:var(--ink);background:#fff}
main{max-width:1120px;margin:0 auto;padding:28px 20px 60px}h1{font-size:clamp(26px,4vw,36px);line-height:1.15;margin:0 0 8px}h2{font-size:20px;margin:0 0 4px}
p{margin:0 0 12px;max-width:70ch}.sub{color:var(--grey)}.note{color:var(--grey);font-size:14px}
.tiles{display:grid;grid-template-columns:repeat(4,1fr);gap:1px;background:var(--line);border:1px solid var(--line);margin:24px 0 36px}.tiles div{background:#fff;padding:16px}
.tiles b{display:block;font-size:28px;line-height:1.2}.tiles span{color:var(--grey);font-size:14px}
section{margin:0 0 44px}.two{display:grid;grid-template-columns:1fr 1fr;gap:40px}
.row{display:grid;grid-template-columns:110px 1fr;gap:4px 12px;align-items:center;width:100%;padding:8px 4px;border:0;border-bottom:1px solid var(--line);background:none;font:inherit;color:inherit;text-align:left;cursor:pointer}
.row:hover{background:var(--pale)}.row[aria-pressed=true]{background:#E9F1FC;font-weight:600}.bars i{display:flex;align-items:center;gap:8px;font-style:normal;font-size:13px;font-weight:400;height:18px}.bars u{display:block;height:12px;border-radius:0 3px 3px 0;min-width:2px}
.key{display:flex;gap:18px;font-size:14px;color:var(--grey);margin:6px 0}.key i{display:inline-block;width:11px;height:11px;border-radius:2px;margin-right:6px}
.ctl{display:flex;flex-wrap:wrap;gap:16px 28px;align-items:end;background:var(--pale);padding:16px;margin:12px 0}.ctl label{font-size:14px;color:var(--grey)}.ctl input,.ctl select{display:block;font:inherit;color:var(--ink);margin-top:4px}
.ctl select,.ctl input[type=search]{padding:7px 9px;border:1px solid var(--mute);border-radius:4px;background:#fff;min-height:40px}.ctl input[type=range]{width:220px;accent-color:var(--blue);height:32px}
button.dl{font:inherit;min-height:40px;padding:7px 14px;border:1px solid var(--blue);background:var(--blue);color:#fff;border-radius:4px;cursor:pointer}:focus-visible{outline:3px solid #7DB1F2;outline-offset:2px}
.scroll{overflow-x:auto}table{border-collapse:collapse;width:100%;font-size:14px;font-variant-numeric:tabular-nums}th,td{padding:7px 10px;text-align:right;border-bottom:1px solid var(--line);white-space:nowrap}
th{font-weight:600;background:var(--ink);color:#fff}th:first-child,td:first-child,.l{text-align:left}.heat td{border:2px solid #fff;padding:6px;text-align:center}.heat td:first-child{text-align:left}.heat th{text-align:center;padding:6px}
svg{width:100%;height:auto;display:block}svg text{font-size:12px;fill:var(--grey)}#tip{min-height:24px;font-size:14px;color:var(--ink)}
@media(max-width:760px){.tiles{grid-template-columns:1fr 1fr}.two{grid-template-columns:1fr}.tiles b{font-size:23px}}
</style></head><body><main>
<h1>Which customers are slipping away?</h1>
<p class="sub">A UK online gift shop, 1 December 2010 to 9 December 2011. Real, public data: customers are shown by number only.</p>
<div class="tiles" id="tiles"></div>
<div class="two">
<section><h2>A third of customers bring in most of the sales</h2><p class="note">Choose a group to see its customers in the list below.</p>
<div class="key"><span><i style="background:var(--mute)"></i>Share of customers</span><span><i style="background:var(--blue)"></i>Share of net sales</span></div><div id="groups"></div></section>
<section><h2>Net sales by month</h2><p class="note">December 2011 has only nine days.</p><div id="months"></div><p id="tip" aria-live="polite">Point at a bar, or tap it, for details.</p></section>
</div>
<section><h2>Who should we contact first?</h2>
<p>A customer is slipping away when they have ordered at least four times, but have now been quiet for much longer than their own usual gap. Move the slider to be more or less strict.</p>
<div class="ctl"><label>Quiet for more than <b id="xv"></b> their usual gap<input type="range" id="x" min="1.5" max="5" step="0.5" value="2"></label>
<label>Country<select id="country"></select></label><label>Customer number<input type="search" id="find" inputmode="numeric" size="10"></label><button class="dl" id="dl">Download this list</button></div>
<p id="count" aria-live="polite"></p><div class="scroll"><table><thead><tr><th>Customer</th><th class="l">Country</th><th>Orders</th><th>Last order</th><th>Days quiet</th><th>Usual gap</th><th>Net sales</th></tr></thead><tbody id="list"></tbody></table></div></section>
<section><h2>Do new customers come back?</h2><p>Each row is the group who first ordered in that month. The numbers show the percentage who ordered again in each later month.</p>
<div class="scroll"><table class="heat" id="heat"></table></div><p class="note">The December 2010 row is higher because the data starts there: many of those were already customers. The last figure in each row covers only nine days.</p></section>
<section><h2>How the figures were made</h2><div class="scroll"><table style="max-width:560px" id="log"></table></div>
<p style="margin-top:14px">Net sales are product sales after returns, excluding postage and fees. Sales without a customer number (<span id="unk"></span>) count in the monthly total but not in the customer groups. "Regular" and the other groups are rules I chose, and are easy to change. This shows who went quiet, not why.</p>
<p class="note">Data: Chen, D. (2015). Online Retail [Dataset]. UCI Machine Learning Repository. <a href="https://doi.org/10.24432/C5BW33">doi.org/10.24432/C5BW33</a>. Licensed under <a href="https://creativecommons.org/licenses/by/4.0/">CC BY 4.0</a>. The data was cleaned and summarised for this page.</p></section>
</main><script>const D=/*DATA*/;
const $=i=>document.getElementById(i),gbp=v=>(v<0?"-":"")+"£"+Math.abs(Math.round(v)).toLocaleString("en-GB"),pc=(a,b)=>(100*a/b).toFixed(1)+"%",day=s=>Date.parse(s)/864e5,END=day(D.last_day);
const C=D.customers.map(c=>({id:c[0],country:c[1],orders:c[2],last:c[4],first:c[3],gap:c[5],net:c[6],quiet:END-day(c[4])}));
const nice=s=>new Date(s+"T00:00:00Z").toLocaleDateString("en-GB",{day:"numeric",month:"short",year:"numeric",timeZone:"UTC"}),mon=s=>new Date(s+"-01T00:00:00Z").toLocaleDateString("en-GB",{month:"short",year:"2-digit",timeZone:"UTC"});
const G=["Regular","Occasional","One order","New","Slipping away"];let pick="Slipping away",shown=[];
function group(c,x){return END-day(c.first)<=60?"New":c.orders===1?"One order":c.orders<4?"Occasional":c.quiet>Math.max(60,x*(c.gap||0))?"Slipping away":"Regular"}
function draw(){const x=+$("x").value;$("xv").textContent=x+" times";const S=Object.fromEntries(G.map(g=>[g,{n:0,v:0}]));let all=0;
 for(const c of C){c.g=group(c,x);S[c.g].n++;S[c.g].v+=c.net;all+=c.net}
 $("tiles").innerHTML=[[`£${(D.total[0]/1e6).toFixed(2)}m`,"net product sales"],[C.length.toLocaleString("en-GB"),"customers with a number"],[pc(S.Regular.v,all),`of their sales come from ${S.Regular.n.toLocaleString("en-GB")} regular customers`],[S["Slipping away"].n,`good customers slipping away, who spent ${gbp(S["Slipping away"].v)}`]].map(t=>`<div><b>${t[0]}</b><span>${t[1]}</span></div>`).join("");
 $("groups").innerHTML=G.map(g=>`<button class="row" data-g="${g}" aria-pressed="${g===pick}"><span>${g}</span><span class="bars"><i><u style="width:${75*S[g].n/C.length}%;background:var(--mute)"></u>${pc(S[g].n,C.length)}</i><i><u style="width:${75*S[g].v/all}%;background:var(--blue)"></u>${pc(S[g].v,all)}</i></span></button>`).join("");
 const k=$("country").value,f=$("find").value.trim();shown=C.filter(c=>c.g===pick&&(!k||c.country===k)&&String(c.id).startsWith(f)).sort((a,b)=>b.net-a.net);
 $("count").innerHTML=`<b>${pick}: ${shown.length.toLocaleString("en-GB")} customers</b> who spent ${gbp(shown.reduce((s,c)=>s+c.net,0))} in the period.`+(shown.length>20?" The top 20 are shown.":"");
 $("list").innerHTML=shown.slice(0,20).map(c=>`<tr><td>${c.id}</td><td class="l">${c.country}</td><td>${c.orders}</td><td>${nice(c.last)}</td><td>${c.quiet}</td><td>${c.gap==null?"":Math.round(c.gap)+(Math.round(c.gap)===1?" day":" days")}</td><td>${gbp(c.net)}</td></tr>`).join("")||'<tr><td colspan="7">No customers match.</td></tr>'}
$("country").innerHTML='<option value="">All countries</option>'+[...new Set(C.map(c=>c.country))].sort().map(c=>`<option>${c}</option>`).join("");
$("groups").onclick=e=>{const b=e.target.closest("[data-g]");if(b){pick=b.dataset.g;draw();document.querySelector(`[data-g="${pick}"]`).focus()}};for(const i of["x","country","find"])$(i).oninput=draw;
$("dl").onclick=()=>{const t=["Customer,Country,Orders,Last order,Days quiet,Usual gap,Net sales GBP",...shown.map(c=>[c.id,`"${c.country}"`,c.orders,c.last,c.quiet,c.gap??"",c.net].join(","))].join("\n");const a=document.createElement("a");a.href=URL.createObjectURL(new Blob([t],{type:"text/csv"}));a.download=pick.toLowerCase().replaceAll(" ","_")+"_customers.csv";a.click()};
{const M=D.months,W=520,H=230,top=1.5e6,bw=(W-44)/M.length;let s="";for(const v of[0,5e5,1e6,1.5e6]){const y=H-24-(H-44)*v/top;s+=`<line x1="44" x2="${W}" y1="${y}" y2="${y}" stroke="#E1E6ED"/><text x="38" y="${y+4}" text-anchor="end">${v?"£"+v/1e6+"m":"0"}</text>`}
 M.forEach((m,i)=>{const h=(H-44)*m[1]/top,x=44+i*bw;s+=`<rect x="${x+3}" y="${H-24-h}" width="${bw-6}" height="${h}" rx="2" fill="${i===M.length-1?"#A9B4C2":"#1D6FD0"}"/><rect class="hit" data-i="${i}" x="${x}" y="0" width="${bw}" height="${H-20}" fill="transparent"/>`;if(i%3===0)s+=`<text x="${x+bw/2}" y="${H-6}" text-anchor="middle">${mon(m[0])}</text>`});
 $("months").innerHTML=`<svg viewBox="0 0 ${W} ${H}" role="img" aria-label="Net sales by month. The highest month is November 2011.">${s}</svg>`;$("months").onpointerover=$("months").onclick=e=>{const i=e.target.dataset?.i;if(i!=null)$("tip").textContent=`${mon(M[i][0])}: ${gbp(M[i][1])} from ${M[i][2].toLocaleString("en-GB")} orders`}}
{const R={};for(const[m,k,n]of D.repeat)(R[m]??=[])[k]=n;const ks=[...Array(13).keys()].slice(1);$("heat").innerHTML=`<tr><th>First order</th><th>Customers</th>${ks.map(k=>`<th>+${k}</th>`).join("")}</tr>`+Object.entries(R).slice(0,-1).map(([m,a])=>`<tr><td>${mon(m)}</td><td>${a[0]}</td>${ks.map(k=>{if(a[k]==null)return"<td></td>";const p=100*a[k]/a[0],t=Math.min(1,p/50);return`<td style="background:rgba(29,111,208,${(.06+.84*t).toFixed(2)});color:${t>.62?"#fff":"#1F2D3D"}">${p.toFixed(0)}</td>`}).join("")}</tr>`).join("")}
$("log").innerHTML=D.log.map(r=>`<tr><td>${r[0]}</td><td>${r[1].toLocaleString("en-GB")}</td></tr>`).join("");$("unk").textContent=gbp(D.total[1]);draw();
</script></body></html>
"""
page = PAGE.replace("/*DATA*/", (here / "output/results.json").read_text(encoding="utf-8")); (here / "output/customer_report.html").write_text(page, encoding="utf-8", newline="\n"); print(f"{len(page) // 1024} KB")
