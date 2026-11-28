const fs=require('fs');
const sharp=require('/home/claude/.npm-global/lib/node_modules/sharp');
const PAD ={16:0,20:1,24:1,32:2,40:2,48:3,64:4,80:5,96:6};
const LINE={16:1,20:1,24:1,32:1,40:2,48:2,64:2,80:2,96:3};
const TRI ={16:6,20:7,24:8,32:10,40:13,48:16,64:20,80:25,96:30}; // corner hypotenuse "sum" in px
const DARK='#212121', BG='#FFFFFF', BLUE_FILL='#81ADFF', BLUE_LINE='#3A7AF1';
const GB={x:347.53,y:452.4,w:388.13-347.53,h:543.54-452.4};
const glyph=`<g transform="matrix(1.2336451,0,0,1.2336451,-151.67415,-645.43182)"><g transform="matrix(0.88297582,0,0,0.6067173,281.69815,580.95755)" fill="${DARK}" stroke="${DARK}" stroke-width="3.32249" stroke-linejoin="miter" stroke-miterlimit="4" fill-rule="evenodd">
<path d="m 160.12313,574.09489 c -9.10291,-19.1184 9.16153,-31.50117 14.38358,-47.0939 l -24.26858,-16.32908 9.43573,6.21446 c 9.10292,19.11841 -9.16152,31.50114 -14.38358,47.09389 l 24.26858,16.32908 z"/>
<path d="m 168.28672,629.41985 c -31.37756,-25.12462 -16.69264,-44.03409 1.90924,-49.67802 -32.51118,-0.40255 -44.29833,31.80916 -1.90924,49.67802 z"/></g></g>`;
const f=n=>+n.toFixed(3);
function svgFor(S){
  const p=PAD[S],w=LINE[S],t=TRI[S];
  const gap=(w===1&&S>=24)?w+0.5:w;
  const f0=p+w/2, fs_=S-2*p-w, innerS=S-2*p-2*w;
  const gh=innerS*0.80, gw=gh*GB.w/GB.h, gx=S/2-gw/2, gy=S/2-gh/2;
  const a=.706*t,u=.797*t,v=.202*t;
  const poly=`0,0 ${f(a)},0 ${f(u)},${f(v)} ${f(v)},${f(u)} 0,${f(a)}`;
  const T=[`translate(0 0)`,`translate(${S} 0) scale(-1 1)`,`translate(0 ${S}) scale(1 -1)`,`translate(${S} ${S}) scale(-1 -1)`];
  const defs=T.map((tx,i)=>`<clipPath id="c${i}"><polygon transform="${tx}" points="${poly}"/></clipPath>`).join('');
  const mask=T.map(tx=>`<polygon transform="${tx}" points="${poly}" fill="#000" stroke="#000" stroke-width="${2*gap}" stroke-linejoin="miter"/>`).join('');
  const corners=T.map((tx,i)=>`<g clip-path="url(#c${i})"><polygon transform="${tx}" points="${poly}" fill="${BLUE_FILL}" stroke="${BLUE_LINE}" stroke-width="${2*w}" stroke-linejoin="miter"/></g>`).join('');
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${S}" height="${S}" viewBox="0 0 ${S} ${S}">
<defs>${defs}<mask id="cut" maskUnits="userSpaceOnUse" x="0" y="0" width="${S}" height="${S}"><rect width="${S}" height="${S}" fill="#fff"/>${mask}</mask></defs>
<g mask="url(#cut)"><rect x="${f0}" y="${f0}" width="${fs_}" height="${fs_}" fill="${BG}" stroke="${DARK}" stroke-width="${w}"/></g>
<svg x="${f(gx)}" y="${f(gy)}" width="${f(gw)}" height="${f(gh)}" viewBox="${GB.x} ${GB.y} ${GB.w} ${GB.h}" preserveAspectRatio="xMidYMid meet" overflow="hidden">${glyph}</svg>
${corners}
</svg>`;
}
(async()=>{
  fs.mkdirSync('o3/svg',{recursive:true});fs.mkdirSync('o3/png',{recursive:true});
  const sizes=Object.keys(PAD).map(Number);
  for(const S of sizes){const svg=svgFor(S);fs.writeFileSync(`o3/svg/icon-${S}.svg`,svg);
    await sharp(Buffer.from(svg),{density:72}).ensureAlpha().png({compressionLevel:9}).toFile(`o3/png/icon-${S}.png`);}
  const scale=4,pad=16,W=sizes.reduce((x,s)=>x+s*scale+pad,pad),H=96*scale+2*pad;
  for(const [n,bg] of [['light','#f3f3f3'],['dark','#1f1f1f']]){
    const comps=[];let x=pad;
    for(const S of sizes){comps.push({input:await sharp(`o3/png/icon-${S}.png`).resize(S*scale,S*scale,{kernel:'nearest'}).toBuffer(),left:x,top:pad});x+=S*scale+pad;}
    await sharp({create:{width:W,height:H,channels:3,background:bg}}).composite(comps).png().toFile(`o3/sheet-${n}.png`);}
})();
