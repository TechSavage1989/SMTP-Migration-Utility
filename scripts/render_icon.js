// Renders src/app/Assets/app-icon.svg to PNGs at every icon size with Chromium.
// node scripts/render_icon.js src/app/Assets/app-icon.svg <out dir>; then
// python scripts/make_icon.py <out dir> writes src/app/Assets/SmtpMigrationUtility.ico.
const {chromium}=require('playwright');const fs=require('fs');
(async()=>{const svg=fs.readFileSync(process.argv[2],'utf8');const out=process.argv[3];
const b=await chromium.launch();const p=await b.newPage();
for(const s of [16,20,24,32,40,48,64,96,128,256]){await p.setViewportSize({width:s,height:s});
await p.setContent(`<html><body style="margin:0;background:transparent">${svg.replace('width="512" height="512"',`width="${s}" height="${s}"`)}</body></html>`);
await p.screenshot({path:`${out}/icon-${s}.png`,omitBackground:true});}
await b.close();})();
