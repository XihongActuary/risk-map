const fs=require('fs');
const path='.';
const files=fs.readdirSync(path).filter(f=>f.endsWith('.html')&&f!=='jingwei.html');
const NEW_LINK='      <a href="jingwei.html">敬畏风险</a>\n';
let inserted=0, skipped=0, failed=[];
for(const f of files){
  let c=fs.readFileSync(f,'utf8');
  if(c.includes('href="jingwei.html"')){skipped++;continue;}
  // 在 风险馆 锚点行之后插入（兼容带 class="active" 的变体）
  const re=/(<a href="wanqu\.html"[^>]*>风险馆<\/a>[^\n]*\n)/;
  if(!re.test(c)){failed.push(f);continue;}
  c=c.replace(re, m=>m+NEW_LINK);
  fs.writeFileSync(f,c);
  inserted++;
}
console.log('插入:',inserted,' 跳过(已含):',skipped,' 失败:',failed.length?failed.join(','):'无');
process.exit(failed.length?1:0);
