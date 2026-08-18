const fs=require('fs');
const html=fs.readFileSync('C:/Users/liule/WorkBuddy/2026-08-10-12-51-52/risk-map/fashenglv.html','utf8');
// 1) JS 语法
const re=/<script>([\s\S]*?)<\/script>/g; let m,i=0,ok=true;
while((m=re.exec(html))){i++;try{new Function(m[1]);}catch(e){ok=false;console.log('inline#'+i+' 语法错:',e.message);}}
console.log('JS 语法:', ok?'OK (ok)':'有错');
// 2) canvas id 定义 vs getElementById 引用
const defined=[...html.matchAll(/<canvas id="([\w]+)">/g)].map(x=>x[1]);
const used=[...html.matchAll(/getElementById\('([\w]+)'\)/g)].map(x=>x[1]);
const charts=[...html.matchAll(/new Chart\(document\.getElementById\('([\w]+)'\)/g)].map(x=>x[1]);
console.log('canvas 定义:', defined.join(', '));
console.log('被引用(含图表):', [...new Set(used)].join(', '));
const missDef=charts.filter(c=>!defined.includes(c));
const missUse=defined.filter(d=>!used.includes(d));
console.log('图表canvas缺定义:', missDef.length?missDef.join(','):'无 (ok)');
console.log('定义未用到的canvas:', missUse.length?missUse.join(','):'无（注意shareImg等在JS中引用）');
// 3) 板块编号连续性
const nums=[...html.matchAll(/<span class="num">([壹贰叁肆伍陆柒捌玖拾]+?)<\/span>/g)].map(x=>x[1]);
console.log('板块编号出现顺序:', nums.join(' '));
