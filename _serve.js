const http=require('http'),fs=require('fs'),path=require('path');
const dir=__dirname;
http.createServer((req,res)=>{
  let p=req.url.split('?')[0];
  if(p==='/'||p==='/index.html'){
    let html=fs.readFileSync(path.join(dir,'monstruo_preview.html'),'utf8');
    html=html.replace('https://cdnjs.cloudflare.com/ajax/libs/three.js/r128/three.min.js','/three.min.js');
    res.writeHead(200,{'Content-Type':'text/html; charset=utf-8'});res.end(html);return;
  }
  if(p==='/three.min.js'){ res.writeHead(200,{'Content-Type':'text/javascript'}); res.end(fs.readFileSync(path.join(dir,'three.min.js'))); return; }
  res.writeHead(404);res.end('not found');
}).listen(8777,'127.0.0.1',()=>console.log('serving on http://127.0.0.1:8777'));
