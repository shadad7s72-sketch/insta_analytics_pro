const express=require('express');
const fetch=require('node-fetch');
const path=require('path');
const bodyParser=require('body-parser');
const ExcelJS=require('exceljs');

const app=express();
app.use(bodyParser.json());
app.use(express.static('public'));

async function fetchAllMedia(token){
  const url=`https://graph.instagram.com/me/media?fields=id,caption,media_type,media_url,timestamp,like_count,comments_count&access_token=${token}`;
  const r=await fetch(url);
  return await r.json();
}

app.post('/api/data', async(req,res)=>{
  try{
    const token=req.body.token;
    const data=await fetchAllMedia(token);
    res.json(data);
  }catch(e){
    res.status(500).json({error:e.toString()});
  }
});

app.post('/api/export/excel', async(req,res)=>{
  const posts=req.body.posts;
  const wb=new ExcelJS.Workbook();
  const sh=wb.addWorksheet('Instagram Data');
  sh.columns=[
    {header:"ID", key:"id"},
    {header:"Caption", key:"caption"},
    {header:"Likes", key:"like"},
    {header:"Comments", key:"comments"},
    {header:"Date", key:"timestamp"}
  ];
  posts.forEach(p=>{
    sh.addRow({
      id:p.id,
      caption:p.caption,
      like:p.like_count,
      comments:p.comments_count,
      timestamp:p.timestamp
    });
  });
  const buf=await wb.xlsx.writeBuffer();
  res.setHeader("Content-Type","application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
  res.setHeader("Content-Disposition","attachment; filename=instagram_data.xlsx");
  res.send(buf);
});

app.get('/',(req,res)=>res.sendFile(path.join(__dirname,'public','index.html')));

const port=process.env.PORT||3000;
app.listen(port,()=>console.log("Running "+port));
