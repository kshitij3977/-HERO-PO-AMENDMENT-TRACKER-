const fileInput=document.getElementById("fileInput");
const dropZone=document.getElementById("dropZone");
const processBtn=document.getElementById("processBtn");
const downloadBtn=document.getElementById("downloadBtn");
const resetBtn=document.getElementById("resetBtn");
const fileName=document.getElementById("fileName");
const bar=document.getElementById("bar");
const percent=document.getElementById("percent");
const message=document.getElementById("message");
let selectedFile=null,jobId=null,timer=null;

fileInput.addEventListener("change",()=>selectFile(fileInput.files[0]));
["dragenter","dragover"].forEach(e=>dropZone.addEventListener(e,x=>{x.preventDefault();dropZone.classList.add("drag")}));
["dragleave","drop"].forEach(e=>dropZone.addEventListener(e,x=>{x.preventDefault();dropZone.classList.remove("drag")}));
dropZone.addEventListener("drop",e=>selectFile(e.dataTransfer.files[0]));

function selectFile(file){
  if(!file || !file.name.toLowerCase().endsWith(".zip")){
    message.textContent="Please select a ZIP file.";
    return;
  }
  selectedFile=file;
  fileName.textContent=file.name;
  processBtn.disabled=false;
  message.textContent="ZIP selected. Click UPLOAD & PROCESS.";
}

processBtn.addEventListener("click",async()=>{
  if(!selectedFile)return;
  processBtn.disabled=true;
  downloadBtn.disabled=true;
  setProgress(1,"Uploading ZIP...");
  const form=new FormData();
  form.append("file",selectedFile);
  try{
    const res=await fetch("/upload",{method:"POST",body:form});
    const data=await res.json();
    if(!res.ok)throw new Error(data.error||"Upload failed");
    jobId=data.job_id;
    setProgress(3,"Upload complete. Starting processing...");
    await fetch("/process/"+jobId,{method:"POST"});
    timer=setInterval(checkStatus,700);
  }catch(e){
    message.textContent=e.message;
    processBtn.disabled=false;
  }
});

async function checkStatus(){
  const res=await fetch("/status/"+jobId);
  const data=await res.json();
  setProgress(data.progress||0,data.message||"Processing...");
  document.getElementById("total").textContent=data.total_pdfs||0;
  document.getElementById("processed").textContent=data.processed_pdfs||0;
  document.getElementById("records").textContent=data.records||0;
  document.getElementById("failed").textContent=data.failed||0;
  if(data.status==="complete"){
    clearInterval(timer);
    downloadBtn.disabled=false;
    processBtn.disabled=true;
    message.textContent="✅ Excel tracker is ready.";
  }else if(data.status==="error"){
    clearInterval(timer);
    processBtn.disabled=false;
    message.textContent="❌ "+data.message;
  }
}

function setProgress(value,text){
  bar.style.width=value+"%";
  percent.textContent=value+"%";
  message.textContent=text;
}

downloadBtn.addEventListener("click",()=>{if(jobId)window.location="/download/"+jobId});
resetBtn.addEventListener("click",()=>location.reload());
