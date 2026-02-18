let chart;

document.getElementById("fileInput").addEventListener("change", handleFile);

function handleFile(e){

const file=e.target.files[0];
const reader=new FileReader();

reader.onload=function(evt){

const data=new Uint8Array(evt.target.result);
const workbook=XLSX.read(data,{type:"array"});
const sheet=workbook.Sheets[workbook.SheetNames[0]];
const json=XLSX.utils.sheet_to_json(sheet,{header:1});

createReport(json);
};

reader.readAsArrayBuffer(file);
}

function createReport(data){

document.getElementById("dashboard").classList.remove("hidden");

const labels=data.slice(1).map(r=>r[0]);
const values=data.slice(1).map(r=>r[1]);

const ctx=document.getElementById("chartCanvas");

if(chart) chart.destroy();

let chartType="bar";

if(labels.length<=5) chartType="pie";
if(labels.length>8) chartType="line";

chart=new Chart(ctx,{
type:chartType,
data:{
labels:labels,
datasets:[{
label:"Data",
data:values
}]
}
});

generateInsights(labels,values);
}

function generateInsights(labels,values){

const list=document.getElementById("insightList");
list.innerHTML="";

let max=Math.max(...values);
let min=Math.min(...values);
let total=values.reduce((a,b)=>a+b,0);

addInsight("Highest value: "+max);
addInsight("Lowest value: "+min);
addInsight("Total sum: "+total);
addInsight("Average: "+(total/values.length).toFixed(2));

let maxLabel=labels[values.indexOf(max)];
addInsight("Top category: "+maxLabel);
}

function addInsight(text){
const li=document.createElement("li");
li.textContent=text;
document.getElementById("insightList").appendChild(li);
}

function downloadChart(){
const link=document.createElement("a");
link.download="chart.png";
link.href=document.getElementById("chartCanvas").toDataURL();
link.click();
}
