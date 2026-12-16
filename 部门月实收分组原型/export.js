// 三级组仅用于演示导出，实际应根据企微组织节点关联。
function exportSelection(zones,title){
 const teams=zones.flatMap((z,i)=>{let prefix=z.name.replace(/战区$/,'');return ['一组','雏鹰组'].map((suffix,j)=>{let bills=z.bills.filter((_,k)=>k%2===j);let f=j===0?0.6:0.4;let v=z.values.map(x=>Math.round(x*f*100)/100);let first=bills.filter(b=>b.kind==='首期').reduce((v,b)=>v+b.amount,0),later=bills.filter(b=>b.kind==='非首期').reduce((v,b)=>v+b.amount,0),refund=bills.filter(b=>b.kind==='退款').reduce((v,b)=>v+b.refund,0);v[2]=first;v[3]=later;v[4]=refund;v[5]=first+later-refund;v[7]=netSettlement(bills);return {name:z.name+'/'+suffix,group:z.group+'/'+z.name,area:z.group,bills,values:v}})});
 exportBook(teams,true,title);
}
const month='2026-12', kinds=Object.keys(fields);
function entries(rs,k,multi){
 const oneZone=new Set(rs.map(r=>r.group)).size===1;
 const header=[...(multi?[oneZone?'部门':'战区/部门']:[]),...fields[k],'结算额'];
 const data=rs.flatMap(r=>r.bills.filter(b=>b.kind===k).map(b=>{
  const record={'战区/部门':r.name,订单编号:'ORD-'+b.id,账单编号:b.id,订单客户来源:'线下推广',账单类型:k,账单标题:k+'账单',账单金额:b.amount||b.refund,退款金额:0,累计退款金额:b.refund,本期退款金额:b.refund,本期退款时间:month+'-12',实际结算服务费比例:b.rate,原始结算服务费比例:b.rate,账单状态:'已支付',平台类型名称:'雕马快租',结算额:b.settlement/100,下单时间:month+'-01',订单类型名称:'租赁',商品名称:'演示商品',店铺名称:'演示店铺',支付租金:b.amount,退款租金:b.refund,'202607前订单':'否'};
  return header.map(h=>h==='部门'?r.name.split('/').pop():record[h]??null)
 }));
 return [header,...data]
}
function exportBook(rs,multi,exportName){
 const wb=XLSX.utils.book_new(), name=exportName||(multi?rs[0].group:rs[0].name);
 function append(k,data,summary=false){
  const ws=XLSX.utils.aoa_to_sheet(data);
  ws['!cols']=data[0].map(h=>({wch:h.startsWith('账单支付时间')?30:h==='战区/部门'?26:Math.max(17,h.length*2+6)}));
  ws['!rows']=data.map((_,i)=>({hpt:i?21:27}));
  if(!summary)ws['!autofilter']={ref:ws['!ref']};
  data.slice(1).forEach((line,i)=>line.forEach((v,j)=>{
   if(typeof v==='number')ws[XLSX.utils.encode_cell({r:i+1,c:j})].z=data[0][j].includes('比例')?'0.00%':'#,##0.00';
  }));
  XLSX.utils.book_append_sheet(wb,ws,k);return ws
 }
 const oneZone=new Set(rs.map(r=>r.group)).size===1, oneArea=new Set(rs.map(r=>r.area)).size===1;
 const head=[...(multi?[oneZone?'部门':'战区/部门']:[]),...(!oneArea?['城市 / 分组']:[]),'账单支付时间','实收回款','结算佣金','补贴','其他','合计应结算'];
 const totals=sum(rs);
 const summary=append('汇总明细',[head,...rs.map(r=>[...(multi?[oneZone?r.name.split('/').pop():r.name]:[]),...(!oneArea?[r.group]:[]),`${appliedDateStart} 至 ${appliedDateEnd}`,r.values[5],netSettlement(r.bills),0,0,r.values[7]]),...(multi?[[...(multi?['合计']:[]),...(!oneArea?['']:[]),'',totals[5],(cents(totals[7])-cents(totals[6]))/100,0,0,totals[7]]]:[])],true);
 const col=XLSX.utils.encode_col;
 const tables=kinds.map(k=>{const data=entries(rs,k,multi),ws=append(k,data),header=data[0],amount=col(header.indexOf(k==='退款'?'本期退款金额':'账单金额')),rate=col(header.indexOf('实际结算服务费比例')),settlement=col(header.indexOf('结算额'));data.slice(1).forEach((_,i)=>{const line=i+2;ws[settlement+line].f=`ROUND(${amount}${line}*${rate}${line}*0.75,2)`});return data});
 rs.forEach((r,i)=>{
  const line=i+2,offset=(multi?1:0)+(!oneArea?1:0);
  function net(field){
   return 'ROUND('+tables.map(([headers,...data],j)=>{
    const c=col(headers.indexOf(field==='结算额'?field:j===2?'本期退款金额':'账单金额'));
    const range="'"+kinds[j]+"'!";
    const last=data.length+1;
    return (j===0?'':j===1?'+':'-')+(multi?`SUMIF(${range}A2:A${last},"${oneZone?r.name.split('/').pop():r.name}",${range}${c}2:${c}${last})`:`SUM(${range}${c}2:${c}${last})`)
   }).join('')+',2)'
  }
  summary[col(offset+1)+line].f=net('账单金额');
  summary[col(offset+2)+line].f=net('结算额');
  summary[col(offset+5)+line].f=`ROUND(${col(offset+2)}${line}+${col(offset+3)}${line}+${col(offset+4)}${line},2)`
 });
 if(multi)for(const c of head.slice(-5).map((_,i)=>col(head.length-5+i)))summary[c+(rs.length+2)].f=`ROUND(SUM(${c}2:${c}${rs.length+1}),2)`;
 XLSX.writeFile(wb,name+'_城市合伙人结算明细_'+appliedDateStart+'至'+appliedDateEnd+'.xlsx',{compression:true})
}
function viewBills(row){
 document.querySelector('#report').classList.add('hidden');
 document.querySelector('#billView').classList.remove('hidden');
 document.querySelector('#billTitle').textContent=row.name+' · 部门业绩明细';
 document.querySelector('#backList').onclick=()=>tabView(false);
 document.querySelector('#billExport').onclick=()=>exportSelection([row],row.name);
 function show(k){
  const tabs=document.querySelector('#billTabs');
  tabs.innerHTML=kinds.map(t=>`<button class="${k===t?'on':''}">${t}</button>`).join('');
  tabs.querySelectorAll('button').forEach(b=>b.onclick=()=>show(b.textContent));
  const [header,...data]=entries([row],k,false);
  const keys=['订单编号','店铺名称','商品名称','账单编号','账单金额',k==='退款'?'本期退款金额':'退款金额','实际结算服务费比例','账单状态'];
  document.querySelector('#billTable').innerHTML='<thead><tr>'+keys.map(h=>'<th>'+h+'</th>').join('')+'</tr></thead><tbody>'+data.map(d=>'<tr>'+keys.map(h=>{const v=d[header.indexOf(h)];return '<td>'+(h.includes('比例')?fmt(v*100)+'%':typeof v==='number'?fmt(v):v)+'</td>'}).join('')+'</tr>').join('')+'</tbody>'
 }
 show(kinds[0])
}
