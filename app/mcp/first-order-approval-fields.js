// Candidate approval presentation validator only; not wired to a route or executor.
// A valid shape is not proof of approval or current authority. Recheck current order,
// staff grants and mention resolution within the final atomic transaction.
function exactKeys(obj,keys){return !!obj&&typeof obj==="object"&&!Array.isArray(obj)&&Object.keys(obj).sort().join("|")===keys.slice().sort().join("|");}
function visible(v,max){return typeof v==="string"&&v.length<=max&&!/[\u0000-\u0008\u000b\u000c\u000e-\u001f\u007f\u202a-\u202e\u2066-\u2069]/u.test(v);}
export function firstOrderApprovalFields(change){
  if(change?.kind!=="first_order_staff_message"||change.status!=="pending")return null;
  const p=change.payload,e=p?.expected;
  const keys=["id","supplier","productId","productTitle","field","note"];
  if(!exactKeys(p,["expected","message","recipients","postedText"])||
     !exactKeys(e,keys)||!exactKeys(change.before,keys)||keys.some(k=>e[k]!==change.before[k])||
     !Number.isSafeInteger(e.id)||e.id<=0||
     !["supplier","productId","productTitle"].every(k=>visible(e[k],1000)&&e[k].trim())||
     !["notes","factory_notes"].includes(e.field)||!(e.note===null||e.note==="")||
     !visible(p.message,1500)||!p.message.trim()||p.message!==p.message.trim()||
     !Array.isArray(p.recipients)||p.recipients.length<1||p.recipients.length>20||
     !p.recipients.every(x=>exactKeys(x,["id","name"])&&visible(x.id,200)&&x.id.trim()&&x.id!=="mcp-chatgpt"&&visible(x.name,200)&&x.name.trim())||
     new Set(p.recipients.map(x=>x.id)).size!==p.recipients.length)return null;
  const body=p.recipients.map(x=>"@"+x.name.replace(/\s+/g,"")).join(" ")+" "+p.message+" — sent by ChatGPT for Koku";
  if(!visible(p.postedText,6000)||p.postedText!==body)return null;
  return p;
}
