const {spawn}=require('node:child_process')
const p=spawn('codex.exe',['app-server'],{windowsHide:true,stdio:['pipe','pipe','ignore']})
const pending=new Map()
let seq=0
require('node:readline').createInterface({input:p.stdout}).on('line',line=>{
  const r=JSON.parse(line)
  if(pending.has(r.id)) pending.get(r.id)(r)
})
function send(msg){p.stdin.write(JSON.stringify(msg)+'\n')}
function call(method,params){
  return new Promise((resolve,reject)=>{
    const id=++seq
    pending.set(id,r=>{pending.delete(id);r.error?reject(Error(r.error.message)):resolve(r.result)})
    send({id,method,params})
  })
}
const timeout=setTimeout(()=>{console.error('Timed out on request',seq);p.kill();process.exit(1)},60000)
async function test(){
  await call('initialize',{clientInfo:{name:'local_outlook_check',version:'1.0.0'},capabilities:{experimentalApi:true}})
  send({method:'initialized'})
  const {thread}=await call('thread/start',{ephemeral:true,cwd:process.cwd(),approvalPolicy:'never'})
  const threadId=thread.id,server='outlook_local'
  const {data}=await call('mcpServerStatus/list',{threadId,serverName:server})
  const entry=data.find(e=>e.name===server)
  if(!entry || Object.keys(entry.tools).length!==6) throw Error(entry?.toolsError||'Discovery failed')
  console.log('Discovered',Object.keys(entry.tools).join(', '))
  async function read(tool,args={}){
    const r=await call('mcpServer/tool/call',{threadId,server,tool,arguments:args})
    if(r.isError || !r.content) throw Error(tool+' failed '+Object.keys(r))
    return JSON.parse(r.content[0].text)
  }
  const status=await read('outlook_status')
  const mail=await read('list_mail',{limit:1})
  const events=await read('list_events',{start:new Date(Date.now()-7*86400000).toISOString(),end:new Date(Date.now()+7*86400000).toISOString(),limit:1})
  if(!mail.messages.length || !events.events.length) throw Error('Missing sample data')
  await read('get_mail',{id:mail.messages[0].id,max_chars:20})
  await read('get_event',{id:events.events[0].id,max_chars:20})
  await read('list_folders')
  console.log('PASS all six tools via Codex, worker',status.pid)
}
test().catch(e=>{console.error(e.message);process.exitCode=1}).finally(()=>{clearTimeout(timeout);p.stdin.end();setTimeout(()=>p.kill(),3000).unref()})
