<script setup lang="ts">
import {onMounted,ref} from 'vue'
import {actor,state,saved,online,pending,fmt} from './session'
const dialog=ref<HTMLDialogElement>()
const info=ref<{name:string;warnings:string[];team:string}>()
const message=ref(''),busy=ref(false)
async function run(action:string) {
  if(busy.value)return
  busy.value=true
  message.value=''
  try{
    const account=await fetch('/api/account/me',{cache:'no-store'})
    if(!account.ok)throw Error('请重新登录')
    const {csrf}=await account.json()
    const id=location.pathname.split('/').pop()
    const response=await fetch('/api/office/drive/'+id,{method:'POST',headers:{'Content-Type':'application/json','X-CSRF-Token':csrf},body:JSON.stringify({action,seq:state.value.seq})})
    const result=await response.json()
    if(!response.ok)throw Error(result.detail||'操作失败')
    if(action==='info') info.value=result
    if(action==='copy') message.value='已保存到原目录 · '+result.name
    if(action==='discard')location.replace(info.value?.team?'/t/'+info.value.team:'/')
  } catch(e){message.value=e instanceof Error?e.message:'请求失败'}
  finally{busy.value=false}
}
function discard(){if(confirm('丢弃此编辑副本和它的历史？云盘原文件不受影响。'))void run('discard')}
onMounted(()=>{void run('info')})
</script>
<template>
<button class="cloud-draft" title="云盘文件与编辑副本" @click="dialog?.showModal()">{{actor.role==='view'?'只读预览':pending||!online?saved:'云盘副本'}}</button>
<dialog ref="dialog" @keydown.stop @click.stop>
<h3>云盘 · {{ info?.name }}</h3>
<p>原文件保持不变。此编辑副本仅本人可见，重新打开同一版本可继续编辑。连续 30 天未打开后可能清理。</p>
<p v-if="fmt==='docx'">复杂排版、批注和修订可能简化。</p>
<p v-for="warning in info?.warnings" :key="warning">{{ warning }}</p>
<p role="status">{{message||saved}}</p>
<div><button v-if="actor.role!=='view'" class="primary" :disabled="busy||!!pending||!online" @click="run('copy')">另存到原目录</button>
<button :disabled="busy||!!pending" @click="discard">丢弃副本</button>
<button @click="dialog?.close()">关闭</button></div>
</dialog>
</template>
<style scoped>
.cloud-draft{background:#e4efff;color:#174d94;white-space:nowrap;padding:5px 8px;border-radius:5px;flex-shrink:0}
dialog{padding:22px;width:min(420px,92vw);border:none;border-radius:12px;color:#232323;text-align:left;white-space:normal;line-height:1.6;font-size:14px;overflow-wrap:anywhere}
dialog::backdrop{background:#101b3244}
h3{margin:0}
div{display:flex;gap:6px;flex-wrap:wrap}
dialog button{padding:7px 12px;border:1px solid #aaa;border-radius:5px;background:white}
dialog .primary{background:#165bbb;color:white}
</style>
