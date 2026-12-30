<script setup lang="ts">
import { ref, computed } from 'vue'
import { X, Check, CornerUpLeft, History, MessageSquare, FilePenLine } from '@lucide/vue'
import {
  send,
  older,
  more,
  actor,
  state,
  panel,
  events,
  target,
  get,
  readonly,
  pending,
  focus,
  type Entry,
} from './session'
const emit = defineEmits<{ jump: [key: string] }>()
function jump(key: string) {
  focus(key.split('@')[0])
  emit('jump', target.value)
}
const input = ref(''),
  filter = ref(''),
  onlyHere = ref(false)
const reply = ref(0)
const labels: Record<string, string> = {
  set: '修改',
  comment: '批注',
  reply: '回复',
  resolve: '解决讨论',
  reopen: '重新打开',
  suggest: '提议',
  accept: '采纳',
  reject: '拒绝',
  version: '命名版本',
  restore: '恢复',
  submit: '申请审阅',
  approve: '批准',
  return: '退回',
  undo: '撤销',
  redo: '重做',
}
const locationName = (s: string) =>
  s
    ?.replace('body', '正文')
    .replace('subtitle:', '副标题 ')
    .replace('title:', '标题 ')
    .replace('notes:', '备注 ')
    .replace('name', '文件名')
    .replace('slides', '幻灯片')
    .replace('@bold', ' · 加粗')
    .replace('@font', ' · 字体')
    .replace('@size', ' · 字号')
    .replace('@align', ' · 对齐') || ''
const list = computed(() => {
  const s = state.value
  const items =
    panel.value === '讨论'
      ? Object.values(s.threads || {}).reverse()
      : panel.value === '修订'
        ? Object.values(s.suggestions || {}).reverse()
        : events.value
  return items.filter(
    (e) =>
      (!onlyHere.value || e.target?.split('@')[0] === target.value) &&
      [e.name, e.target, e.text, e.before, e.after].some((x) => x?.includes(filter.value)),
  )
})
function comment() {
  if (!input.value.trim()) return
  const el = document.querySelector<HTMLTextAreaElement>('.paper textarea')
  const range =
    el && !reply.value && el.selectionStart !== el.selectionEnd
      ? {
          start: [...el.value.slice(0, el.selectionStart)].length,
          end: [...el.value.slice(0, el.selectionEnd)].length,
        }
      : {}
  send(reply.value ? 'reply' : 'comment', {
    ...range,
    target: target.value,
    base: state.value.rev[target.value] || 0,
    ref: reply.value,
    value: input.value,
  })
  input.value = ''
  reply.value = 0
}
function highlight(e: Entry) {
  const el = document.querySelector<HTMLTextAreaElement>('.paper textarea')
  if (!el || !e.anchor || e.anchor.lost) return
  const index = (n: number) => [...el.value].slice(0, n).join('').length
  el.focus()
  el.setSelectionRange(index(e.anchor.start), index(e.anchor.end))
}
function version() {
  const value = prompt('输入版本名称')
  if (value) send('version', { value, base: state.value.content })
}
function restore(e: Entry) {
  const base = state.value.seq
  const value = prompt('恢复至「' + e.text + '」？将保留历史，当前讨论与建议会归档。请填写原因')
  if (value) send('restore', { value, base, ref: e.seq })
}
const review = computed(() => state.value.review)
function audit() {
  const url = URL.createObjectURL(
    new Blob([JSON.stringify(events.value, null, 2)], { type: 'application/json' }),
  )
  const a = document.createElement('a')
  a.download = get('name') + '-近期记录.json'
  a.href = url
  a.click()
  URL.revokeObjectURL(url)
}
</script>
<template>
  <aside class="review">
    <header>
      <button
        v-for="(icon, k) in { 讨论: MessageSquare, 修订: FilePenLine, 历史: History }"
        :class="{ active: panel === k }"
        @click="panel = k"
      >
        <component :is="icon" />{{ k }}</button
      ><button title="关闭" @click="panel = ''"><X /></button>
    </header>
    <div class="tools">
      <input v-model="filter" placeholder="按成员、内容或位置筛选" /><label
        ><input type="checkbox" v-model="onlyHere" />当前位置</label
      >
    </div>
    <div v-if="panel === '讨论' && !readonly" class="compose">
      <textarea
        v-model="input"
        :placeholder="reply ? '回复 #' + reply : '添加批注 · ' + locationName(target)"
        @keydown.ctrl.enter="comment"
      ></textarea>
      <button v-if="reply" @click="reply = 0">取消回复</button
      ><button class="primary" @click="comment" :disabled="!!pending || !input.trim()">发送</button>
    </div>
    <div v-if="panel === '历史'" class="tools">
      <button :disabled="!!pending || readonly" @click="version">保存命名版本</button
      ><button v-if="actor.role === 'owner'" @click="audit">下载近期记录</button>
    </div>
    <div v-if="panel === '修订'" class="tools">
      <span
        >r{{ state.content }} ·
        {{
          review?.status === 'approve'
            ? '已通过 · ' + review.by
            : review?.status === 'submit'
              ? '待审 · ' + review.name
              : review?.status === 'return'
                ? '已退回'
                : '草稿'
        }}</span
      >
      <template v-if="!readonly">
        <template v-if="review?.status === 'submit' && review.author !== actor.id"
          ><button
            v-for="k in ['approve', 'return']"
            @click="send(k, { base: state.content, ref: review.seq })"
          >
            {{ labels[k] }}
          </button></template
        >
        <button
          v-else-if="!review || review.status === 'return'"
          @click="send('submit', { base: state.content })"
          :disabled="!state.content || !!pending"
        >
          申请审阅
        </button>
      </template>
    </div>
    <section>
      <p v-if="!list.length">暂无{{ panel }}记录</p>
      <article v-for="e in list" :key="e.seq">
        <strong>{{ e.name }}</strong> {{ labels[e.kind] }}
        <small>#{{ e.seq }} · {{ new Date(e.stamp * 1000).toLocaleString('zh-CN') }}</small>
        <button v-if="e.target" class="loc" @click="jump(e.target)">
          {{ locationName(e.target) }}
        </button>
        <div v-if="e.authorName">提议人 · {{ e.authorName }}</div>
        <button v-if="e.anchor" :disabled="e.anchor.lost || panel !== '讨论'" @click="highlight(e)">
          {{ e.anchor.lost ? '原文已变化' : '引用' }} · {{ e.anchor.quote }}
        </button>
        <template v-if="e.change"
          ><del v-if="e.change.removed">{{ e.change.removed }}</del
          ><ins v-if="e.change.inserted">{{ e.change.inserted }}</ins></template
        >
        <template v-else-if="e.before !== undefined"
          ><del>{{ e.before || '（空）' }}</del
          ><ins>{{ e.after || '（空）' }}</ins></template
        >
        <div v-if="e.text">{{ e.text }}</div>
        <small v-if="e.ref">关联 #{{ e.ref }}</small>
        <div v-for="r in e.replies" class="reply">
          <b>{{ r.name }}</b> {{ r.text }}
        </div>
        <footer v-if="!readonly">
          <template v-if="panel === '讨论'"
            ><button v-if="!e.resolved" @click="reply = e.seq"><CornerUpLeft />回复</button
            ><button @click="send(e.resolved ? 'reopen' : 'resolve', { ref: e.seq })">
              {{ e.resolved ? '重新打开' : '解决' }}
            </button></template
          >
          <template v-if="panel === '修订'"
            ><template v-if="e.status === 'pending'"
              ><button v-if="actor.id !== e.actor" @click="send('accept', { ref: e.seq })">
                <Check />采纳</button
              ><button @click="send('reject', { ref: e.seq })">
                {{ actor.id === e.actor ? '撤回' : '拒绝' }}
              </button></template
            ><small v-else>{{ e.by }} · {{ labels[e.status!] }}</small></template
          >
          <button v-if="e.kind === 'version' && actor.role === 'owner'" @click="restore(e)">恢复此版</button>
        </footer>
      </article>
      <button v-if="more && panel === '历史'" @click="older">加载更早记录</button>
    </section>
  </aside>
</template>
