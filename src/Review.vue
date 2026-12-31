<script setup lang="ts">
import { word } from './word'
import { ref, computed, nextTick, watch } from 'vue'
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
const status = ref('')
const current = ref(0)
const reviewList = ref<HTMLElement>()
const confirmBatch = ref<{ kind: string; ids: number[]; label?: string } | null>(null)
watch(panel, () => {
  status.value = ''
  if (panel.value === '修订' && word.activeRevision) current.value = word.activeRevision
  else if (panel.value === '讨论' && word.activeComment) current.value = word.activeComment
  else current.value = 0
  confirmBatch.value = null
})
watch(
  () => word.activeRevision,
  (seq) => {
    if (panel.value === '修订' && seq) {
      current.value = seq
      nextTick(() => reviewList.value?.querySelector('.review-current')?.scrollIntoView({ block: 'nearest' }))
    }
  },
)
watch(
  () => word.activeComment,
  (seq) => {
    if (panel.value === '讨论' && seq) {
      current.value = seq
      nextTick(() => reviewList.value?.querySelector('.review-current')?.scrollIntoView({ block: 'nearest' }))
    }
  },
)
const labels: Record<string, string> = {
  export: '导出',
  set: '修改',
  batch: '批量修改',
  comment: '批注',
  reply: '回复',
  resolve: '解决讨论',
  reopen: '重新打开',
  delete_comment: '删除批注',
  track_lock: '跟踪修订锁定',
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
    .replace('extra:', '右栏 ')
    .replace('layout:', '版式 ')
    .replace('transition:', '切换 ')
    .replace('anim:', '动画 ')
    .replace('shapes:', '图形 ')
    .replace('notes:', '备注 ')
    .replace('theme', '主题')
    .replace('name', '文件名')
    .replace('slides', '幻灯片')
    .replace('@bold', ' · 加粗')
    .replace('@font', ' · 字体')
    .replace('@size', ' · 字号')
    .replace('@align', ' · 对齐')
    .replace('@valign', ' · 垂直对齐')
    .replace('@wrap', ' · 换行')
    .replace('@numfmt', ' · 数字格式')
    .replace('@span', ' · 合并')
    .replace('@border', ' · 边框') || ''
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
      (panel.value !== '修订' ||
        (!word.hiddenReviewers.includes(e.name) &&
          (() => {
            const hasTxt = Boolean(
              e.change ? e.change.removed || e.change.inserted : e.before !== e.after,
            )
            const isFmt = !hasTxt && Boolean(e.formatting)
            return isFmt ? word.showFmt : word.showInsDel
          })())) &&
      (!status.value ||
        (panel.value === '讨论' ? (e.resolved ? 'resolved' : 'open') : e.status) === status.value) &&
      (!onlyHere.value ||
        e.target?.split('@')[0] === target.value ||
        e.changes?.some((c) => c.target.split('@')[0] === target.value)) &&
      [
        e.name,
        e.target,
        e.text,
        e.before,
        e.after,
        e.formatting,
        e.source,
        e.artifact,
        ...(e.changes || []).flatMap((c) => [c.target, c.before, c.after]),
      ].some((x) => x?.includes(filter.value)),
  )
})
const actionable = computed(() =>
  list.value.filter((e) => e.status === 'pending' && e.actor !== actor.value.id),
)
const ambiguous = computed(
  () => new Set(actionable.value.map((e) => e.target)).size !== actionable.value.length,
)
const resolvedVisible = computed(() =>
  panel.value === '讨论' ? list.value.filter((e) => e.resolved) : [],
)
function navigate(dir: number) {
  const items = list.value.filter((e) => panel.value === '讨论' || e.status === 'pending')
  if (!items.length) return
  const index = items.findIndex((e) => e.seq === current.value)
  const item =
    items[index < 0 ? (dir > 0 ? 0 : items.length - 1) : (index + dir + items.length) % items.length]
  current.value = item.seq
  if (panel.value === '修订') {
    word.activeRevision = item.seq
    word.run('revFocus', String(item.seq))
  } else if (panel.value === '讨论') highlight(item)
  nextTick(() => reviewList.value?.querySelector('.review-current')?.scrollIntoView({ block: 'nearest' }))
}
function batch(kind: string) {
  if (kind === 'deleteResolved') {
    confirmBatch.value = {
      kind,
      ids: resolvedVisible.value.map((e) => e.seq),
      label: `当前筛选结果中已解决的 ${resolvedVisible.value.length} 条批注`,
    }
    return
  }
  if (kind === 'deleteShown') {
    const scope = status.value === 'open' ? '未解决' : status.value === 'resolved' ? '已解决' : '全部显示'
    confirmBatch.value = {
      kind,
      ids: list.value.map((e) => e.seq),
      label: `当前筛选范围（${scope}）中的 ${list.value.length} 条批注`,
    }
    return
  }
  confirmBatch.value = { kind, ids: actionable.value.map((e) => e.seq) }
}
function applyBatch() {
  const action = confirmBatch.value
  confirmBatch.value = null
  if (!action || readonly.value || pending.value) return
  if (action.kind === 'deleteResolved') {
    if (action.ids.join() !== resolvedVisible.value.map((e) => e.seq).join()) return
    for (const ref of action.ids) send('delete_comment', { ref })
    if (action.ids.includes(word.activeComment)) word.activeComment = 0
    return
  }
  if (action.kind === 'deleteShown') {
    if (action.ids.join() !== list.value.map((e) => e.seq).join()) return
    for (const ref of action.ids) send('delete_comment', { ref })
    if (action.ids.includes(word.activeComment)) word.activeComment = 0
    return
  }
  if (action.kind === 'accept' && ambiguous.value) return
  if (action.ids.join() !== actionable.value.map((e) => e.seq).join()) return
  for (const ref of action.ids) send(action.kind, { ref })
}
function deleteOne(e: Entry) {
  if (readonly.value || pending.value) return
  send('delete_comment', { ref: e.seq })
  if (word.activeComment === e.seq) word.activeComment = 0
  if (current.value === e.seq) current.value = 0
}
function decide(e: Entry, kind: string) {
  current.value = e.seq
  send(kind, { ref: e.seq })
}
watch(
  () => list.value.map((e) => [e.seq, e.status]),
  () => {
    if (
      panel.value === '修订' &&
      current.value &&
      !list.value.some((e) => e.seq === current.value && e.status === 'pending')
    )
      navigate(1)
  },
)
function comment() {
  if (!input.value.trim()) return
  const range =
    !reply.value && target.value === 'body' && word.selection.end > word.selection.start ? word.selection : {}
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
  current.value = e.seq
  word.activeComment = e.seq
  if (!e.anchor || e.anchor.lost) return
  const index = (n: number) => [...get('body')].slice(0, n).join('').length
  word.select(index(e.anchor.start), index(e.anchor.end))
}
const versionDialog = ref<string | null>(null)
const restoreDialog = ref<{ entry: Entry; base: number; reason: string } | null>(null)
function version() {
  versionDialog.value = ''
}
function submitVersion() {
  const v = versionDialog.value?.trim()
  if (v) send('version', { value: v, base: state.value.content })
  versionDialog.value = null
}
function restore(e: Entry) {
  restoreDialog.value = { entry: e, base: state.value.seq, reason: '' }
}
function submitRestore() {
  const d = restoreDialog.value
  if (d && d.reason.trim()) send('restore', { value: d.reason.trim(), base: d.base, ref: d.entry.seq })
  restoreDialog.value = null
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
    <div v-if="panel === '修订' || panel === '讨论'" class="review-nav">
      <select v-model="status" aria-label="筛选状态">
        <option value="">全部状态</option>
        <template v-if="panel === '讨论'"
          ><option value="open">未解决</option>
          <option value="resolved">已解决</option></template
        >
        <template v-else
          ><option value="pending">待处理</option>
          <option value="accept">已采纳</option>
          <option value="reject">已拒绝或撤回</option></template
        >
      </select>
      <button @click="navigate(-1)">上一条</button><button @click="navigate(1)">下一条</button>
      <template v-if="panel === '讨论' && !readonly && list.length">
        <button v-if="resolvedVisible.length" :disabled="!!pending" @click="batch('deleteResolved')">
          删除已解决 ({{ resolvedVisible.length }})
        </button>
        <button :disabled="!!pending" @click="batch('deleteShown')">
          删除显示项 ({{ list.length }})
        </button>
        <div v-if="confirmBatch && confirmBatch.kind.startsWith('delete')" role="alert">
          确认删除{{ confirmBatch.label }}？删除记录将保留在审阅历史中。
          <button @click="confirmBatch = null">取消</button><button @click="applyBatch">确认删除</button>
        </div>
      </template>
      <template v-if="panel === '修订' && !readonly && actionable.length">
        <button :disabled="!!pending || ambiguous" @click="batch('accept')">
          接受全部 ({{ actionable.length }})
        </button>
        <button :disabled="!!pending" @click="batch('reject')">拒绝全部 ({{ actionable.length }})</button>
        <small v-if="ambiguous">同一位置有多份建议，请逐条核对后采纳。</small>
        <div v-if="confirmBatch" role="alert">
          {{ confirmBatch.kind === 'accept' ? '接受' : '拒绝' }}筛选结果中其他人的
          {{ confirmBatch.ids.length }} 条建议？逐条提交，冲突项将保留。
          <button @click="confirmBatch = null">取消</button><button @click="applyBatch">确认处理</button>
        </div>
      </template>
    </div>
    <section ref="reviewList">
      <p v-if="!list.length">暂无{{ panel }}记录</p>
      <article
        v-for="e in list"
        :key="e.seq"
        :class="{ 'review-current': current === e.seq }"
        @click="
          panel === '修订' && e.status === 'pending'
            ? ((current = e.seq), (word.activeRevision = e.seq), word.run('revFocus', String(e.seq)))
            : panel === '讨论' && highlight(e)
        "
      >
        <strong>{{ e.name }}</strong> {{ labels[e.kind] }}
        <small>#{{ e.seq }} · {{ new Date(e.stamp * 1000).toLocaleString('zh-CN') }}</small>
        <button v-if="e.target" class="loc" @click="jump(e.target)">
          {{ locationName(e.target) }}
        </button>
        <div v-if="e.source">{{ e.originalHash ? '导入' : '未验证的旧来源' }} · {{ e.source }}</div>
        <div v-if="e.formatting" class="change-note">{{ e.formatting }}</div>
        <details v-if="e.artifact">
          <summary>文件摘要</summary>
          {{ e.artifact }}
        </details>
        <div v-if="e.authorName">提议人 · {{ e.authorName }}</div>
        <button v-if="e.anchor" :disabled="e.anchor.lost || panel !== '讨论'" @click="highlight(e)">
          {{ e.anchor.lost ? '原文已变化' : '引用' }} · {{ e.anchor.quote }}
        </button>
        <button
          v-if="panel === '修订' && word.markup === 'simple' && current !== e.seq"
          @click="current = e.seq"
        >
          查看更改
        </button>
        <details v-else-if="e.changes?.length">
          <summary>查看 {{ e.changes.length }} 项变化</summary>
          <div v-for="(item, i) in e.changes" :key="i">
            <button class="loc" @click="jump(item.target)">{{ locationName(item.target) }}</button>
            <del>{{ item.before || '（空）' }}</del>
            <ins>{{ item.after || '（空）' }}</ins>
          </div>
        </details>
        <template v-else-if="e.change"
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
            ><button v-if="!e.resolved" @click.stop="reply = e.seq"><CornerUpLeft />回复</button
            ><button @click.stop="send(e.resolved ? 'reopen' : 'resolve', { ref: e.seq })">
              {{ e.resolved ? '重新打开' : '解决' }}
            </button
            ><button :disabled="!!pending" @click.stop="deleteOne(e)">删除</button></template
          >
          <template v-if="panel === '修订'"
            ><template v-if="e.status === 'pending'"
              ><button v-if="actor.id !== e.actor" :disabled="!!pending" @click="decide(e, 'accept')">
                <Check />采纳</button
              ><button :disabled="!!pending" @click="decide(e, 'reject')">
                {{ actor.id === e.actor ? '撤回' : '拒绝' }}
              </button></template
            ><small v-else>{{ e.by }} · {{ labels[e.status!] }}</small></template
          >
          <button v-if="e.kind === 'version' && actor.role === 'owner'" @click="restore(e)">恢复此版</button>
        </footer>
      </article>
      <button v-if="more && panel === '历史'" @click="older">加载更早记录</button>
    </section>
    <div v-if="versionDialog !== null" class="import-backdrop" @click.self="versionDialog = null">
      <section class="import-dialog" role="dialog" aria-label="保存命名版本">
        <h2>保存命名版本</h2>
        <p>将为当前版本 r{{ state.content }} 创建不可变检查点。</p>
        <label class="dlg-field"
          >版本名称<input
            v-model="versionDialog"
            autofocus
            placeholder="例如：评审定稿 v1"
            @keydown.enter="submitVersion"
        /></label>
        <footer>
          <button @click="versionDialog = null">取消</button>
          <button class="primary" :disabled="!versionDialog?.trim()" @click="submitVersion">保存版本</button>
        </footer>
      </section>
    </div>
    <div v-if="restoreDialog" class="import-backdrop" @click.self="restoreDialog = null">
      <section class="import-dialog" role="dialog" aria-label="恢复历史版本">
        <h2>恢复至「{{ restoreDialog.entry.text }}」</h2>
        <p class="warning">恢复将保留完整历史，并开启新一代会话；当前待决讨论与建议将归档。</p>
        <label class="dlg-field"
          >恢复原因<input
            v-model="restoreDialog.reason"
            autofocus
            placeholder="请填写恢复原因"
            @keydown.enter="submitRestore"
        /></label>
        <footer>
          <button @click="restoreDialog = null">取消</button>
          <button class="primary" :disabled="!restoreDialog.reason.trim()" @click="submitRestore">
            确认恢复
          </button>
        </footer>
      </section>
    </div>
  </aside>
</template>
