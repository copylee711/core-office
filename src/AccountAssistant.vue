<script setup lang="ts">
import { ref, nextTick, computed, onMounted, onBeforeUnmount, watch } from 'vue'
import { inspect, compile, tools, type Plan } from './documentAgent'
import {
  actor,
  send,
  mode,
  denied,
  events,
  undoable,
  undo,
  fmt,
  get,
  online,
  panel,
  pending,
  readonly,
  state,
} from './session'
import { word } from './word'
const props = defineProps<{ cells: string[]; slide: number }>()
type Profile = {
  bot: string
  name: string
  avatar: string
  avatarImage: string
  auto: string[]
  history: { prompt: string; answer: string; archived?: boolean }[]
  context: boolean
  instructions: string
  version: number
  provider: string
  model: string
  source: string
  hasKey: boolean
  memories: string[]
  memory: boolean
  site: { version: number; provider: string; model: string; remaining: number; limit: number }
}
const bot = ref<Profile>(),
  problem = ref(''),
  prompt = ref(''),
  answer = ref(''),
  busy = ref(false),
  excerpt = ref('')
const reply = ref<HTMLElement>()
const chosen = ref<number[]>([])
let csrf = '',
  controller: AbortController | undefined
const sent = ref('')
const original = ref({ version: 0, epoch: 0, start: 0, end: 0, text: '' })
const site = computed(() => bot.value?.source === 'site')
const available = computed(() => (site.value ? !!bot.value?.site.remaining : bot.value?.hasKey))
const source = computed(() => (site.value ? bot.value?.site : bot.value))
const accountLink =
  location.hostname === 'cloud.copylee.cn' ? 'https://copylee.cn/account?tab=bot' : '/account?tab=bot'
function recapture() {
  capture()
  pick()
}
function capture() {
  const { start, end } = word.selection
  const text =
    fmt.value === 'docx'
      ? [...get('body')].slice(start, end).join('')
      : fmt.value === 'xlsx'
        ? props.cells.map((c) => c + '  ' + get(c)).join('\n')
        : ['title', 'subtitle', 'extra']
            .map((k) => get(k + ':' + props.slide))
            .filter(Boolean)
            .join('\n')
  original.value = { version: state.value.content, epoch: state.value.epoch, start, end, text }
  excerpt.value = text.slice(0, 6000)
  answer.value = ''
}
const stale = computed(
  () =>
    original.value.version !== state.value.content ||
    original.value.epoch !== state.value.epoch ||
    !!pending.value ||
    !online.value,
)
const canSuggest = computed(
  () =>
    fmt.value === 'docx' &&
    !readonly.value &&
    !stale.value &&
    !!excerpt.value &&
    sent.value === excerpt.value &&
    excerpt.value === original.value.text &&
    !/[\n\r\ufffc]/.test(excerpt.value + answer.value) &&
    answer.value.length <= 4000 &&
    answer.value !== excerpt.value,
)
function pick() {
  const p = bot.value
  if (!p?.memory) {
    chosen.value = []
    return
  }
  const context = (excerpt.value + prompt.value).toLowerCase()
  chosen.value = p.memories
    .map((m, i) => {
      const terms = m.toLowerCase().match(/[a-z0-9]+|[\u4e00-\u9fff]/g) || []
      return { i, score: terms.filter((t) => context.includes(t)).length }
    })
    .sort((a, b) => b.score - a.score || b.i - a.i)
    .slice(0, 3)
    .map((x) => x.i)
}
function focus() {
  if (!busy.value) void load()
}
async function load() {
  problem.value = ''
  const previous = bot.value
  try {
    const res = await fetch('/api/account/me', { cache: 'no-store' })
    if (!res.ok) throw Error()
    const auth = await res.json()
    if (auth.user.id !== actor.value.id) throw Error()
    csrf = auth.csrf
    const r = await fetch('/api/account/bot', { cache: 'no-store' })
    if (!r.ok) throw Error()
    const fresh: Profile = await r.json()
    if (auth.user.id !== actor.value.id || busy.value) return
    bot.value = fresh
    if (previous?.version !== fresh.version || previous?.bot !== fresh.bot) pick()
  } catch {
    bot.value = undefined
    problem.value = '请登录主站账户，或确认账户助手服务已启用。'
  }
}
const previousTask = ref('')
const agent = ref(true)
const plan = ref<Plan>()
watch(prompt, () => {
  if (plan.value) {
    plan.value = undefined
    trace.value = '要求已更改，请重新生成'
  }
})
const base = ref('')
const submitted = ref('')
const trace = ref('')
const snapshot = computed(() => [state.value.epoch, state.value.content, actor.value.id, fmt.value].join(':'))
const obsolete = computed(
  () => base.value !== snapshot.value || !!pending.value || !online.value || denied.value,
)
const receipt = computed(
  () => submitted.value && events.value.find((e) => e.op === submitted.value && e.actor === actor.value.id),
)
const example = computed(() =>
  fmt.value === 'docx'
    ? '把标题居中加粗，突出表头，再把关键日期整理成表格附到文末'
    : fmt.value === 'xlsx'
      ? '按列计算合计，设置表头底色和金额格式'
      : '统一主题，梳理每页标题，再添加一页总结',
)
function switchMode(value: boolean) {
  agent.value = value
  submitted.value = ''
  plan.value = undefined
  answer.value = trace.value = problem.value = ''
}
function applyPlan(suggest = false) {
  const p = plan.value
  if (!p || obsolete.value || readonly.value || busy.value) return
  if (!p.rich && mode.value !== '编辑') return
  const op = 'agent-' + crypto.randomUUID()
  submitted.value = op
  if (p.rich) {
    send(suggest || mode.value === '建议' || state.value.trackLocked ? 'suggest' : 'set', {
      op,
      ...p.changes[0],
      base: state.value.rev.body || 0,
      rich: p.rich,
    })
  } else {
    send('batch', {
      op,
      ops: p.changes,
      value: '文档助手 · ' + p.changes.length + ' 项修改',
      base: state.value.content,
    })
  }
  trace.value = ''
  plan.value = undefined
}
async function ask() {
  if (!bot.value || busy.value || !prompt.value.trim() || !available.value) return
  if (agent.value && pending.value) {
    problem.value = '请等待文档同步后重试'
    return
  }
  busy.value = true
  answer.value = problem.value = trace.value = submitted.value = ''
  plan.value = undefined
  base.value = snapshot.value
  sent.value = excerpt.value
  controller = new AbortController()
  try {
    const lines = agent.value ? inspect(fmt.value, state.value.values) : []
    const hint =
      fmt.value === 'docx'
        ? excerpt.value.slice(0, 300)
        : fmt.value === 'xlsx'
          ? props.cells.slice(0, 12).join(',')
          : '页ID ' + props.slide
    const index = lines.map((s, i) => i + ' ' + s).join('\n')
    let material = index.slice(0, 4900)
    for (let round = 1; round <= 3; round++) {
      if (agent.value) {
        if (obsolete.value) throw Error('版本已变化，请重试')
        trace.value = '第 ' + round + ' 次调用 · ' + (round === 1 ? '读取文档结构' : '核对相关内容')
      }
      if (!bot.value) return
      const r = await fetch('/api/account/bot/ask', {
        method: 'POST',
        signal: controller.signal,
        headers: { 'X-CSRF-Token': csrf, 'Content-Type': 'application/json' },
        body: JSON.stringify({
          bot: bot.value.bot,
          version: bot.value.version,
          shared: true,
          policyVersion: bot.value.site.version,
          prompt: prompt.value,
          memories: chosen.value,
          agent: agent.value
            ? tools[fmt.value] + ' 总行数 ' + lines.length + '，剩余查找次数 ' + (3 - round)
            : '',
          excerpt: agent.value
            ? '上次任务：' + previousTask.value + '\n当前定位：' + hint + '\n文档行：\n' + material
            : excerpt.value,
        }),
      })
      const result = await r.json()
      if (!r.ok) throw Error(result.detail || '暂时无法回答')
      if (controller.signal.aborted || !bot.value || bot.value.bot !== result.profile.bot) return
      const old = bot.value.memories
      bot.value = result.profile
      if (JSON.stringify(old) !== JSON.stringify(result.profile.memories)) pick()
      if (!agent.value) {
        answer.value = result.answer
        break
      }
      if (obsolete.value) throw Error('文档已变化，已停止本次任务')
      let response
      try {
        response = JSON.parse(
          result.answer
            .trim()
            .replace(/^```(?:json)?\s*/i, '')
            .replace(/```$/, ''),
        )
      } catch {
        throw Error('模型没有返回可执行的操作清单，请简化任务后重试')
      }
      if ((response && typeof response.find === 'string') || Number.isInteger(response?.read)) {
        if (round === 3) throw Error('已达查找上限，请缩小范围后重试')
        const hits = lines
          .map((s, i) => i + ' ' + s)
          .filter((s, i) =>
            typeof response.find === 'string' ? s.includes(response.find) : i >= response.read,
          )
        material = material.slice(0, 1500) + '\n查找结果：' + (hits.join('\n').slice(0, 3300) || '无匹配')
        continue
      }
      if (!Array.isArray(response?.steps)) throw Error('方案格式错误，未修改文档')
      if (response.steps.length) plan.value = compile(fmt.value, state.value.values, response.steps)
      previousTask.value = (prompt.value + ' · ' + String(response.summary || '')).slice(0, 500)
      answer.value = String(response.summary || '已生成方案')
      trace.value = round + ' 次调用 · ' + (plan.value ? '待确认' : '仅回答')
      break
    }
    await nextTick()
    reply.value?.scrollIntoView({ block: 'nearest' })
  } catch (e) {
    trace.value = ''
    if (!controller.signal.aborted) problem.value = e instanceof Error ? e.message : '请求失败'
  } finally {
    busy.value = false
  }
}
function suggest() {
  const { start, end } = original.value
  if (canSuggest.value && word.suggestSelection(start, end, answer.value)) panel.value = '修订'
  else problem.value = '请重新选择同一段内的纯文字。'
}
async function copy() {
  try {
    await navigator.clipboard.writeText(answer.value)
  } catch {
    problem.value = '请手动选择回答并复制'
  }
}
function clear() {
  controller?.abort()
  previousTask.value = ''
  plan.value = undefined
  trace.value = submitted.value = ''
  prompt.value = ''
  answer.value = ''
  excerpt.value = ''
  if (bot.value) pick()
  else chosen.value = []
  problem.value = ''
}
watch(
  () => actor.value.id,
  () => {
    clear()
    bot.value = undefined
  },
)
onMounted(() => {
  capture()
  void load()
  window.addEventListener('focus', focus)
})
onBeforeUnmount(() => {
  window.removeEventListener('focus', focus)
  clear()
})
</script>
<template>
  <section class="account-assistant">
    <h3>
      <img v-if="bot?.avatarImage" :src="bot.avatarImage" alt="助手头像" width="32" height="32" /><span
        v-else
        >{{ bot?.avatar }}</span
      >
      {{ bot?.name || '账户助手' }}
    </h3>
    <div class="bot-links">
      <a :href="accountLink" target="_blank" rel="noopener">管理账户 Bot ↗</a>
      <button @click="load" :disabled="busy">刷新</button>
    </div>
    <p v-if="problem" role="alert">{{ problem }}</p>
    <template v-if="bot">
      <small>
        {{ source?.provider }} · {{ source?.model }} ·
        {{ site ? '站点今日剩余 ' + bot.site.remaining + ' 次' : '个人密钥 · 由本人付费' }}
      </small>
      <p v-if="!available">{{ site ? '站点暂无可用额度' : '请先在账户页添加密钥，再刷新。' }}</p>
      <fieldset :disabled="busy">
        <div class="commands">
          <button :class="{ primary: agent }" @click="switchMode(true)">文档任务</button>
          <button :class="{ primary: !agent }" @click="switchMode(false)">选区问答</button>
        </div>
        <template v-if="agent">
          <p>希望我在文档中做什么？</p>
          <details v-if="previousTask">
            <summary>接着上次任务</summary>
            <p>{{ previousTask }}</p>
            <button @click="previousTask = ''">移除上下文</button>
          </details>
          <button class="example" @click="prompt = example">{{ example }}</button>
          <small
            >将向所选模型提供文档文字与结构、勾选的记忆及近期上下文。可查找整份文档。最多调用 3
            次，逐次计费。预览后再执行，任务不存入账户对话。</small
          >
        </template>
        <template v-else>
          <div class="commands">
            <button
              @click="recapture"
            >
              {{ fmt === 'pptx' ? '读取本页文字' : '重新读取选区' }}</button><button @click="excerpt = ''">
              移除材料
            </button>
          </div>
          <label
            >发送预览 · {{ excerpt.length }} / 6000<textarea
              v-model="excerpt"
              rows="4"
              maxlength="6000"
              placeholder="未选择材料。可以只提问。"
            />
          </label>
        </template>
        <details v-if="bot.context">
          <summary>
            跨会话上下文 · 最近 {{ bot.history.slice(-4).filter((t) => !t.archived).length }} 轮
          </summary>
          <p v-for="t in bot.history.slice(-4).filter((t) => !t.archived)" :key="t.prompt">
            <strong>{{ t.prompt.slice(0, 1000) }}</strong><br />{{ t.answer.slice(0, 1000) }}
          </p>
        </details>
        <details v-if="bot.instructions || bot.memory">
          <summary>工作偏好和记忆 · {{ chosen.length }} 条</summary>
          <p>{{ bot.instructions }}</p>
          <template v-if="bot.memory"
            ><button @click="pick">匹配相关记忆</button>
            <label v-for="(m, i) in bot.memories" :key="i"
              ><input
                type="checkbox"
                v-model="chosen"
                :value="i"
                :disabled="chosen.length >= 3 && !chosen.includes(i)"
              />{{ m }}</label
            ></template
          >
        </details>
        <div v-if="!agent" class="commands">
          <button @click="prompt = '请润色材料，仅输出可替换的单段正文。'">润色</button
          ><button @click="prompt = '概括材料的要点。'">摘要</button
          ><button @click="prompt = '检查逻辑、数字与措辞，指出问题。'">检查</button>
        </div>
        <textarea v-model="prompt" rows="3" maxlength="1200" aria-label="问题" placeholder="输入问题或要求" />
        <small v-if="!agent"
          >发送问题、材料、偏好和勾选的记忆。{{ bot.memory ? '从问题自动整理记忆。' : ''
          }}{{
            bot.context
              ? '附带近期对话。' + (excerpt ? '本轮含材料，不存对话。' : '本轮保存至账户对话。')
              : '不保存或引用对话。'
          }}</small
        >
        <button class="primary" @click="ask" :disabled="!available || !online || !prompt.trim()">
          {{ agent ? '读取文档并生成方案' : '发送' }}
        </button>
      </fieldset>
      <button @click="clear">{{ busy ? '停止等待' : '清空' }}</button>
      <small v-if="trace">{{ trace }}</small>
      <template v-if="answer"
        ><p ref="reply" aria-live="polite" class="reply">{{ answer }}</p>
        <template v-if="plan">
          <strong>修改预览 · {{ plan.preview.length }} 项</strong>
          <ol>
            <li v-for="(line, i) in plan.preview" :key="i">{{ line }}</li>
          </ol>
          <p v-if="obsolete">版本变化或未同步，请重新生成。</p>
          <p v-else-if="readonly">当前为只读，不能执行。</p>
          <template v-else>
            <button class="primary" v-if="mode === '编辑' && !state.trackLocked" @click="applyPlan()">
              应用全部修改
            </button>
            <button v-if="plan.rich" @click="applyPlan(true)">作为修订提交</button>
          </template>
        </template>
        <p v-if="submitted" role="status">
          {{ receipt ? '已保存到协作文档' : pending ? '正在同步…' : '未确认保存，请查看同步提示' }}
        </p>
        <button v-if="receipt && undoable?.op === submitted && !readonly" @click="undo()">
          撤销本次操作
        </button>
        <button @click="copy">复制</button>
        <button v-if="!agent && fmt === 'docx' && !readonly" :disabled="!canSuggest" @click="suggest">
          提交为修订建议
        </button>
        <small v-if="!agent && fmt === 'docx' && !readonly">{{
          stale ? '正文已更新，请重新选择。' : '仅限单段纯文本。提交后团队成员可在修订中审阅。'
        }}</small>
      </template>
    </template>
  </section>
</template>
<style scoped>
.account-assistant .example {
  background: #f2f6fb;
  border: none;
  padding: 12px;
  line-height: 1.55;
  text-align: left;
}
.account-assistant ol {
  padding-left: 20px;
  max-height: 240px;
  overflow: auto;
}
.account-assistant li {
  white-space: pre-wrap;
  margin: 6px 0;
}
.account-assistant small {
  color: #586875;
  font-size: 12px;
}

.account-assistant img {
  border-radius: 50%;
}
.account-assistant {
  padding: 14px;
  overflow: auto;
  overflow-wrap: anywhere;
  font-size: 14px;
  line-height: 1.55;
}
.account-assistant h3 {
  display: flex;
  align-items: center;
  gap: 8px;
  margin: 0 0 6px;
}
.account-assistant fieldset {
  padding: 0;
  border: 0;
  min-width: 0;
  margin: 0;
}
.account-assistant textarea {
  display: block;
  width: 100%;
  border: 1px solid #abb7ca;
  border-radius: 6px;
  font: inherit;
  resize: vertical;
  padding: 7px;
  margin: 6px 0;
}
.account-assistant button {
  display: inline-flex;
  align-items: center;
  border: 1px solid #c5ceda;
  background: white;
  padding: 5px 9px;
  margin: 4px 4px 4px 0;
  border-radius: 5px;
  color: #214671;
}
.account-assistant .primary {
  background: #155bbb;
  color: white;
}
.account-assistant small,
.account-assistant label {
  display: block;
}
.account-assistant details,
.account-assistant .commands {
  margin: 10px 0;
}
.account-assistant .reply {
  padding: 10px;
  white-space: pre-wrap;
  background: #eef4fc;
}
.account-assistant [role='alert'] {
  color: #9a3412;
}

.account-assistant .bot-links {
  display: flex;
  align-items: center;
  justify-content: space-between;
}
.account-assistant .bot-links button {
  border: none;
  padding: 0 6px;
}
.account-assistant h3,
.account-assistant p {
  margin: 4px 0;
}
.account-assistant textarea {
  min-height: 54px;
}
.account-assistant summary {
  cursor: pointer;
}
.account-assistant .reply {
  color: #172b4d;
}
.account-assistant .commands {
  display: flex;
  flex-wrap: wrap;
}
</style>
