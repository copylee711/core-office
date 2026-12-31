<script setup lang="ts">
import { ref, nextTick, computed, onMounted, onBeforeUnmount, watch } from 'vue'
import { actor, fmt, get, online, panel, pending, readonly, state } from './session'
import { word } from './word'
const props = defineProps<{ cells: string[]; slide: number }>()
type Profile = {
  bot: string
  name: string
  avatar: string
  instructions: string
  version: number
  provider: string
  model: string
  source: string
  hasKey: boolean
  memories: string[]
  memory: boolean
  site: { provider: string; model: string; remaining: number; limit: number }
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
  if (!p?.memory) return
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
async function load() {
  problem.value = ''
  bot.value=undefined
  try {
    const res = await fetch('/api/account/me', { cache: 'no-store' })
    if (!res.ok) throw Error()
    const auth = await res.json()
    if (auth.user.id !== actor.value.id) throw Error()
    csrf = auth.csrf
    const r = await fetch('/api/account/bot', { cache: 'no-store' })
    if (!r.ok) throw Error()
    bot.value = await r.json()
    pick()
  } catch {
    problem.value = '请登录主站账户，或确认账户助手服务已启用。'
  }
}
async function ask() {
  if (!bot.value || busy.value || !prompt.value.trim() || !available.value) return
  busy.value = true
  answer.value = ''
  problem.value = ''
  sent.value = excerpt.value
  controller = new AbortController()
  try {
    const r = await fetch('/api/account/bot/ask', {
      method: 'POST',
      signal: controller.signal,
      headers: { 'X-CSRF-Token': csrf, 'Content-Type': 'application/json' },
      body: JSON.stringify({
        bot: bot.value.bot,
        version: bot.value.version,
        prompt: prompt.value,
        excerpt: excerpt.value,
        memories: chosen.value,
      }),
    })
    const result = await r.json()
    if (!r.ok) throw Error(result.detail || '暂时无法回答')
    answer.value = result.answer
    await nextTick()
    reply.value?.scrollIntoView({block:'nearest'})
    bot.value.site.remaining = result.remaining
  } catch (e) {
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
  prompt.value = ''
  answer.value = ''
  excerpt.value = ''
  chosen.value = []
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
})
onBeforeUnmount(clear)
</script>
<template>
  <section class="account-assistant">
    <h3>{{ bot ? bot.avatar + ' ' + bot.name : '账户助手' }}</h3>
    <div class="bot-links"><a :href="accountLink" target="_blank" rel="noopener">管理账户 Bot ↗</a>
    <button @click="load" :disabled="busy">刷新</button></div>
    <p v-if="problem" role="alert">{{ problem }}</p>
    <template v-if="bot">
      <p>
        {{ source?.provider }} · {{ source?.model }}<br />{{
          site ? '站点今日剩余 ' + bot.site.remaining + ' 次' : '个人密钥 · 由本人付费'
        }}
      </p>
      <p v-if="!available">{{ site ? '站点暂无可用额度' : '请先在账户页添加密钥，再刷新。' }}</p>
      <fieldset :disabled="busy">
        <div class="commands">
          <button
            @click="capture(); pick()"
          >
            {{ fmt === 'pptx' ? '读取本页文字' : '重新读取选区' }}</button
          ><button @click="excerpt = ''">移除材料</button>
        </div>
        <label
          >发送预览 · {{ excerpt.length }} / 6000<textarea
            v-model="excerpt"
            rows="4"
            maxlength="6000"
            placeholder="未选择材料。可以只提问。"
          />
        </label>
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
        <div class="commands">
          <button @click="prompt = '请润色材料，仅输出可替换的单段正文。'">润色</button
          ><button @click="prompt = '概括材料的要点。'">摘要</button
          ><button @click="prompt = '检查逻辑、数字与措辞，指出问题。'">检查</button>
        </div>
        <textarea v-model="prompt" rows="3" maxlength="1200" aria-label="问题" placeholder="输入问题或要求" />
        <small>仅发送预览材料、本次要求、工作偏好与勾选的记忆。回答仅自己可见。</small>
        <button class="primary" @click="ask" :disabled="!available || !online || !prompt.trim()">发送</button>
      </fieldset>
      <button @click="clear">{{ busy ? '停止等待' : '清空' }}</button>
      <template v-if="answer"
        ><p ref="reply" aria-live="polite" class="reply">{{ answer }}</p>
        <button @click="copy">复制</button>
        <button v-if="fmt === 'docx' && !readonly" :disabled="!canSuggest" @click="suggest">
          提交为修订建议
        </button>
        <small v-if="fmt === 'docx' && !readonly">{{
          stale ? '正文已更新，请重新选择。' : '仅限单段纯文本。提交后团队成员可在修订中审阅。'
        }}</small>
      </template>
    </template>
  </section>
</template>
<style scoped>
.account-assistant {
  padding: 14px;
  overflow: auto;
  overflow-wrap: anywhere;
  font-size: 14px;
  line-height: 1.55;
}
.account-assistant h3 {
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

.account-assistant .bot-links {display:flex;align-items:center;justify-content:space-between}
.account-assistant .bot-links button{border:none;padding:0 6px}
.account-assistant h3,.account-assistant p{margin:4px 0}
.account-assistant textarea {min-height:54px}
.account-assistant summary {cursor:pointer}
.account-assistant .reply {color:#172b4d}
.account-assistant .commands {display:flex;flex-wrap:wrap}
</style>
