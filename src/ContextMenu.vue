<script setup lang="ts">
import { computed, nextTick, onBeforeUnmount, onMounted, ref, type Component } from 'vue'
import { ChevronRight, Check } from '@lucide/vue'

export type MenuItem =
  | { divider: true }
  | {
      label: string
      shortcut?: string
      disabled?: boolean
      danger?: boolean
      active?: boolean
      accent?: 'paste' | 'merge' | 'comment' | 'danger'
      icon?: Component
      children?: MenuItem[]
      run?: () => void
    }

const props = defineProps<{
  x: number
  y: number
  items: MenuItem[]
}>()
const emit = defineEmits<{ close: [] }>()
const root = ref<HTMLElement>()
const openSub = ref(-1)

const pos = computed(() => {
  const w = 252
  const h = props.items.reduce((acc, it) => acc + ('divider' in it ? 11 : 34), 14)
  const left = Math.max(8, Math.min(props.x, window.innerWidth - w - 8))
  const top = Math.max(8, Math.min(props.y, window.innerHeight - h - 8))
  return { left: left + 'px', top: top + 'px' }
})
const flip = computed(() => parseFloat(pos.value.left) + 252 + 210 > window.innerWidth)
const hasIcons = computed(() => props.items.some((i) => !('divider' in i) && (i.icon || i.active)))

// Position long contextual lists from their measured size, including separators.
const vFitSubmenu = {
  mounted(el: HTMLElement) {
    el.style.maxHeight = 'calc(100vh - 16px)'
    el.style.overflowY = 'auto'
    const box = el.getBoundingClientRect()
    const clamp = (start: number, end: number, extent: number) =>
      Math.max(8 - start, Math.min(0, extent - 8 - end))
    el.style.translate = clamp(box.left, box.right, window.innerWidth) + 'px ' +
      clamp(box.top, box.bottom, window.innerHeight) + 'px'
  },
}

function activate(item: Exclude<MenuItem, { divider: true }>, i: number) {
  if (item.disabled) return
  if (item.children) {
    openSub.value = openSub.value === i ? -1 : i
    return
  }
  item.run?.()
  emit('close')
}
function buttons(scope: ParentNode | null | undefined) {
  return Array.from(scope?.querySelectorAll<HTMLButtonElement>(':scope > .ctx-row > button:enabled') ?? [])
}
function onKey(e: KeyboardEvent) {
  if (e.key === 'Escape') return emit('close')
  const el = document.activeElement as HTMLElement | null
  const menu = el?.closest('.ctx-menu, .ctx-sub') ?? root.value
  const list = buttons(menu)
  const at = el ? list.indexOf(el as HTMLButtonElement) : -1
  if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
    e.preventDefault()
    const step = e.key === 'ArrowDown' ? 1 : -1
    list[(at + step + list.length) % list.length]?.focus()
  } else if (e.key === 'ArrowRight' && el?.getAttribute('aria-haspopup')) {
    e.preventDefault()
    el.click()
    nextTick(() => buttons(el.parentElement?.querySelector('.ctx-sub'))[0]?.focus())
  } else if (e.key === 'ArrowLeft' && el?.closest('.ctx-sub')) {
    e.preventDefault()
    ;(el.closest('.ctx-row')?.querySelector(':scope > button') as HTMLElement | null)?.focus()
    openSub.value = -1
  }
}
function onDown(e: MouseEvent) {
  const el = e.target as HTMLElement | null
  if (!el?.closest('.ctx-menu')) emit('close')
}
function onBlur() {
  emit('close')
}
onMounted(() => {
  window.addEventListener('keydown', onKey)
  window.addEventListener('mousedown', onDown, true)
  window.addEventListener('blur', onBlur)
  nextTick(() => root.value?.focus())
})
onBeforeUnmount(() => {
  window.removeEventListener('keydown', onKey)
  window.removeEventListener('mousedown', onDown, true)
  window.removeEventListener('blur', onBlur)
})
</script>
<template>
  <div ref="root" class="ctx-menu" role="menu" tabindex="-1" :style="pos" @contextmenu.prevent>
    <template v-for="(item, i) in items" :key="i">
      <hr v-if="'divider' in item" />
      <div v-else class="ctx-row" @mouseenter="openSub = item.children && !item.disabled ? i : -1">
        <button
          role="menuitem"
          :aria-haspopup="item.children ? 'menu' : undefined"
          :aria-expanded="item.children ? openSub === i : undefined"
          :disabled="item.disabled"
          :class="{ danger: item.danger, active: item.active }"
          @click="activate(item, i)"
        >
          <i v-if="hasIcons" class="ctx-icon" :class="item.accent ? 'accent-' + item.accent : ''"
            ><component :is="item.icon" v-if="item.icon" /><Check v-else-if="item.active"
          /></i>
          <span>{{ item.label }}</span>
          <kbd v-if="item.shortcut">{{ item.shortcut }}</kbd>
          <span v-if="item.children" class="ctx-arrow-wrap"><ChevronRight class="ctx-arrow" /></span>
        </button>
        <div v-if="item.children && openSub === i" v-fit-submenu class="ctx-sub" :class="{ flip }" role="menu">
          <template v-for="(sub, j) in item.children" :key="j">
            <hr v-if="'divider' in sub" />
            <div v-else class="ctx-row">
              <button
                role="menuitem"
                :disabled="sub.disabled"
                :class="{ danger: sub.danger, active: sub.active }"
                @click="activate(sub, j)"
              >
                <i class="ctx-icon" :class="sub.accent ? 'accent-' + sub.accent : ''"
                  ><component :is="sub.icon" v-if="sub.icon" /><Check v-else-if="sub.active"
                /></i>
                <span>{{ sub.label }}</span>
                <kbd v-if="sub.shortcut">{{ sub.shortcut }}</kbd>
              </button>
            </div>
          </template>
        </div>
      </div>
    </template>
  </div>
</template>
