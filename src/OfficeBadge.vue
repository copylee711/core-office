<script setup lang="ts">
defineProps<{ letter: 'W' | 'X' | 'P' }>()
const colors = { W: '#3b73df', X: '#149165', P: '#e46d40' }
</script>

<template>
  <svg viewBox="0 0 24 24" aria-hidden="true" stroke="none">
    <path :fill="colors[letter]" d="M2 3Q2 0 5 0H15L22 7V21Q22 24 19 24H5Q2 24 2 21Z" />
    <text x="12" y="16.6" text-anchor="middle" fill="white" font-family="Segoe UI, sans-serif" font-weight="700" font-size="12">{{ letter }}</text>
  </svg>
</template>
