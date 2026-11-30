<script setup lang="ts">
// 第 2 个提交会把这里替换成六步外壳（StepIndicator + StepTransition）。
const productName = 'FormatName'
const version = '3.0'
</script>

<template>
  <main class="boot">
    <h1>{{ productName }}</h1>
    <p>{{ version }} 脚手架已就绪，等待六步外壳。</p>
  </main>
</template>

<style scoped>
.boot {
  min-height: 100vh;
  display: grid;
  place-content: center;
  gap: 0.5rem;
  text-align: center;
}
</style>
