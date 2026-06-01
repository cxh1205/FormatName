<script setup lang="ts">
import { onMounted } from 'vue'
import { useRouter } from 'vue-router'
import { useWorkflowStore } from '@/stores/workflow'
import Sidebar from '@/components/layout/Sidebar.vue'

const store = useWorkflowStore()
const router = useRouter()

onMounted(() => {
  // 从 localStorage 恢复状态
  store.initFromStorage()

  // 如果之前有进度，导航到上次停留的步骤
  if (store.currentStep) {
    const step = store.steps.find((s) => s.id === store.currentStep)
    if (step && store.canAccessStep(store.currentStep)) {
      router.push(step.path)
    }
  }
})
</script>

<template>
  <div class="app-shell">
    <Sidebar />
    <main class="main-content">
      <router-view v-slot="{ Component }">
        <transition name="slide" mode="out-in">
          <component :is="Component" />
        </transition>
      </router-view>
    </main>
  </div>
</template>

<style scoped>
.app-shell {
  display: flex;
  min-height: 100vh;
  background: #f8f9fb;
}

.main-content {
  margin-left: 250px;
  flex: 1;
  min-width: 0;
  padding: 32px 36px;
}

@media (max-width: 1100px) {
  .main-content {
    margin-left: 220px;
    padding: 24px 20px;
  }
}
</style>
