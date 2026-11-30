<script setup lang="ts">
/**
 * 六步之间的过渡容器。
 * 前进时新步骤从右侧滑入，回退时从左侧滑入，时长与缓动统一在 tokens.css 中。
 */
const props = withDefaults(
  defineProps<{
    stepKey: number | string
    direction?: 'forward' | 'backward'
  }>(),
  { direction: 'forward' },
)
</script>

<template>
  <div class="step-transition" :class="{ 'is-backward': props.direction === 'backward' }">
    <Transition name="step-slide" mode="out-in">
      <div :key="props.stepKey" class="step-frame">
        <slot />
      </div>
    </Transition>
  </div>
</template>

<style scoped>
.step-transition {
  min-height: 0;
}

.step-frame {
  display: block;
}
</style>
