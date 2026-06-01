<script setup lang="ts">
import { computed } from 'vue'
import { useRouter } from 'vue-router'
import { useWorkflowStore } from '@/stores/workflow'
import type { StepInfo } from '@/types'

const router = useRouter()
const store = useWorkflowStore()

const s1 = computed(() => store.steps.find(s => s.id === 1)!)
const s2 = computed(() => store.steps.find(s => s.id === 2)!)
const s3 = computed(() => store.steps.find(s => s.id === 3)!)
const s4 = computed(() => store.steps.find(s => s.id === 4)!)
const s5 = computed(() => store.steps.find(s => s.id === 5)!)

function isCur(s: StepInfo) { return store.currentStep === s.id }
function st(s: StepInfo) {
  const c: string[] = []
  if (isCur(s)) c.push('cur')
  if (s.status === 'completed') c.push('done')
  if (s.status === 'locked') c.push('locked')
  return c
}
function go(s: StepInfo) {
  if (s.status === 'locked') return
  if (store.navigateToStep(s.id)) router.push(s.path)
}
</script>

<template>
  <aside class="sb">
    <div class="brand">
      <div class="brand-icon">FN</div>
      <div class="brand-t">
        <span class="brand-name">Format Name</span>
        <span class="brand-sub">快速重命名工具</span>
      </div>
    </div>

    <nav class="tree">

      <!-- ═══ 步骤 1 ═══ -->
      <div class="row" :class="st(s1)" @click="go(s1)">
        <span class="dot">1</span>
        <!-- 跳线右拐角：宽的 box 右侧伸出一段 ╮ 形 -->
        <span class="lbl wide">{{ s1.name }}</span>
        <span class="jR jR-top" :class="{ on: s1.status !== 'locked' }"></span>
      </div>

      <!-- 脊柱 ①→② -->
      <div class="sp" :class="{ on: s1.status !== 'locked' }"><i></i></div>

      <!-- ═══ 步骤 2 ═══ -->
      <div class="row" :class="st(s2)" @click="go(s2)">
        <span class="dot">2</span>
        <span class="lbl narrow">{{ s2.name }}</span>
        <!-- 跳线右竖线段 -->
        <span class="jR jR-mid" :class="{ on: s2.status !== 'locked' && s5.status !== 'locked' }"></span>
      </div>

      <div class="sp" :class="{ on: s2.status !== 'locked' }"><i></i></div>

      <!-- ═══ 步骤 3 ═══ -->
      <div class="row" :class="st(s3)" @click="go(s3)">
        <span class="dot">3</span>
        <span class="lbl narrow">{{ s3.name }}</span>
        <span class="jR jR-mid" :class="{ on: s3.status !== 'locked' && s5.status !== 'locked' }"></span>
      </div>

      <div class="sp" :class="{ on: s3.status !== 'locked' }"><i></i></div>

      <!-- ═══ 步骤 4 ═══ -->
      <div class="row" :class="st(s4)" @click="go(s4)">
        <span class="dot">4</span>
        <span class="lbl narrow">{{ s4.name }}</span>
        <span class="jR jR-mid" :class="{ on: s4.status !== 'locked' && s5.status !== 'locked' }"></span>
      </div>

      <div class="sp" :class="{ on: s4.status !== 'locked' }"><i></i></div>

      <!-- ═══ 步骤 5 ═══ -->
      <div class="row" :class="st(s5)" @click="go(s5)">
        <span class="dot">5</span>
        <!-- 跳线右拐角：接入 ⑤ 右侧 ╯ 形 -->
        <span class="lbl wide">{{ s5.name }}</span>
        <span class="jR jR-bot" :class="{ on: s5.status !== 'locked' }"></span>
      </div>

      <p class="hint">{{ store.statusHint }}</p>
    </nav>

    <div class="foot">
      <span><b>{{ store.fileEntries.length }}</b> 文件</span>
      <span><b>{{ store.tableData ? store.tableData.rowCount : 0 }}</b> 行数据</span>
      <button class="rst" @click="store.resetAll()">重置</button>
    </div>
  </aside>
</template>

<style scoped>
.sb {
  position: fixed; left: 0; top: 0; bottom: 0;
  width: 250px;
  background: #f9fafb;
  border-right: 1px solid #e5e8ed;
  display: flex; flex-direction: column;
  z-index: 100;
}

/* 品牌 */
.brand {
  display: flex; align-items: center; gap: 12px;
  padding: 22px 18px 20px; background: #fff;
  border-bottom: 1px solid #edf0f4;
}
.brand-icon {
  width: 36px; height: 36px; border-radius: 8px;
  background: #602f88; color: #fff;
  font-size: 13px; font-weight: 700;
  display: flex; align-items: center; justify-content: center;
  flex-shrink: 0;
}
.brand-t { display: flex; flex-direction: column; gap: 1px; }
.brand-name { font-size: 14px; font-weight: 650; color: #1e2129; }
.brand-sub  { font-size: 10.5px; color: #8f95a3; }

/* 树 */
.tree {
  flex: 1; overflow-y: auto;
  padding: 22px 4px 12px 14px;
}

/* ==============================================
   行
   ============================================== */
.row {
  display: flex; align-items: center; gap: 6px;
  cursor: pointer; user-select: none;
  position: relative;
  transition: opacity 0.18s;
}
.row.locked { opacity: 0.38; cursor: not-allowed; }

/* ---- 圆点 ---- */
.dot {
  width: 28px; height: 28px; border-radius: 50%;
  display: flex; align-items: center; justify-content: center;
  flex-shrink: 0;
  font-size: 12px; font-weight: 700;
  background: #fff;
  color: #8f95a3;
  border: 1.8px solid #d7dae0;
  transition: all 0.25s ease;
}
.row.done .dot { background: #ecfdf5; color: #16a34a; border-color: #86efac; }
.row.cur  .dot { background: #602f88; color: #fff; border-color: #602f88; box-shadow: 0 0 0 5px rgba(96,47,136,0.10); }

/* ---- 方框 ---- */
.lbl {
  flex-shrink: 0;
  padding: 10px 15px;
  border-radius: 8px;
  background: #fff;
  border: 1px solid #e9ebf0;
  font-size: 13px; font-weight: 500; color: #3a3f4b;
  transition: all 0.2s ease;
  box-shadow: 0 1px 1.5px rgba(0,0,0,0.025);
}
.lbl.wide   { width: 140px; }
.lbl.narrow { width: 120px; }

.row.cur  .lbl { background: #f8f4fc; border-color: #d4c3e8; color: #602f88; font-weight: 600; }
.row.done .lbl { color: #6b7280; }
.row:hover:not(.locked) .lbl { background: #f3f5f8; border-color: #d0d4dc; }
.row.cur:hover:not(.locked) .lbl { background: #f2ecf8; }

/* ==============================================
   脊柱竖线（dot 中心 x=14）
   ============================================== */
.sp {
  height: 12px;
  padding-left: 14px;
}
.sp i {
  display: block; width: 1.5px; height: 100%;
  background: #e5e7ed;
  transition: background 0.3s;
}
.sp.on i { background: #b68fd6; }

/* ==============================================
   右侧跳线（①→⑤）
   位于窄框右侧、宽框刚好覆盖的位置
   ============================================== */

/* 跳线公共 */
.jR {
  position: absolute;
  transition: border-color 0.3s, background 0.3s;
}

/* 顶部拐角 ╮（① 右侧） */
.jR-top {
  /* dot(28) + gap(6) + wide(138) = 172；竖线放 178 */
  left: 178px; top: 0; bottom: -6px;
  width: 10px;
  border-right: 1.5px solid #e5e7ed;
  border-bottom: 1.5px solid #e5e7ed;
  border-radius: 0 0 6px 0;
}
.jR-top.on { border-color: #b68fd6; }

/* 中间竖线段（②③④） */
.jR-mid {
  /* 右竖线在 x=178 */
  left: 178px;
  top: -6px; bottom: -6px;
  width: 1.5px;
  background: #e5e7ed;
}
.jR-mid.on { background: #b68fd6; }

/* 底部拐角 ╯（⑤ 右侧） */
.jR-bot {
  left: 178px; top: -6px; bottom: 0;
  width: 10px;
  border-right: 1.5px solid #e5e7ed;
  border-top: 1.5px solid #e5e7ed;
  border-radius: 0 6px 0 0;
}
.jR-bot.on { border-color: #b68fd6; }

/* ==============================================
   提示 / 底部
   ============================================== */
.hint {
  margin: 18px 0 0;
  padding: 10px 13px;
  background: #fff; border: 1px solid #eef0f4; border-radius: 8px;
  font-size: 11.5px; color: #6b7280; line-height: 1.55;
}

.foot {
  display: flex; align-items: center; gap: 12px;
  padding: 14px 18px; background: #fff;
  border-top: 1px solid #edf0f4;
  font-size: 11px; color: #8f95a3;
}
.foot b { font-size: 13px; font-weight: 650; color: #1e2129; margin-right: 2px; }
.rst {
  margin-left: auto;
  font-size: 11px; color: #8f95a3; background: none;
  border: 1px solid #e5e7ed; border-radius: 6px;
  padding: 4px 11px; cursor: pointer; transition: all 0.15s;
}
.rst:hover { color: #dc2626; border-color: #fecaca; background: #fef2f2; }
</style>
