import { createRouter, createWebHashHistory } from 'vue-router'
import Step1View from '@/views/Step1View.vue'
import Step2View from '@/views/Step2View.vue'
import Step3View from '@/views/Step3View.vue'
import Step4View from '@/views/Step4View.vue'
import Step5View from '@/views/Step5View.vue'

const router = createRouter({
  history: createWebHashHistory(),
  routes: [
    { path: '/', redirect: '/step1' },
    { path: '/step1', name: 'step1', component: Step1View },
    { path: '/step2', name: 'step2', component: Step2View },
    { path: '/step3', name: 'step3', component: Step3View },
    { path: '/step4', name: 'step4', component: Step4View },
    { path: '/step5', name: 'step5', component: Step5View },
  ],
})

export default router
