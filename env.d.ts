/// <reference types="vite/client" />

declare module '*.vue' {
  import type { DefineComponent } from 'vue'
  const component: DefineComponent<object, object, unknown>
  export default component
}

declare module 'xlsx' {
  export function read(buffer: ArrayBuffer, opts?: { type: string }): WorkBook
  export const utils: XLSXUtils

  interface WorkBook {
    SheetNames: string[]
    Sheets: Record<string, WorkSheet>
  }

  interface WorkSheet {
    [key: string]: unknown
  }

  interface XLSXUtils {
    sheet_to_json<T>(sheet: WorkSheet, opts?: { header: number }): T[]
  }
}
