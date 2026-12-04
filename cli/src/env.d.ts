/** Vite 的 ?raw 导入类型声明，供 tsc 类型检查使用。 */
declare module '*?raw' {
  const content: string
  export default content
}
