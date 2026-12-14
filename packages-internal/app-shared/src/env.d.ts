declare module '*.vue' {
  import type { DefineComponent } from 'vue'
  /**
   * Default component type for imports of Vue single-file components.
   */
  const component: DefineComponent
  export default component
}
