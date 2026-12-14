import { useI18n } from 'vue-i18n'
import { createToolI18n } from '../lib/toolI18n'

/**
 * Resolve editor labels and descriptions against the reactive Vue I18n locale.
 */
export function useToolI18n() {
  const { locale } = useI18n()
  return createToolI18n(locale)
}
