<script setup lang="ts">
import {
  BookOpen,
  Check,
  HelpCircle,
  Languages,
  Monitor,
  Moon,
  Sun,
} from '@lucide/vue'
import { computed } from 'vue'
import { useI18n } from 'vue-i18n'
import { useAppPreferences } from '../composables/useAppPreferences'
import IconButton from './IconButton.vue'
import {
  DropdownMenu,
  DropdownMenuContent,
  DropdownMenuItem,
  DropdownMenuSeparator,
  DropdownMenuTrigger,
} from './ui/dropdown-menu'

/**
 * Identifies the active editor so the header can link to its sibling.
 */
const props = defineProps<{
  /**
   * Current editor used to select the destination of the application switcher.
   */
  app: 'playground' | 'theme-studio'
}>()
/**
 * Requests the help dialog from the active editor.
 */
const emit = defineEmits<{ help: [] }>()
/**
 * Current language and translations for the header menus.
 */
const { locale, t } = useI18n()
/**
 * Appearance preference shared across both editors.
 */
const { colorMode } = useAppPreferences()
/**
 * Supported locale codes paired with their native names.
 */
const languages = [
  { id: 'en-US', label: 'English' },
  { id: 'zh-CN', label: '简体中文' },
  { id: 'zh-TW', label: '繁體中文' },
]
/**
 * Color schemes with labels that follow the current locale.
 */
const modes = computed(() => [
  { icon: Sun, id: 'light' as const, label: t('light') },
  { icon: Moon, id: 'dark' as const, label: t('dark') },
  { icon: Monitor, id: 'auto' as const, label: t('system') },
])
/**
 * Localized documentation root, with English served at the site root.
 */
const documentationUrl = computed(
  () =>
    `https://docx-kit.ntnyq.dev/${locale.value === 'en-US' ? '' : `${locale.value}/`}`,
)
/**
 * Link to the other editor with the current language preserved.
 */
const siblingUrl = computed(
  () =>
    `https://docx-kit-${props.app === 'playground' ? 'theme-studio' : 'playground'}.ntnyq.dev/?lang=${locale.value}`,
)
/**
 * Product name displayed on the editor switcher.
 */
const siblingTitle = computed(() =>
  props.app === 'playground' ? 'Theme Studio' : 'Playground',
)
</script>

<template>
  <header
    class="flex h-12 shrink-0 items-center gap-2 border-b px-3 whitespace-nowrap max-[360px]:gap-1 max-[360px]:px-2 max-[360px]:text-xs sm:px-5 sm:text-base"
  >
    <a
      :href="documentationUrl"
      class="flex items-center gap-1.5 font-semibold"
    >
      <img
        src="../../../../docs/public/brand/logo.svg"
        alt=""
        class="size-6 sm:size-7"
      />
      docx-kit
    </a>
    <h1 class="font-medium text-muted-foreground">
      {{ app === 'playground' ? 'Playground' : 'Theme Studio' }}
    </h1>
    <span
      v-if="app === 'theme-studio'"
      class="ml-2 hidden border-l pl-4 text-xs text-muted-foreground md:inline"
    >
      {{ t('appTaglineStudio') }}
    </span>
    <nav
      :aria-label="t('otherApps')"
      class="ml-auto flex items-center min-[360px]:gap-1"
    >
      <DropdownMenu>
        <DropdownMenuTrigger as-child>
          <IconButton :label="t('language')"><Languages /></IconButton>
        </DropdownMenuTrigger>
        <DropdownMenuContent align="end">
          <DropdownMenuItem
            @select="locale = language.id"
            v-for="language in languages"
            :key="language.id"
            :aria-current="locale === language.id"
          >
            {{ language.label }}
            <Check
              v-if="locale === language.id"
              class="ml-auto"
            />
          </DropdownMenuItem>
        </DropdownMenuContent>
      </DropdownMenu>
      <DropdownMenu>
        <DropdownMenuTrigger as-child>
          <IconButton :label="t('appearance')">
            <Sun v-if="colorMode === 'light'" />
            <Moon v-else-if="colorMode === 'dark'" />
            <Monitor v-else />
          </IconButton>
        </DropdownMenuTrigger>
        <DropdownMenuContent align="end">
          <DropdownMenuItem
            @select="colorMode = mode.id"
            v-for="mode in modes"
            :key="mode.id"
            :aria-current="colorMode === mode.id"
          >
            <component :is="mode.icon" />
            {{ mode.label }}
            <Check
              v-if="colorMode === mode.id"
              class="ml-auto"
            />
          </DropdownMenuItem>
        </DropdownMenuContent>
      </DropdownMenu>
      <DropdownMenu>
        <DropdownMenuTrigger as-child>
          <IconButton :label="t('otherApps')"><BookOpen /></IconButton>
        </DropdownMenuTrigger>
        <DropdownMenuContent align="end">
          <DropdownMenuItem as-child>
            <a
              :href="documentationUrl"
              target="_blank"
              rel="noopener noreferrer"
            >
              {{ t('docs') }}
            </a>
          </DropdownMenuItem>
          <DropdownMenuSeparator />
          <DropdownMenuItem as-child>
            <a
              :href="siblingUrl"
              target="_blank"
              rel="noopener noreferrer"
            >
              {{ siblingTitle }}
            </a>
          </DropdownMenuItem>
        </DropdownMenuContent>
      </DropdownMenu>
      <IconButton
        @click="emit('help')"
        :label="t('help')"
      >
        <HelpCircle />
      </IconButton>
    </nav>
  </header>
</template>
