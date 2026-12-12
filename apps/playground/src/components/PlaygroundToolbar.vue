<script setup lang="ts">
import IconButton from '@docxkit/app-shared/components/IconButton.vue'
import { Button } from '@docxkit/app-shared/components/ui/button'
import {
  DropdownMenu,
  DropdownMenuContent,
  DropdownMenuItem,
  DropdownMenuTrigger,
} from '@docxkit/app-shared/components/ui/dropdown-menu'
import { Input } from '@docxkit/app-shared/components/ui/input'
import { useToolI18n } from '@docxkit/app-shared/composables/useToolI18n'
import {
  Check,
  ChevronDown,
  LayoutGrid,
  LoaderCircle,
  Play,
  RotateCcw,
} from '@lucide/vue'
import { useMediaQuery } from '@vueuse/core'
import { computed, shallowRef } from 'vue'
import { useI18n } from 'vue-i18n'
import type { DocxPreset } from 'docx-kit'
import type { Preset } from '../constants/templates'

interface Props {
  /**
   * Selected document example.
   */
  activePreset: Preset
  /**
   * Optional style configuration applied to generated documents.
   */
  activeStylePreset: DocxPreset | null
  /**
   * Prevent duplicate generation while a document is being built.
   */
  loading: boolean
  /**
   * Available document examples.
   */
  presets: readonly Preset[]
  /**
   * Available style presets.
   */
  stylePresets: readonly DocxPreset[]
}
const props = defineProps<Props>()
const emit = defineEmits<{
  loadPreset: [preset: Preset]
  reset: []
  run: []
  selectStylePreset: [preset: DocxPreset | null]
}>()
const { t } = useI18n()
const { exampleLabel, styleDescription, styleTitle } = useToolI18n()
const search = shallowRef('')
const showStyleLabel = useMediaQuery('(min-width: 40rem)')
const defaultStyleLabel = computed(() =>
  t(showStyleLabel.value ? 'none' : 'defaultStyle'),
)
const filteredPresets = computed(() =>
  props.presets.filter(preset =>
    `${exampleLabel(preset.label)} ${preset.label}`
      .toLowerCase()
      .includes(search.value.toLowerCase()),
  ),
)

function onSearchKeydown(event: KeyboardEvent) {
  // Keep menu typeahead from stealing text input; preserve dismissal/navigation.
  if (event.key.length === 1 || event.isComposing) {
    event.stopPropagation()
  }
}
</script>

<template>
  <div
    class="workspace-toolbar min-h-12 flex-nowrap py-1.5 max-sm:gap-1.5 max-[360px]:px-2"
  >
    <DropdownMenu @update:open="search = ''">
      <DropdownMenuTrigger as-child>
        <Button
          :aria-label="t('examples')"
          variant="outline"
          size="sm"
          class="min-w-0 shrink max-sm:text-xs"
        >
          <LayoutGrid class="hidden sm:block" />
          <span class="truncate">{{ exampleLabel(activePreset.label) }}</span>
          <ChevronDown />
        </Button>
      </DropdownMenuTrigger>
      <DropdownMenuContent
        align="start"
        class="w-64"
      >
        <Input
          @keydown="onSearchKeydown"
          v-model="search"
          :placeholder="t('searchExamples')"
          :aria-label="t('searchExamples')"
          class="mb-1"
        />
        <DropdownMenuItem
          @select="emit('loadPreset', preset)"
          v-for="preset in filteredPresets"
          :key="preset.id"
          :aria-current="activePreset.id === preset.id"
        >
          {{ exampleLabel(preset.label) }}
          <Check
            v-if="activePreset.id === preset.id"
            class="ml-auto"
          />
        </DropdownMenuItem>
        <p
          v-if="!filteredPresets.length"
          class="p-3 text-xs text-muted-foreground"
        >
          {{ t('noExamples') }}
        </p>
      </DropdownMenuContent>
    </DropdownMenu>
    <span
      v-if="showStyleLabel"
      class="text-xs text-muted-foreground"
    >
      {{ t('styleLabel') }}
    </span>
    <DropdownMenu>
      <DropdownMenuTrigger as-child>
        <Button
          :aria-label="t('selectStyle')"
          variant="outline"
          size="sm"
          class="max-sm:text-xs"
        >
          {{
            activeStylePreset
              ? styleTitle(activeStylePreset.id, activeStylePreset.name)
              : defaultStyleLabel
          }}
          <ChevronDown />
        </Button>
      </DropdownMenuTrigger>
      <DropdownMenuContent
        align="start"
        class="w-72"
      >
        <DropdownMenuItem
          @select="emit('selectStylePreset', null)"
          :aria-current="!activeStylePreset"
        >
          {{ defaultStyleLabel }}
          <Check
            v-if="!activeStylePreset"
            class="ml-auto"
          />
        </DropdownMenuItem>
        <DropdownMenuItem
          @select="emit('selectStylePreset', preset)"
          v-for="preset in stylePresets"
          :key="preset.id"
          :aria-current="activeStylePreset?.id === preset.id"
          class="items-start"
        >
          <div>
            <p>{{ styleTitle(preset.id, preset.name) }}</p>
            <p class="mt-1 text-xs text-muted-foreground">
              {{ styleDescription(preset.id, preset.description ?? '') }}
            </p>
          </div>
          <Check
            v-if="activeStylePreset?.id === preset.id"
            class="mt-0.5 ml-auto"
          />
        </DropdownMenuItem>
      </DropdownMenuContent>
    </DropdownMenu>
    <div class="ml-auto flex shrink-0 items-center gap-1 sm:gap-2">
      <IconButton
        @click="emit('reset')"
        :label="t('resetCodeTitle')"
      >
        <RotateCcw />
      </IconButton>
      <Button
        @click="emit('run')"
        :disabled="loading"
        size="sm"
      >
        <LoaderCircle
          v-if="loading"
          class="animate-spin"
        />
        <Play v-else />
        <span class="max-[360px]:sr-only">
          {{ t(loading ? 'running' : 'runAction') }}
        </span>
        <kbd
          class="ml-1 hidden rounded border border-current/30 px-1 py-0.5 text-[10px] sm:inline"
        >
          ⌘ ↵
        </kbd>
      </Button>
    </div>
  </div>
</template>
