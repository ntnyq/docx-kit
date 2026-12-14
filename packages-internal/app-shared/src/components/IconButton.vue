<script setup lang="ts">
import { useAttrs } from 'vue'
import { Button } from './ui/button'
import { Tooltip, TooltipContent, TooltipTrigger } from './ui/tooltip'

defineProps<{
  /**
   * Accessible button name and tooltip text.
   */
  label: string
}>()
defineOptions({ inheritAttrs: false })
/**
 * Forward listeners and attributes to the button inside the tooltip.
 */
const attrs = useAttrs()
</script>

<template>
  <Tooltip>
    <TooltipTrigger as-child>
      <Button
        v-bind="attrs"
        :aria-label="label"
        variant="ghost"
        size="icon-sm"
        type="button"
      >
        <slot />
      </Button>
    </TooltipTrigger>
    <TooltipContent>{{ label }}</TooltipContent>
  </Tooltip>
</template>
