<script setup lang="ts">
import { useI18n } from 'vue-i18n'
import {
  AlertDialog,
  AlertDialogCancel,
  AlertDialogContent,
  AlertDialogDescription,
  AlertDialogFooter,
  AlertDialogHeader,
  AlertDialogTitle,
} from './ui/alert-dialog'
import { Button } from './ui/button'

/**
 * Content of the reset confirmation dialog.
 * @property description - Changes that will be discarded by a reset.
 * @property title - Heading identifying the pending reset.
 */
defineProps<{ description: string; title: string }>()
/**
 * Signals that the user accepted the pending reset.
 */
const emit = defineEmits<{ confirm: [] }>()
/**
 * Dialog visibility controlled by the editor.
 */
const open = defineModel<boolean>('open', { required: true })
/**
 * Translations for the reset and cancel actions.
 */
const { t } = useI18n()

/**
 * Confirm the pending action and close the dialog.
 */
function confirm() {
  // Apply the pending action before the owner clears it when the dialog closes.
  emit('confirm')
  open.value = false
}
</script>

<template>
  <AlertDialog v-model:open="open">
    <AlertDialogContent>
      <AlertDialogHeader>
        <AlertDialogTitle>{{ title }}</AlertDialogTitle>
        <AlertDialogDescription>{{ description }}</AlertDialogDescription>
      </AlertDialogHeader>
      <AlertDialogFooter>
        <AlertDialogCancel>{{ t('keepChanges') }}</AlertDialogCancel>
        <Button @click="confirm">{{ t('confirmReset') }}</Button>
      </AlertDialogFooter>
    </AlertDialogContent>
  </AlertDialog>
</template>
