<template>
  <Teleport to="body">
    <div
      v-if="isOpen"
      class="gotopage-dialog"
      :style="dragStyle"
      role="dialog"
      aria-modal="true"
      :aria-label="DIALOG_TITLE"
      tabindex="-1"
      @keydown.esc.stop="$emit('close')"
      @keydown.enter="onDialogEnter"
    >
      <div
        class="gp-header dialog-drag-handle"
        @pointerdown="startDialogDrag"
      >
        <span class="gp-title">{{ DIALOG_TITLE }}</span>
        <button
          type="button"
          class="gp-close-btn"
          data-tip-title="סגור"
          data-tip-shortcut="Esc"
          aria-label="סגור את המעבר לעמוד"
          @click="$emit('close')"
        >
          ✕
        </button>
      </div>

      <div class="gp-body">
        <div class="gp-row">
          <label
            for="gp-page"
            class="gp-label"
          >מספר עמוד:</label>
          <input
            id="gp-page"
            ref="fieldRef"
            v-model="text"
            class="gp-number"
            type="text"
            inputmode="numeric"
            autocomplete="off"
          >
        </div>
        <p
          v-if="text.trim() !== '' && page === null"
          class="gp-error"
          role="alert"
        >
          יש להקליד מספר עמוד, מ-1 ומעלה.
        </p>
        <p class="gp-note">
          במסמך {{ totalPages === 1 ? 'עמוד אחד' : `${totalPages} עמודים` }}.
        </p>
      </div>

      <div class="gp-footer">
        <button
          type="button"
          class="gp-btn gp-btn-primary"
          data-default-action
          :disabled="page === null"
          @pointerdown.prevent
          @click="onSubmit"
        >
          עבור
        </button>
        <button
          type="button"
          class="gp-btn"
          @pointerdown.prevent
          @click="$emit('close')"
        >
          ביטול
        </button>
      </div>
    </div>
  </Teleport>
</template>

<script setup lang="ts">
/** „מעבר אל” של Word, לעמוד בלבד. מציג בלבד: הגלילה ב-engine/go-to-page.ts. */
import { computed, nextTick, ref, watch } from 'vue';
import { parsePageNumber } from '../../engine/go-to-page';
import { useDialogDrag } from '../../composables/dialog-drag';
import { useDialogDefaultAction } from '../../composables/dialog-default-action';

const { dragStyle, startDialogDrag } = useDialogDrag();
const { onDialogEnter } = useDialogDefaultAction();

const props = withDefaults(defineProps<{ isOpen?: boolean; totalPages?: number }>(), {
  isOpen: false,
  totalPages: 1,
});

const emit = defineEmits<{
  (e: 'close'): void;
  (e: 'submit', page: number): void;
}>();

const DIALOG_TITLE = 'מעבר לעמוד';

const text = ref('');
const fieldRef = ref<HTMLInputElement | null>(null);
const page = computed(() => parsePageNumber(text.value, props.totalPages));

watch(
  () => props.isOpen,
  (open) => {
    if (!open) return;
    text.value = '';
    void nextTick(() => fieldRef.value?.focus());
  },
  { immediate: true },
);

function onSubmit(): void {
  if (page.value !== null) emit('submit', page.value);
}
</script>

<style scoped>
.gotopage-dialog {
  position: fixed;
  top: 140px;
  inset-inline-start: 40px;
  z-index: 2000;
  background: var(--color-surface);
  border: 1px solid var(--color-outline);
  border-radius: var(--radius-sm);
  box-shadow: 0 8px 24px rgba(0, 0, 0, 0.16);
  width: 280px;
  max-width: calc(100% - 48px);
  font-family: var(--font-main);
  user-select: none;
}

.gp-header {
  display: flex;
  align-items: center;
  justify-content: space-between;
  border-block-end: 1px solid var(--color-outline-variant);
  padding: 6px 8px 6px 12px;
  background: var(--color-surface-container-high);
  border-radius: var(--radius-sm) var(--radius-sm) 0 0;
}

.gp-title {
  font-size: 12px;
  font-weight: 600;
  color: var(--color-on-surface);
}

.gp-close-btn {
  background: none;
  border: none;
  font-size: 14px;
  color: var(--color-on-surface-variant);
  cursor: pointer;
  padding: 4px 6px;
  border-radius: var(--radius-xs);
}

.gp-close-btn:hover {
  background: var(--word-btn-hover);
  color: var(--color-error);
}

.gp-body {
  padding: 12px;
  display: flex;
  flex-direction: column;
  gap: 8px;
}

.gp-row {
  display: flex;
  align-items: center;
  gap: 8px;
}

.gp-label {
  font-size: 11px;
  color: var(--color-on-surface);
  flex-shrink: 0;
}

.gp-number {
  padding: 4px 8px;
  border: 1px solid var(--color-outline-variant);
  border-radius: var(--radius-xs);
  background: var(--color-surface);
  color: var(--color-on-surface);
  font-family: var(--font-main);
  font-size: 12px;
  outline: none;
  width: 90px;
}

.gp-number:focus {
  border-color: var(--word-blue);
  box-shadow: 0 0 0 1px var(--word-blue);
}

.gp-note {
  margin: 0;
  font-size: 11px;
  line-height: 1.4;
  color: var(--color-on-surface-variant);
}

.gp-error {
  margin: 0;
  font-size: 11px;
  line-height: 1.4;
  color: var(--color-error);
}

.gp-footer {
  display: flex;
  align-items: center;
  justify-content: flex-end;
  gap: 6px;
  padding: 8px 12px;
  border-block-start: 1px solid var(--color-outline-variant);
  background: var(--color-surface-container-high);
  border-radius: 0 0 var(--radius-sm) var(--radius-sm);
}

.gp-btn {
  padding: 4px 10px;
  font-size: 11px;
  font-family: var(--font-main);
  border: 1px solid var(--color-outline-variant);
  border-radius: var(--radius-xs);
  background: var(--color-surface);
  color: var(--color-on-surface);
  cursor: pointer;
  transition: all 0.08s;
}

.gp-btn:hover:not(:disabled) {
  background: var(--word-btn-hover);
  border-color: var(--word-blue);
}

/* הטקסט על הכפתור הממולא הוא `--color-on-primary` ולא לבן קבוע — ראו
   ההסבר ב-LinkDialog.vue. */
.gp-btn-primary {
  background: var(--word-blue);
  color: var(--color-on-primary);
  border-color: var(--word-blue);
}

.gp-btn-primary:hover:not(:disabled) {
  background: var(--word-blue-dark);
}

.gp-btn:disabled {
  opacity: 0.4;
  cursor: default;
}
</style>
