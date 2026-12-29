/** החלת סגנון תורני על הפסקה שבסמן, עם יצירתו במסמך בפעם הראשונה. */
import { computed, inject, shallowRef } from 'vue';
import { COMMAND_REPORTER, STATUS_NOTIFIER, STYLE_DOCUMENT } from './keys';
import { useCommand } from './useCommand';
import { ACTIVE_SUPERDOC } from '../engine/document-api';
import { ensureNamedStyle } from '../engine/named-style';
import { stylePayload } from '../engine/payloads';
import { TORAH_STYLES, type TorahStyleKey } from '../engine/torah-styles';

export function useTorahStyles() {
  const handle = inject(STYLE_DOCUMENT, null);
  const superdoc = inject(ACTIVE_SUPERDOC, () => shallowRef(null), true);
  const report = inject(COMMAND_REPORTER, () => {});
  const notify = inject(STATUS_NOTIFIER, () => {});
  const styleCmd = useCommand('linked-style');
  const busy = shallowRef(false);

  /** בלי סמן במסמך `linked-style` נכשלת, ולכן זה גם התנאי ליצירה. */
  const enabled = computed(
    () => handle !== null && superdoc.value !== null && styleCmd.enabled.value && !busy.value,
  );

  async function apply(key: TorahStyleKey): Promise<void> {
    const origin = superdoc.value;
    if (!handle || !origin || !enabled.value) return;
    const selection = handle.selectionKey();
    if (selection === null) return;
    const definition = TORAH_STYLES[key];
    busy.value = true;
    try {
      const outcome = await ensureNamedStyle(
        {
          doc: (origin as { activeEditor?: { doc?: unknown } | null }).activeEditor?.doc,
          readStyles: () => handle.readStyles(),
          applyEdit: (edit, options) => handle.applyEdit(edit, options),
          isCurrent: () => superdoc.value === origin && handle.selectionKey() === selection,
        },
        definition,
        { applyToSelection: true },
      );
      if (superdoc.value !== origin) return;
      if (outcome.ok && !outcome.created) {
        if (handle.selectionKey() === selection) await styleCmd.run(stylePayload(outcome.styleId));
        return;
      }
      report(outcome.ok ? { ok: true } : outcome, 'torah-style');
      if (outcome.ok) notify(`הסגנון „${definition.name}” נוסף למסמך והוחל על הפסקה`);
    } finally {
      busy.value = false;
    }
  }

  return { enabled, busy, apply };
}
