import { describe, expect, it } from 'vitest';
import GoToPageDialog from '../../src/ui/panels/GoToPageDialog.vue';
import { autoUnmount, mountUi, settle } from './harness';

autoUnmount();

function field(): HTMLInputElement {
  return document.querySelector<HTMLInputElement>('#gp-page')!;
}

function type(value: string): void {
  field().value = value;
  field().dispatchEvent(new Event('input'));
}

describe('GoToPageDialog', () => {
  it('Enter שולח את מספר העמוד', async () => {
    const { wrapper } = mountUi(GoToPageDialog, { props: { isOpen: true, totalPages: 12 } });
    await settle();
    expect(document.activeElement).toBe(field());

    type('7');
    await settle();
    field().dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true }));

    expect(wrapper.emitted('submit')).toEqual([[7]]);
  });

  it('קלט שאינו מספר נועל את „עבור” ומסביר', async () => {
    mountUi(GoToPageDialog, { props: { isOpen: true, totalPages: 12 } });
    await settle();
    type('אבג');
    await settle();

    expect(document.querySelector<HTMLButtonElement>('.gp-btn-primary')!.disabled).toBe(true);
    expect(document.querySelector('.gp-error')).not.toBeNull();
  });
});
