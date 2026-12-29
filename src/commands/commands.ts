import { convertPageMarkdownInPlace } from '../services/oneNoteService';

async function convertActiveOutlineMarkdown(
  event: Office.AddinCommands.Event
): Promise<void> {
  try {
    const result = await convertPageMarkdownInPlace({
      scope: 'auto',
      applyNativeStyling: true,
    });
    console.info('OneDown Convert MD:', result.message);
  } catch (error) {
    console.error('OneDown Convert MD failed:', error);
  } finally {
    event.completed();
  }
}

Office.onReady(() => {
  if (typeof Office !== 'undefined' && Office.actions?.associate) {
    Office.actions.associate(
      'convertActiveOutlineMarkdown',
      convertActiveOutlineMarkdown
    );
  }
});

// Expose globally for older Add-in Commands runtimes
(window as unknown as Record<string, unknown>).convertActiveOutlineMarkdown =
  convertActiveOutlineMarkdown;
