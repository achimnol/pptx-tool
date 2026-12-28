import {cleanup, render, screen, waitFor} from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import {describe, expect, it, vi} from 'vitest';

import {App} from './App';
import {baseRoutes, mockFetch, PRESETS, THEME, type MockRoute} from './test/fixtures';
import {FONT_DOWNLOADS} from './theme-editor/fontDownloads';

function renderApp(routes: MockRoute[] = []) {
  const {fetchMock, requests} = mockFetch([...baseRoutes(), ...routes]);
  vi.stubGlobal('fetch', fetchMock);
  vi.stubGlobal(
    'URL',
    Object.assign(URL, {createObjectURL: vi.fn(() => 'blob:x'), revokeObjectURL: vi.fn()}),
  );
  render(<App />);
  return {requests};
}

function getFileInput(accept: string): HTMLInputElement {
  // FileInput labels both its hidden native input and its trigger button.
  return document.querySelector(`input[type="file"][accept^="${accept}"]`)!;
}

async function waitForEditor() {
  return await screen.findByRole('textbox', {name: /Heading · Latin/});
}

/** Whether the element is in a shown popover, as tracked by the stubs in test/setup.ts. */
const isPopoverOpen = (element: HTMLElement | null) =>
  element?.closest('[popover]')?.hasAttribute('data-popover-open') ?? false;

describe('App', () => {
  it('fills the theme editor with the default preset', async () => {
    renderApp();
    expect(await waitForEditor()).toHaveValue('Major Sans');
    expect(screen.getByRole('textbox', {name: /Monospace · Hangul/})).toHaveValue('모노');
  });

  it('places the theme editor before the operations panel', async () => {
    renderApp();
    await waitForEditor();
    const theme = screen.getByRole('heading', {name: 'Theme'});
    const operations = screen.getByRole('heading', {name: 'Operations'});
    expect(
      theme.compareDocumentPosition(operations) & Node.DOCUMENT_POSITION_FOLLOWING,
    ).toBeTruthy();
    // The tabs only switch the operations panel, so they live in the same column.
    const column = operations.closest('.app-columns > *');
    expect(theme.closest('.app-columns > *')?.previousElementSibling).toBeNull();
    expect(column).toContainElement(screen.getByRole('tablist'));
    expect(document.querySelector('.app-content')).toContainElement(theme);
  });

  it('copies the Office theme fonts path', async () => {
    const writeText = vi.fn(() => Promise.resolve());
    vi.spyOn(navigator, 'clipboard', 'get').mockReturnValue({writeText} as unknown as Clipboard);
    renderApp();
    await waitForEditor();
    await userEvent.click(screen.getByRole('tab', {name: 'Export office font theme'}));
    await userEvent.click(screen.getByRole('button', {name: 'Copy the Windows path'}));
    expect(writeText).toHaveBeenCalledWith(
      '%APPDATA%\\Microsoft\\Templates\\Document Themes\\Theme Fonts',
    );
    expect(
      await screen.findByRole('button', {name: 'Copied the Windows path'}),
    ).toBeInTheDocument();
    // The checkmark reverts to the copy icon shortly afterwards.
    expect(
      await screen.findByRole('button', {name: 'Copy the Windows path'}, {timeout: 3000}),
    ).toBeInTheDocument();
  });

  it('copies the Office theme fonts path without the async clipboard API', async () => {
    vi.spyOn(navigator, 'clipboard', 'get').mockReturnValue(undefined as unknown as Clipboard);
    const copied: string[] = [];
    Object.defineProperty(document, 'execCommand', {
      value: vi.fn((command: string) => {
        if (command === 'copy') copied.push((document.activeElement as HTMLTextAreaElement).value);
        return true;
      }),
      configurable: true,
    });
    renderApp();
    await waitForEditor();
    await userEvent.click(screen.getByRole('tab', {name: 'Export office font theme'}));
    await userEvent.click(screen.getByRole('button', {name: 'Copy the macOS path'}));
    expect(copied).toEqual([
      '~/Library/Group Containers/UBF8T346G9.Office/User Content.localized/Themes.localized/Theme Fonts',
    ]);
    expect(await screen.findByRole('button', {name: 'Copied the macOS path'})).toBeInTheDocument();
  });

  it('links to the official font download pages', async () => {
    renderApp();
    await waitForEditor();
    await userEvent.click(screen.getByRole('button', {name: 'Where to download the fonts?'}));
    for (const {name, href} of FONT_DOWNLOADS) {
      const link = await screen.findByRole('link', {
        name: new RegExp(`^${name}\\W+opens in new tab`),
      });
      expect(link).toHaveAttribute('href', href);
      expect(link).toHaveAttribute('target', '_blank');
      expect(link).toHaveAttribute('rel', expect.stringContaining('noopener'));
    }
    expect(screen.getAllByRole('link', {name: /opens in new tab/})).toHaveLength(
      FONT_DOWNLOADS.length,
    );
  });

  it('marks an edited preset as modified', async () => {
    renderApp();
    const input = await waitForEditor();
    await userEvent.type(input, ' X');
    expect(input).toHaveValue('Major Sans X');
    expect(screen.getAllByText('Pretendard (modified)')[0]).toBeInTheDocument();
  });

  it('disables the monospace fonts while preserving them', async () => {
    renderApp();
    await waitForEditor();
    const mono = screen.getByRole('textbox', {name: /Monospace · Latin/});
    expect(mono).toBeEnabled();
    await userEvent.click(screen.getByRole('switch', {name: /Preserve monospace fonts/}));
    expect(mono).toHaveAttribute('aria-disabled', 'true');
  });

  it('flags empty font names', async () => {
    renderApp();
    const input = await waitForEditor();
    await userEvent.clear(input);
    await waitFor(() => expect(input).toHaveAttribute('aria-invalid', 'true'));
    expect(screen.getByRole('button', {name: 'Fix fonts'})).toHaveAttribute(
      'aria-disabled',
      'true',
    );
  });

  it('shows the upload size limit', async () => {
    renderApp();
    await waitForEditor();
    expect(
      await screen.findByText('Drop a .pptx file here or choose one. The size limit is 1.0 MiB.'),
    ).toBeInTheDocument();
    await userEvent.upload(getFileInput('.pptx'), new File(['PK'], 'deck.pptx'));
    expect(screen.getByText('deck.pptx (2 B). The size limit is 1.0 MiB.')).toBeInTheDocument();
  });

  it('fixes the fonts of a presentation', async () => {
    const {requests} = renderApp([
      {
        method: 'POST',
        path: '/api/fix-font',
        body: {
          filename: 'deck-fixed.pptx',
          log: 'Current font scheme\n',
          downloadUrl: '/api/fix-font/abc',
        },
      },
    ]);
    const clicked: HTMLAnchorElement[] = [];
    vi.spyOn(HTMLAnchorElement.prototype, 'click').mockImplementation(function (
      this: HTMLAnchorElement,
    ) {
      clicked.push(this);
    });
    await waitForEditor();
    const file = new File(['PK'], 'deck.pptx');
    await userEvent.upload(getFileInput('.pptx'), file);
    const outputName = screen.getByRole('textbox', {name: /Output file name/});
    expect(outputName).toHaveValue('deck-fixed.pptx');
    await userEvent.clear(outputName);
    await userEvent.type(outputName, '발표 최종');
    await userEvent.click(screen.getByRole('button', {name: 'Fix fonts'}));
    await waitFor(() => expect(clicked).toHaveLength(1));
    // The browser downloads the file from the server by itself, without holding it in a blob.
    expect(clicked[0]!.getAttribute('href')).toBe(
      `/api/fix-font/abc?filename=${encodeURIComponent('발표 최종.pptx')}`,
    );
    expect(clicked[0]!.download).toBe('발표 최종.pptx');
    expect(URL.createObjectURL).not.toHaveBeenCalled();
    const request = requests.find((r) => r.path === '/api/fix-font')!;
    const form = request.body as FormData;
    expect((form.get('file') as File).name).toBe('deck.pptx');
    expect(JSON.parse(form.get('theme') as string)).toEqual(THEME);
    // The log opens in a bottom panel only when requested.
    const logButton = await screen.findByRole('button', {name: 'Processing log'});
    const isLogShown = () => isPopoverOpen(screen.queryByText('Current font scheme'));
    expect(isLogShown()).toBe(false);
    await userEvent.click(logButton);
    expect(logButton).toHaveAttribute('aria-expanded', 'true');
    await waitFor(() => expect(isLogShown()).toBe(true));
    // happy-dom regards the dialog shown as a popover as hidden.
    await userEvent.click(
      screen.getByRole('button', {name: 'Close the processing log', hidden: true}),
    );
    expect(logButton).toHaveAttribute('aria-expanded', 'false');
    await waitFor(() => expect(isLogShown()).toBe(false));
    // The button toggles the panel as well.
    await userEvent.click(logButton);
    await waitFor(() => expect(isLogShown()).toBe(true));
    await userEvent.click(logButton);
    await waitFor(() => expect(isLogShown()).toBe(false));
  });

  it('shows the server errors', async () => {
    renderApp([
      {
        method: 'POST',
        path: '/api/fix-font',
        status: 400,
        body: {
          status_code: 400,
          detail: 'Not a valid pptx file: File is not a zip file',
        },
      },
    ]);
    await waitForEditor();
    await userEvent.upload(getFileInput('.pptx'), new File(['x'], 'deck.pptx'));
    await userEvent.click(screen.getByRole('button', {name: 'Fix fonts'}));
    expect(await screen.findByText('Failed to fix the fonts')).toBeInTheDocument();
    expect(screen.getByText('Not a valid pptx file: File is not a zip file')).toBeInTheDocument();
  });

  it('shows the processing log up to a processing failure', async () => {
    renderApp([
      {
        method: 'POST',
        path: '/api/fix-font',
        status: 422,
        body: {
          status_code: 422,
          detail: 'Failed to process the presentation: boom',
          extra: {log: 'Current font scheme\nValueError: boom\n'},
        },
      },
    ]);
    await waitForEditor();
    await userEvent.upload(getFileInput('.pptx'), new File(['PK'], 'deck.pptx'));
    await userEvent.click(screen.getByRole('button', {name: 'Fix fonts'}));
    expect(await screen.findByText('Failed to fix the fonts')).toBeInTheDocument();
    await userEvent.click(screen.getByRole('button', {name: 'Processing log'}));
    await waitFor(() => expect(isPopoverOpen(screen.getByText(/ValueError: boom/))).toBe(true));
  });

  it('reports a server connection failure', async () => {
    vi.stubGlobal('fetch', () => Promise.reject(new TypeError('Failed to fetch')));
    render(<App />);
    expect(await screen.findByText('Failed to connect to the server')).toBeInTheDocument();
  });
});

describe('Stored choices', () => {
  const store = (key: string, value: unknown) =>
    localStorage.setItem(`pptx-tool:v1:${key}`, JSON.stringify(value));

  it('restores the theme, the tab and the font theme name of the previous visit', async () => {
    renderApp();
    await userEvent.type(await waitForEditor(), ' X');
    await userEvent.click(screen.getByRole('tab', {name: 'Export office font theme'}));
    await userEvent.type(screen.getByRole('textbox', {name: /Font theme name/}), 'My Theme');
    cleanup();

    renderApp();
    expect(await waitForEditor()).toHaveValue('Major Sans X');
    expect(screen.getByRole('tab', {name: 'Export office font theme'})).toHaveAttribute(
      'aria-selected',
      'true',
    );
    expect(screen.getByRole('textbox', {name: /Font theme name/})).toHaveValue('My Theme');
  });

  it('restores the chosen preset', async () => {
    store('themeEditor', {presetId: 'office', theme: PRESETS[1]!.theme});
    renderApp();
    expect(await screen.findByRole('textbox', {name: /Heading · Latin/})).toHaveValue(
      'Aptos Display',
    );
    expect(screen.queryByText('Imported theme')).not.toBeInTheDocument();
  });

  it('keeps the theme of a preset that is no longer bundled as an imported one', async () => {
    const theme = {...THEME, majorFont: {...THEME.majorFont, latin: 'Old Sans'}};
    store('themeEditor', {presetId: 'removed', theme});
    renderApp();
    expect(await waitForEditor()).toHaveValue('Old Sans');
    expect(screen.getAllByText('Imported theme')[0]).toBeInTheDocument();
  });

  it.each([
    ['an invalid theme', JSON.stringify({presetId: 'office', theme: {majorFont: {}}})],
    ['malformed JSON', '{'],
  ])('ignores invalid stored values with %s', async (_, storedEditorState) => {
    localStorage.setItem('pptx-tool:v1:themeEditor', storedEditorState);
    store('tab', 'unknown');
    store('fontThemeName', 42);
    renderApp();
    expect(await waitForEditor()).toHaveValue('Major Sans');
    expect(screen.getByRole('tab', {name: 'Fix fonts'})).toHaveAttribute('aria-selected', 'true');
    await userEvent.click(screen.getByRole('tab', {name: 'Export office font theme'}));
    expect(screen.getByRole('textbox', {name: /Font theme name/})).toHaveValue('');
  });
});

describe('App tabs', () => {
  it('keeps the edited theme when switching tabs', async () => {
    renderApp();
    const input = await waitForEditor();
    await userEvent.type(input, ' X');
    await userEvent.click(screen.getByRole('tab', {name: 'Export office font theme'}));
    expect(await screen.findByRole('textbox', {name: /Font theme name/})).toBeInTheDocument();
    expect(screen.getByRole('textbox', {name: /Heading · Latin/})).toHaveValue('Major Sans X');
  });

  it('keeps the chosen presentation when switching tabs', async () => {
    renderApp();
    await waitForEditor();
    await userEvent.upload(getFileInput('.pptx'), new File(['PK'], 'deck.pptx'));
    await userEvent.click(screen.getByRole('tab', {name: 'Export office font theme'}));
    await userEvent.click(screen.getByRole('tab', {name: 'Fix fonts'}));
    expect(screen.getByRole('textbox', {name: /Output file name/})).toHaveValue('deck-fixed.pptx');
  });

  it('imports and exports theme JSON files', async () => {
    renderApp();
    await waitForEditor();
    const imported = {...THEME, majorFont: {...THEME.majorFont, latin: 'Imported Sans'}};
    await userEvent.upload(
      getFileInput('.json'),
      new File([JSON.stringify(imported)], 'custom.json', {type: 'application/json'}),
    );
    expect(await screen.findByRole('textbox', {name: /Heading · Latin/})).toHaveValue(
      'Imported Sans',
    );
    expect(screen.getAllByText('Imported theme')[0]).toBeInTheDocument();

    await userEvent.click(screen.getByRole('button', {name: 'Export theme JSON'}));
    const blob = vi.mocked(URL.createObjectURL).mock.calls.at(-1)![0] as Blob;
    expect(JSON.parse(await blob.text())).toEqual(imported);
  });

  it('reports invalid theme JSON files', async () => {
    renderApp();
    await waitForEditor();
    await userEvent.upload(
      getFileInput('.json'),
      new File(['{"majorFont": {}}'], 'broken.json', {type: 'application/json'}),
    );
    expect(
      (await screen.findAllByText(/majorFont.latin: must be a non-empty string/))[0],
    ).toBeInTheDocument();
    expect(screen.getByRole('textbox', {name: /Heading · Latin/})).toHaveValue('Major Sans');
  });
});
