/**
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-or-later
 */
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import axios from '@nextcloud/axios'
import { startEditor } from './editorCore.js'

vi.mock('@nextcloud/axios', () => ({ default: { get: vi.fn(), post: vi.fn(), put: vi.fn() } }))
vi.mock('./smartpicker.js', () => ({
	describeRegistry: () => ({}),
	handleSmartPickerRequest: vi.fn(),
	hasProviderRegistry: () => false,
	listProviders: () => [],
}))

const config = {
	documentServerUrl: 'https://ds.example/',
	document: { key: 'key1', title: 'report.docx' },
	documentType: 'word',
	editorConfig: {},
	_files_sharing: true,
}

let docEditors
let parentPost

/**
 * Start an editor and run the document server's api.js, which jsdom does not load
 *
 * @param {string} host where the editor runs
 * @param {object} options options of startEditor
 * @return {Promise<object>} the editor state object and the created DocEditor
 */
async function start(host, options = {}) {
	const E = { AppName: 'eurooffice' }
	startEditor(E, { fileId: '42', filePath: '/Docs/report.docx', inframe: true }, host, {
		placeholderId: 'placeholder',
		...options,
	})
	await vi.waitFor(() => expect(document.querySelector('script[src*="api.js"]')).not.toBeNull())
	document.querySelector('script[src*="api.js"]').onload()
	return { E, editor: docEditors.at(-1) }
}

beforeEach(() => {
	document.head.innerHTML = '<link rel="icon" href="/favicon.ico"><meta name="viewport" content="">'
	document.body.innerHTML = '<div id="placeholder"></div>'
	document.title = 'Files - Nextcloud'

	docEditors = []
	globalThis.DocsAPI = {
		DocEditor: Object.assign(function(id, editorConfig) {
			this.id = id
			this.config = editorConfig
			this.destroyEditor = vi.fn()
			this.setActionLink = vi.fn()
			this.refreshHistory = vi.fn()
			docEditors.push(this)
		}, { version: () => '9.4.0' }),
	}
	globalThis.OC = {
		getCurrentUser: () => ({ uid: 'alice' }),
		requestToken: 'token',
		theme: { title: 'Nextcloud' },
		filePath: (app, type, file) => `/apps/${app}/${type}/${file}`,
		generateUrl: (url) => '/index.php' + url,
		dialogs: { filepicker: vi.fn(), FILEPICKER_TYPE_CHOOSE: 1 },
	}
	globalThis.OCP = { Toast: { success: vi.fn(), error: vi.fn() } }
	globalThis.OCA = {
		Eurooffice: {
			context: { fileName: 'report.docx', dir: '/Docs' },
			CloseEditor: vi.fn(),
			OpenShareDialog: vi.fn(),
			RefreshVersionsDialog: vi.fn(),
		},
	}
	globalThis.t = (app, text) => text
	parentPost = vi.spyOn(window.parent, 'postMessage').mockImplementation(() => {})
	axios.get.mockResolvedValue({ data: structuredClone(config) })
})

afterEach(() => {
	window.dispatchEvent(new PopStateEvent('popstate'))
	vi.clearAllMocks()
	vi.restoreAllMocks()
})

describe('startEditor in the Files page', () => {
	it('starts the editor in the placeholder with the config the caller requested', async () => {
		const configRequest = Promise.resolve({ data: structuredClone(config) })
		const { editor } = await start('files', { configRequest })

		expect(axios.get).not.toHaveBeenCalled()
		expect(editor.id).toBe('placeholder')
		expect(editor.config.events.onRequestClose).toBeTypeOf('function')
		expect(editor.config.events.onRequestSharingSettings).toBeTypeOf('function')
		expect(document.title).toBe('report.docx - Nextcloud')
		expect(document.querySelector('link[rel="icon"]').getAttribute('href')).toBe('/apps/eurooffice/img/word.ico')
	})

	it('opens the pickers and the share sidebar in this page', async () => {
		const { editor } = await start('files')

		editor.config.events.onRequestSaveAs({ data: { title: 'copy.docx', url: 'https://ds.example/f' } })
		expect(OC.dialogs.filepicker).toHaveBeenCalledWith('Save as', expect.any(Function), false,
			'httpd/unix-directory', true, 1, '/Docs')
		editor.config.events.onRequestSharingSettings()
		expect(OCA.Eurooffice.OpenShareDialog).toHaveBeenCalled()
		expect(parentPost).not.toHaveBeenCalled()
	})

	it('closes itself and gives the page back its title and favicon', async () => {
		const { E, editor } = await start('files')

		editor.config.events.onRequestClose()

		expect(editor.destroyEditor).toHaveBeenCalled()
		expect(E.docEditor).toBeNull()
		expect(OCA.Eurooffice.CloseEditor).toHaveBeenCalledOnce()
		expect(document.title).toBe('Files - Nextcloud')
		expect(document.querySelector('link[rel="icon"]').getAttribute('href')).toBe('/favicon.ico')
	})

	it('closes on browser back, once', async () => {
		const { editor } = await start('files')

		window.dispatchEvent(new PopStateEvent('popstate'))
		window.dispatchEvent(new PopStateEvent('popstate'))

		expect(editor.destroyEditor).toHaveBeenCalledOnce()
		expect(OCA.Eurooffice.CloseEditor).toHaveBeenCalledOnce()
	})

	it('does not start an editor that was closed while api.js loaded', async () => {
		const E = { AppName: 'eurooffice' }
		startEditor(E, { fileId: '42', inframe: true }, 'files', { placeholderId: 'placeholder' })
		await vi.waitFor(() => expect(document.querySelector('script[src*="api.js"]')).not.toBeNull())

		window.dispatchEvent(new PopStateEvent('popstate'))
		document.querySelector('script[src*="api.js"]').onload()

		expect(docEditors).toHaveLength(0)
		expect(document.title).toBe('Files - Nextcloud')
	})

	it('starts again in place when the version history closes', async () => {
		const { editor } = await start('files')
		axios.get.mockClear()
		document.head.querySelectorAll('script').forEach((script) => script.remove())

		editor.config.events.onRequestHistoryClose()
		await vi.waitFor(() => expect(document.querySelector('script[src*="api.js"]')).not.toBeNull())
		document.querySelector('script[src*="api.js"]').onload()

		expect(editor.destroyEditor).toHaveBeenCalled()
		expect(axios.get).toHaveBeenCalledWith(expect.stringContaining('/config/42?filePath='))
		expect(docEditors).toHaveLength(2)
		expect(docEditors[1].id).toBe('placeholder')
	})

	it('keeps sharing and the Smart Picker in this page when the Files page is in a frame', async () => {
		const outerPost = vi.fn()
		vi.spyOn(window, 'parent', 'get').mockReturnValue({ postMessage: outerPost })
		const E = { AppName: 'eurooffice' }
		startEditor(E, { fileId: '42', inframe: true }, 'files', { placeholderId: 'placeholder' })
		const pushProviders = vi.spyOn(E, 'pushSmartPickerProviders').mockImplementation(() => {})
		await vi.waitFor(() => expect(document.querySelector('script[src*="api.js"]')).not.toBeNull())
		document.querySelector('script[src*="api.js"]').onload()
		const editor = docEditors.at(-1)

		editor.config.events.onAppReady()
		editor.config.events.onRequestSmartPicker({ data: {} })

		expect(editor.config.events.onRequestSharingSettings).toBeTypeOf('function')
		expect(pushProviders).toHaveBeenCalledWith('app-ready', true)
		expect(outerPost).not.toHaveBeenCalled()
	})

	it('links to the editor page in action links', async () => {
		const { editor } = await start('files')

		editor.config.events.onMakeActionLink({ data: { action: { type: 'bookmark', data: 'b1' } } })

		const link = new URL(editor.setActionLink.mock.calls[0][0])
		expect(link.pathname).toMatch(/\/apps\/eurooffice\/42$/)
		expect(JSON.parse(link.searchParams.get('anchor'))).toEqual({ action: { type: 'bookmark', data: 'b1' } })
	})
})

describe('startEditor in a frame', () => {
	it('sends pickers and close to the outer page', async () => {
		const { editor } = await start('frame')

		editor.config.events.onRequestSaveAs({ data: { title: 'copy.docx', url: 'https://ds.example/f' } })
		editor.config.events.onRequestClose()

		expect(OC.dialogs.filepicker).not.toHaveBeenCalled()
		expect(parentPost).toHaveBeenCalledWith(expect.objectContaining({ method: 'editorRequestSaveAs' }), '*')
		expect(parentPost).toHaveBeenCalledWith({ method: 'editorRequestClose' }, '*')
		expect(OCA.Eurooffice.CloseEditor).not.toHaveBeenCalled()
	})
})
