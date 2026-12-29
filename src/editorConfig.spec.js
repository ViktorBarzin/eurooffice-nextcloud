/**
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-or-later
 */
import { describe, expect, it } from 'vitest'
import { actionLinkUrl, getConfigUrl } from './editorConfig.js'

describe('getConfigUrl', () => {
	const url = (ctx) => new URL(getConfigUrl(ctx), 'https://cloud.example')

	it('has no query for a plain file', () => {
		const u = url({ fileId: '7' })
		expect(u.pathname).toMatch(/\/ocs\/v2\.php\/apps\/eurooffice\/api\/v1\/config\/7$/)
		expect(u.search).toBe('')
	})

	it('asks for file 0 when only a token is known', () => {
		expect(url({ shareToken: 'tok' }).pathname).toMatch(/\/config\/0$/)
	})

	it('passes every known field, encoded', () => {
		const u = url({
			fileId: '42',
			filePath: '/Docs/a b&c.docx',
			shareToken: 'tok',
			template: '1',
			guestName: 'Ann Lee',
			anchor: '{"a":1}',
			inframe: true,
			inviewer: true,
			desktop: true,
		})
		expect(Object.fromEntries(u.searchParams)).toEqual({
			filePath: '/Docs/a b&c.docx',
			shareToken: 'tok',
			template: 'true',
			guestName: 'Ann Lee',
			anchor: '{"a":1}',
			inframe: 'true',
			inviewer: 'true',
			desktop: 'true',
		})
	})

	it('asks for the inframe config for direct editing', () => {
		const u = url({ fileId: '1', directToken: 'd' })
		expect(u.searchParams.get('directToken')).toBe('d')
		expect(u.searchParams.get('inframe')).toBe('true')
	})

	it('skips a guest name that localStorage stored as the string null', () => {
		expect(url({ fileId: '1', guestName: 'null' }).searchParams.has('guestName')).toBe(false)
		expect(url({ fileId: '1', guestName: null }).searchParams.has('guestName')).toBe(false)
	})
})

describe('actionLinkUrl', () => {
	it('links to the editor page of the file with the anchor', () => {
		const link = new URL(actionLinkUrl('42', '/Docs/a b.docx', { action: { type: 'comment', data: 'c1' } }))
		expect(link.origin).toBe(window.location.origin)
		expect(link.pathname).toMatch(/\/apps\/eurooffice\/42$/)
		expect(link.searchParams.get('filePath')).toBe('/Docs/a b.docx')
		expect(JSON.parse(link.searchParams.get('anchor'))).toEqual({ action: { type: 'comment', data: 'c1' } })
	})

	it('has no anchor when the editor sent none', () => {
		expect(new URL(actionLinkUrl('42', '/a.docx', undefined)).searchParams.has('anchor')).toBe(false)
	})
})
