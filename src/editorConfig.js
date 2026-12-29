/**
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-or-later
 */

import { generateOcsUrl } from '@nextcloud/router'

/**
 * The OCS URL of the editor config for a file.
 *
 * @param {object} ctx what the page knows about the file before the config is loaded
 * @param {string|number} [ctx.fileId] file id
 * @param {string} [ctx.filePath] path in the user's files
 * @param {string} [ctx.shareToken] public share token
 * @param {string} [ctx.directToken] direct editing token of a mobile app
 * @param {string} [ctx.template] set for a template
 * @param {string|null} [ctx.guestName] name of a guest on a public share, as stored in localStorage
 * @param {string} [ctx.anchor] position to open, from an action link
 * @param {boolean} [ctx.inframe] the editor runs inside another page: close button and sharing data
 * @param {boolean} [ctx.inviewer] the editor runs inside the Viewer
 * @param {boolean} [ctx.desktop] the desktop app opens it
 * @return {string}
 */
export function getConfigUrl(ctx) {
	let configUrl = generateOcsUrl('apps/eurooffice/api/v1/config/') + (ctx.fileId || 0)

	const params = []
	if (ctx.filePath) {
		params.push('filePath=' + encodeURIComponent(ctx.filePath))
	}
	if (ctx.shareToken) {
		params.push('shareToken=' + encodeURIComponent(ctx.shareToken))
	}
	if (ctx.directToken) {
		params.push('directToken=' + encodeURIComponent(ctx.directToken))
	}
	if (ctx.template) {
		params.push('template=true')
	}
	if (ctx.guestName && ctx.guestName !== 'null') {
		params.push('guestName=' + encodeURIComponent(ctx.guestName))
	}
	if (ctx.anchor) {
		params.push('anchor=' + encodeURIComponent(ctx.anchor))
	}

	if (ctx.inframe || ctx.directToken) {
		params.push('inframe=true')
	}

	if (ctx.inviewer) {
		params.push('inviewer=true')
	}

	if (ctx.desktop) {
		params.push('desktop=true')
	}
	if (params.length) {
		configUrl += '?' + params.join('&')
	}

	return configUrl
}
