/**
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-or-later
 */

import { expect, test } from '../support/fixtures.mjs'

const SAMPLE_DOCX = 'assets/document-templates/sample/sample.docx'
// The document server's editor frame, made by DocsAPI.DocEditor
const EDITOR_FRAME = 'iframe[name="frameEditor"]'

test.describe('Document opened from Files', () => {
	test.beforeEach(async ({ upload }) => {
		await upload(SAMPLE_DOCX, 'sample.docx')
	})

	test('loads in the Files page and closes on browser back', async ({ page }) => {
		await page.goto('apps/files/')
		const filesTitle = await page.title()
		await page.locator('[data-cy-files-list-row-name="sample.docx"] .files-list__row-name-link').click()

		// The page count is only known once the document server loaded the file.
		const editor = page.frameLocator(`.eurooffice-iframe-container > ${EDITOR_FRAME}`)
		await expect(editor.locator('#label-pages')).toHaveText(/^Page 1 of \d+$/, { timeout: 60_000 })
		// No editor page in a frame between the Files page and the document server
		expect(page.frames().filter((frame) => frame.url().includes('/apps/eurooffice/'))).toEqual([])
		await expect(page).toHaveURL(/openfile=true/)
		await expect(page).toHaveTitle(/^sample\.docx/)

		await page.goBack()

		await expect(page.locator('.eurooffice-iframe-container')).toHaveCount(0)
		await expect(page.locator('[data-cy-files-list-row-name="sample.docx"]')).toBeVisible()
		await expect(page).not.toHaveURL(/openfile/)
		await expect(page).toHaveTitle(filesTitle)
	})
})
