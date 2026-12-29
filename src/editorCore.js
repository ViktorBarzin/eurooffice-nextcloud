/**
 *
 * (c) Copyright Ascensio System SIA 2026
 *
 * This program is a free software product.
 * You can redistribute it and/or modify it under the terms of the GNU Affero General Public License
 * (AGPL) version 3 as published by the Free Software Foundation.
 * In accordance with Section 7(a) of the GNU AGPL its Section 15 shall be amended to the effect
 * that Ascensio System SIA expressly excludes the warranty of non-infringement of any third-party rights.
 *
 * This program is distributed WITHOUT ANY WARRANTY;
 * without even the implied warranty of MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE.
 * For details, see the GNU AGPL at: http://www.gnu.org/licenses/agpl-3.0.html
 *
 * The interactive user interfaces in modified source and object code versions of the Program
 * must display Appropriate Legal Notices, as required under Section 5 of the GNU AGPL version 3.
 *
 * All the Product's GUI elements, including illustrations and icon sets, as well as technical
 * writing content are licensed under the terms of the Creative Commons Attribution-ShareAlike 4.0 International.
 * See the License terms at http://creativecommons.org/licenses/by-sa/4.0/legalcode
 *
 */

/* global DocsAPI */

import moment from '@nextcloud/moment'
import axios from '@nextcloud/axios'
import { describeRegistry, handleSmartPickerRequest, hasProviderRegistry, listProviders } from './smartpicker.js'
import { createUserActivityHandler } from './userActivity.js'
import { actionLinkUrl, getConfigUrl } from './editorConfig.js'

/**
 * Start the editor and wire its events.
 *
 * @param {object} E the object that holds the editor state and handlers. In the editor page
 *     it is OCA.Eurooffice, where listener.js in the outer page calls editorSaveAs and the
 *     other callbacks.
 * @param {object} ctx what the page knows about the file, see getConfigUrl in editorConfig.js
 * @param {'page'|'frame'|'files'} host where the editor runs: 'page' is the editor page on its
 *     own and direct editing; 'frame' is the editor page in a frame of another page (Files, the
 *     Viewer, a public share), which serves pickers, messages and close (listener.js); 'files'
 *     is the Files page itself (main.js), where the editor serves pickers and messages as on
 *     its own page, and closes itself
 * @param {object} options options
 * @param {string} options.placeholderId id of the element the editor frame replaces
 * @param {Promise|null} options.configRequest the config request, when the caller started it
 */
export function startEditor(E, ctx, host, { placeholderId = 'iframeEditor', configRequest = null } = {}) {
	const inFrame = host === 'frame'
	const inFiles = host === 'files'

	// In the Files page the editor session ends when it closes: it puts back the page's title
	// and favicon, and stops any open that is still loading.
	const faviconLink = () => document.querySelector('link[rel="icon"]')
	const titleBase = document.title
	const faviconBase = faviconLink()?.getAttribute('href')
	let closed = false

	const closeSession = function() {
		closed = true
		window.removeEventListener('popstate', onPopState)
		E.docEditor?.destroyEditor()
		E.docEditor = null
		document.title = titleBase
		if (faviconBase) {
			faviconLink()?.setAttribute('href', faviconBase)
		}
		OCA.Eurooffice.CloseEditor()
	}

	// Browser back closes the editor, as listener.js does for the frame. The Files page loads
	// listener.js only when sameTab is on, so the session listens itself.
	const onPopState = function() {
		if (!closed) {
			closeSession()
		}
	}

	if (inFiles) {
		window.addEventListener('popstate', onPopState)
	}

	E.InitEditor = function(configRequest = null) {
		E.fileId = ctx.fileId
		E.shareToken = ctx.shareToken
		E.directToken = ctx.directToken
		E.template = ctx.template
		E.inframe = !!ctx.inframe
		E.inviewer = !!ctx.inviewer
		E.filePath = ctx.filePath
		E.anchor = ctx.anchor
		E.currentWindow = window
		E.currentUser = OC.getCurrentUser()

		if (inFrame) {
			E.currentWindow = window.parent
			E.currentUser = E.currentWindow.OC.getCurrentUser()
		}

		if (!E.fileId && !E.shareToken && !E.directToken) {
			E.showMessage(t(E.AppName, 'FileId is empty'), 'error', { timeout: -1 })
			return
		}

		const request = configRequest ?? axios.get(E.getConfigUrl())

		request
			.then((response) => {
				const config = response.data
				if (config && !closed) {
					E.device = config.type
					if (E.device === 'mobile') {
						E.resizeEvents()
					}

					if (config.redirectUrl) {
						location.href = config.redirectUrl
						return
					}

					if (config.error != null) {
						E.showMessage(config.error, 'error', { timeout: -1 })
						return
					}

					if (!config.documentServerUrl) {
						E.showMessage('Nextcloud Office cannot be reached. Please contact admin', 'error', { timeout: -1 })
						return
					}

					const script = document.createElement('script')
					script.src = config.documentServerUrl + 'web-apps/apps/api/documents/api.js?shardKey=' + config.document.key
					script.setAttribute('nonce', btoa(OC.requestToken))
					script.onerror = function() {
						E.showMessage(t(E.AppName, 'Nextcloud Office cannot be reached. Please contact admin'), 'error', { timeout: -1 })
					}
					script.onload = function() {
						if (closed) {
							return
						}
						if (typeof DocsAPI === 'undefined') {
							E.showMessage(t(E.AppName, 'Nextcloud Office cannot be reached. Please contact admin'), 'error', { timeout: -1 })
							return
						}

						const docsVersion = DocsAPI.DocEditor.version().split('.')
						if ((docsVersion[0] < 6)
							|| (parseInt(docsVersion[0]) === 6 && parseInt(docsVersion[1]) === 0)) {
							E.showMessage(t(E.AppName, 'Not supported version'), 'error', { timeout: -1 })
							return
						}

						let docIsChanged = null
						let docIsChangedTimeout = null

						const setPageTitle = function(event) {
							clearTimeout(docIsChangedTimeout)

							if (docIsChanged !== event.data) {
								const titleChange = function() {
									if (closed) {
										return
									}
									E.currentWindow.document.title = config.document.title + (event.data ? ' *' : '') + ' - ' + OC.theme.title
									docIsChanged = event.data
								}

								if (event === false || event.data) {
									titleChange()
								} else {
									docIsChangedTimeout = setTimeout(titleChange, 500)
								}
							}
						}
						setPageTitle(false)

						E.documentType = config.documentType

						config.events = {
							onDocumentStateChange: setPageTitle,
							onDocumentReady: E.onDocumentReady,
							onMakeActionLink: E.onMakeActionLink,
						}

						config.events.onAppReady = function() {
							if (config.editorConfig.tenant) {
								E.docEditor.showMessage(t(E.AppName, 'You are using public demo Nextcloud Office server. Please do not store private sensitive data.'))
							}
							// Tell the editor whether the NC Assistant app is enabled.
							// The EditorController publishes this via initial state under
							// the 'eurooffice' namespace so it works on every editor layout
							// (including the inframe 'base' layout that doesn't run the
							// Assistant app's own initial-state bootstrap).
							//
							// Both features need a real Nextcloud user: the Reference and
							// TaskProcessing OCS routes are user-scoped, so on a public
							// share or an anonymous session they would only produce 401s.
							// Hide the affordances instead of offering something that fails.
							const hasUser = !!E.currentUser?.uid && !E.shareToken
							const assistantAvailable = hasUser
								&& !!OCP?.InitialState?.loadState?.('eurooffice', 'assistant-enabled', false)
							// Unlike the Assistant, the Smart Picker has no app or admin
							// switch to read: reference providers are part of Nextcloud
							// itself, so a logged-in user is the only condition. The typeof
							// guards keep older document servers working; the editor side of
							// these calls came with Euro-Office/web-apps#130.
							if (typeof E.docEditor.setSmartPickerAvailable === 'function') {
								E.docEditor.setSmartPickerAvailable(hasUser)
							}
							if (typeof E.docEditor.setAssistantAvailable === 'function') {
								E.docEditor.setAssistantAvailable(assistantAvailable)
							}
							// Give the editor the providers for its "/" menu. Embedded in
							// another page, the outer page serves every picker request
							// (see onRequestSmartPicker), so only its list can be opened and
							// listener.js pushes it on onDocumentReady. Push this page's own
							// list unless it is the editor page in such a frame.
							if (!(inFrame && window.parent !== window)) {
								E.pushSmartPickerProviders('app-ready', hasUser)
							}
						}

						if ((E.inframe && !E.shareToken)
							|| (E.currentUser.uid)) {
							config.events.onRequestSaveAs = E.onRequestSaveAs
							config.events.onRequestInsertImage = E.onRequestInsertImage
							config.events.onRequestMailMergeRecipients = E.onRequestMailMergeRecipients
							config.events.onRequestCompareFile = E.onRequestSelectDocument // todo: remove (for editors 7.4)
							config.events.onRequestSelectDocument = E.onRequestSelectDocument
							config.events.onRequestSendNotify = E.onRequestSendNotify
							config.events.onRequestReferenceData = E.onRequestReferenceData
							config.events.onRequestOpen = E.onRequestOpen
							config.events.onRequestReferenceSource = E.onRequestReferenceSource
							config.events.onMetaChange = E.onMetaChange
							config.events.onRequestRefreshFile = E.onRequestRefreshFile
							config.events.onRequestSmartPicker = E.onRequestSmartPicker

							if (E.currentUser.uid) {
								config.events.onRequestUsers = E.onRequestUsers
							}

							if (!E.filePath) {
								E.filePath = config._file_path
							}

							if (!E.template) {
								config.events.onRequestHistory = E.onRequestHistory
								config.events.onRequestHistoryData = E.onRequestHistoryData
								config.events.onRequestRestore = E.onRequestRestore
								config.events.onRequestHistoryClose = E.onRequestHistoryClose
							}
						}

						if (E.directEditor || E.inframe) {
							config.events.onRequestClose = E.onRequestClose
						}

						// Core skips idle tracking for guests, so there is nothing to report for them
						if (E.currentUser?.uid) {
							const onUserActivity = createUserActivityHandler(E.currentWindow)
							if (onUserActivity) {
								config.events.onUserActivity = onUserActivity
							}
						}

						if (E.inframe
							&& config._files_sharing && !E.shareToken
							&& E.currentWindow.OCA.Eurooffice.context) {
							config.events.onRequestSharingSettings = E.onRequestSharingSettings
						}

						E.docEditor = new DocsAPI.DocEditor(placeholderId, config)

						if (E.directEditor) {
							E.directEditor.loaded()
						}

						if (!E.directEditor
							&& config.type === 'mobile') {
							const appIframe = document.querySelector('#app > iframe')
							if (appIframe && window.getComputedStyle(appIframe).position === 'fixed') {
								appIframe.style.height = 'calc(100% - 50px)'
							}
						}

						const favicon = OC.filePath(E.AppName, 'img', E.documentType + '.ico')
						if (inFrame) {
							window.parent.postMessage({
								method: 'changeFavicon',
								param: favicon,
							},
							'*')
						} else {
							const faviconLink = document.querySelector('link[rel="icon"]')
							if (faviconLink) {
								faviconLink.setAttribute('href', favicon)
							}
						}
					}
					document.head.appendChild(script)
				}
			})
			.catch((error) => {
				E.showMessage(error.message || t(E.AppName, 'Failed to load configuration'), 'error', { timeout: -1 })
			})
	}

	E.onRequestHistory = function(version) {
		axios.get(OC.generateUrl('apps/' + E.AppName + '/ajax/history?fileId={fileId}',
			{
				fileId: E.fileId || 0,
			}))
			.then((response) => {
				E.refreshHistory(response.data, version)
			})
	}

	E.onRequestHistoryData = function(event) {
		const version = event.data

		axios.get(OC.generateUrl('apps/' + E.AppName + '/ajax/version?fileId={fileId}&version={version}',
			{
				fileId: E.fileId || 0,
				version,
			}))
			.then((response) => {
				let data = response.data
				if (data.error) {
					data = {
						error: data.error,
						version,
					}
				}
				E.docEditor.setHistoryData(data)
			})
	}

	E.onRequestRestore = function(event) {
		const version = event.data.version

		axios.put(OC.generateUrl('apps/' + E.AppName + '/ajax/restore'), {
			fileId: E.fileId || 0,
			version,
		})
			.then((response) => {
				const data = response.data
				E.refreshHistory(data, data.at(-1).version)

				if (inFrame) {
					window.parent.postMessage({
						method: 'onRefreshVersionsDialog',
					},
					'*')
				} else if (inFiles) {
					OCA.Eurooffice.RefreshVersionsDialog()
				}
			})
	}

	E.onRequestHistoryClose = function() {
		if (inFiles) {
			// Start the editor again in place: a reload would reload the Files page
			E.docEditor.destroyEditor()
			E.docEditor = null
			E.InitEditor()
			return
		}
		location.reload(true)
	}

	E.onDocumentReady = function() {
		E.pushSmartPickerProviders('document-ready',
			!!E.currentUser?.uid && !E.shareToken)
		if (inFrame) {
			window.parent.postMessage({
				method: 'onDocumentReady',
				param: {},
			},
			'*')
		}

		E.resize()
		E.setViewport()
	}

	E.onRequestSaveAs = function(event) {
		const saveData = {
			name: event.data.title,
			url: event.data.url,
		}

		if (E.filePath) {
			const arrayPath = E.filePath.split('/')
			arrayPath.pop()
			arrayPath.shift()
			saveData.dir = '/' + arrayPath.join('/')
		}

		if (inFrame) {
			window.parent.postMessage({
				method: 'editorRequestSaveAs',
				param: saveData,
			},
			'*')
		} else {
			OC.dialogs.filepicker(t(E.AppName, 'Save as'),
				function(fileDir) {
					saveData.dir = fileDir
					E.editorSaveAs(saveData)
				},
				false,
				'httpd/unix-directory',
				true,
				OC.dialogs.FILEPICKER_TYPE_CHOOSE,
				saveData.dir)
		}
	}

	E.editorSaveAs = function(saveData) {
		axios.post(OC.generateUrl('apps/' + E.AppName + '/ajax/save'), saveData)
			.then((response) => {
				const data = response.data
				if (data.error) {
					E.showMessage(data.error, 'error')
					return
				}

				E.showMessage(t(E.AppName, 'File saved') + ' (' + data.name + ')')
			})
	}

	E.onRequestInsertImage = function(event) {
		const imageMimes = [
			'image/bmp', 'image/x-bmp', 'image/x-bitmap', 'application/bmp',
			'image/gif', 'image/tiff',
			'image/jpeg', 'image/jpg', 'application/jpg', 'application/x-jpg',
			'image/png', 'image/x-png', 'application/png', 'application/x-png',
			'image/svg+xml',
		]

		if (event.data) {
			E.insertImageType = event.data.c
		}

		if (inFrame) {
			window.parent.postMessage({
				method: 'editorRequestInsertImage',
				param: imageMimes,
			},
			'*')
		} else {
			OC.dialogs.filepicker(t(E.AppName, 'Insert image'),
				E.editorInsertImage,
				false,
				imageMimes,
				true)
		}
	}

	E.editorInsertImage = function(filePath) {
		axios.get(OC.generateUrl('apps/' + E.AppName + '/ajax/url?filePath={filePath}',
			{
				filePath,
			}))
			.then((response) => {
				const data = response.data
				if (data.error) {
					E.showMessage(data.error, 'error')
					return
				}

				if (E.insertImageType) {
					data.c = E.insertImageType
				}

				E.docEditor.insertImage(data)
			})
	}

	/**
	 * Send the editor the providers for its "/" menu.
	 *
	 * Called more than once on purpose. The provider list is server-rendered, but
	 * each app's picker component registers itself when its script runs, and only
	 * registered ones are openable -- so the answer can improve after app-ready.
	 * Pushing again later costs nothing and removes the race.
	 *
	 * @param {string} reason which moment triggered this, for logs
	 * @param {boolean} hasUser whether a Nextcloud user is present
	 */
	E.pushSmartPickerProviders = function(reason, hasUser) {
		if (!hasUser || typeof E.docEditor?.setSmartPickerProviders !== 'function') {
			return
		}
		if (!hasProviderRegistry()) {
			console.warn('[EO picker] no openable providers in this page at ' + reason,
				{ inframe: E.inframe, ...describeRegistry() })
			return
		}
		E.docEditor.setSmartPickerProviders({ providers: listProviders() })
	}

	E.onRequestSmartPicker = function(event) {
		// The web-apps Gateway delivers the user's current selection via
		// event.data.selectedText so the NC Assistant can seed its input
		// with the text the user wants to operate on.
		const selectedText = event?.data?.selectedText ?? event?.selectedText ?? ''
		const source = event?.data?.source ?? event?.source ?? 'smartpicker'
		// When the editor presented the provider list itself it names the chosen
		// provider, so we open that provider's picker directly instead of the
		// Nextcloud provider-selection modal.
		const providerId = event?.data?.providerId ?? event?.providerId ?? ''
		// Only relay when there really is an outer page. When the editor is opened
		// standalone this page IS the top level, so window.parent is window and the
		// message would be posted straight back to ourselves -- it looked like the
		// picker silently doing nothing. Serve it here instead.
		if (inFrame && window.parent !== window) {
			window.parent.postMessage({
				method: 'editorRequestSmartPicker',
				param: { selectedText, source, providerId },
			}, '*')
			return
		}

		handleSmartPickerRequest({
			selectedText,
			source,
			providerId,
			target: {
				// Standalone means not in the Viewer, so no focus trap to join.
				isInsideViewer: () => false,
				insertLink: (link) => E.docEditor?.insertLink(link),
				insertResult: (result) => E.docEditor?.insertAssistantResult?.(result),
				cancel: () => {
					if (typeof E.docEditor?.setSmartPickerCancel === 'function') {
						E.docEditor.setSmartPickerCancel()
					}
				},
			},
		})
	}

	E.onRequestMailMergeRecipients = function() {
		const recipientMimes = [
			'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
		]

		if (inFrame) {
			window.parent.postMessage({
				method: 'editorRequestMailMergeRecipients',
				param: recipientMimes,
			},
			'*')
		} else {
			OC.dialogs.filepicker(t(E.AppName, 'Select recipients'),
				E.editorSetRecipient,
				false,
				recipientMimes,
				true)
		}
	}

	E.editorSetRecipient = function(filePath) {
		axios.get(OC.generateUrl('apps/' + E.AppName + '/ajax/url?filePath={filePath}',
			{
				filePath,
			}))
			.then((response) => {
				const data = response.data
				if (data.error) {
					E.showMessage(data.error, 'error')
					return
				}

				E.docEditor.setMailMergeRecipients(data)
			})
	}

	E.editorReferenceSource = function(filePath) {
		if (filePath === E.filePath) {
			E.showMessage(t(E.AppName, 'The data source must not be the current document'), 'error')
			return
		}

		axios.post(OC.generateUrl('apps/' + E.AppName + '/ajax/reference'), {
			path: filePath,
		})
			.then((response) => {
				const data = response.data
				if (data.error) {
					E.showMessage(data.error, 'error')
					return
				}
				E.docEditor.setReferenceSource(data)
			})
	}

	E.onRequestClose = function() {
		if (E.directEditor) {
			E.directEditor.close()
			return
		}

		if (inFiles) {
			closeSession()
			return
		}

		E.docEditor.destroyEditor()

		window.parent.postMessage({
			method: 'editorRequestClose',
		},
		'*')
	}

	E.onRequestSharingSettings = function() {
		if (inFiles) {
			OCA.Eurooffice.OpenShareDialog()
			return
		}

		window.parent.postMessage({
			method: 'editorRequestSharingSettings',
		},
		'*')
	}

	E.onRequestSelectDocument = function(event) {
		const revisedMimes = [
			'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
		]

		if (inFrame) {
			window.parent.postMessage({
				method: 'editorRequestSelectDocument',
				param: revisedMimes,
				documentSelectionType: event.data.c,
			},
			'*')
		} else {
			let title
			switch (event.data.c) {
			case 'combine':
				title = t(E.AppName, 'Select file to combine')
				break
			case 'compare':
				title = t(E.AppName, 'Select file to compare')
				break
			case 'insert-text':
				title = t(E.AppName, 'Select file to insert text')
				break
			default:
				title = t(E.AppName, 'Select file')
			}
			OC.dialogs.filepicker(title,
				E.editorSetRequested.bind({ documentSelectionType: event.data.c }),
				false,
				revisedMimes,
				true)
		}
	}

	E.editorSetRequested = function(filePath) {
		const documentSelectionType = this.documentSelectionType
		axios.get(OC.generateUrl('apps/' + E.AppName + '/ajax/url?filePath={filePath}',
			{
				filePath,
			}))
			.then((response) => {
				const data = response.data
				if (data.error) {
					OCP.Toast.error(data.error)
					return
				}
				data.c = documentSelectionType

				E.docEditor.setRequestedDocument(data)
			})
	}

	E.onMakeActionLink = function(event) {
		if (inFiles) {
			// location.href is the Files page here, which does not open the anchor
			E.docEditor.setActionLink(actionLinkUrl(E.fileId, E.filePath, event?.data))
			return
		}

		let url = location.href
		if (event && event.data) {
			const indexAnchor = url.indexOf('#')
			if (parseInt(indexAnchor) !== -1) {
				url = url.substring(0, indexAnchor)
			}

			let data = JSON.stringify(event.data)
			data = 'anchor=' + encodeURIComponent(data)

			const inframeRegex = /inframe=([^&]*&?)/g
			if (inframeRegex.test(url)) {
				url = url.replace(inframeRegex, data)
			}

			const anchorRegex = /anchor=([^&]*)/g
			if (anchorRegex.test(url)) {
				url = url.replace(anchorRegex, data)
			} else {
				url += (url.indexOf('?') === -1) ? '?' : '&'
				url += data
			}
		}

		E.docEditor.setActionLink(url)
	}

	E.onRequestUsers = function(event) {
		const operationType = typeof (event.data.c) !== 'undefined' ? event.data.c : null
		switch (operationType) {
		case 'info': {
			axios.get(OC.generateUrl('apps/' + E.AppName + '/ajax/userInfo?userIds={userIds}',
				{
					userIds: JSON.stringify(event.data.id),
				}))
				.then((response) => {
					E.docEditor.setUsers({
						c: operationType,
						users: response.data,
					})
				})
			break
		}
		default: {
			let requestString = 'apps/' + E.AppName + '/ajax/users?fileId={fileId}&operationType=' + operationType
			if (typeof (event.data.search) !== 'undefined') {
				requestString += '&from=' + event.data.from + '&count=' + event.data.count + '&search=' + encodeURIComponent(event.data.search)
			}
			axios.get(OC.generateUrl(requestString,
				{
					fileId: E.fileId || 0,
				}))
				.then((response) => {
					E.docEditor.setUsers({
						c: operationType,
						users: response.data,
						// support v9.0
						total: 1 + (!event.data.count || response.data.length < event.data.count ? 0 : (event.data.from + event.data.count)),
						// since v9.0.1
						isPaginated: true,
					})
				})
		}
		}
	}

	E.onRequestSendNotify = function(event) {
		const actionLink = event.data.actionLink
		const comment = event.data.message
		const emails = event.data.emails

		const fileId = E.fileId

		axios.post(OC.generateUrl('apps/' + E.AppName + '/ajax/mention'), {
			fileId,
			anchor: JSON.stringify(actionLink),
			comment,
			emails,
		})
			.then((response) => {
				const data = response.data
				if (data.error) {
					E.showMessage(data.error, 'error')
					return
				}

				E.showMessage(data.message)
			})
	}

	E.onRequestReferenceData = function(event) {
		const link = event.data.link
		const referenceData = event.data.referenceData
		const path = event.data.path

		axios.post(OC.generateUrl('apps/' + E.AppName + '/ajax/reference'), {
			referenceData,
			path,
			link,
		})
			.then((response) => {
				const data = response.data
				if (data.error) {
					E.showMessage(data.error, 'error')
					return
				}

				E.docEditor.setReferenceData(data)
			})
	}

	E.onRequestOpen = function(event) {
		const filePath = event.data.path
		const fileId = event.data.referenceData.fileKey
		const windowName = event.data.windowName
		const sourceUrl = OC.generateUrl(`apps/${E.AppName}/${fileId}?filePath=${OC.encodePath(filePath)}`)
		window.open(sourceUrl, windowName)
	}

	E.onRequestReferenceSource = function(event) {
		const referenceSourceMimes = [
			'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
		]
		if (inFrame) {
			window.parent.postMessage({
				method: 'editorRequestReferenceSource',
				param: referenceSourceMimes,
			},
			'*')
		} else {
			OC.dialogs.filepicker(t(E.AppName, 'Select data source'),
				E.editorReferenceSource,
				false,
				referenceSourceMimes,
				true)
		}
	}

	E.onMetaChange = function(event) {
		if (event.data.favorite !== undefined) {
			axios.post(OC.generateUrl('apps/files/api/v1/files' + OC.encodePath(E.filePath)), {
				tags: event.data.favorite ? [OC.TAG_FAVORITE] : [],
			})
				.then(() => {
					E.docEditor.setFavorite(event.data.favorite)
				})
		}
	}

	E.onRequestRefreshFile = function() {
		const configUrl = E.getConfigUrl()
		axios.get(configUrl)
			.then((response) => {
				E.docEditor.refreshFile(response.data)
			})
	}

	E.showMessage = function(message, type = 'success', props = null) {
		if (E.directEditor) {
			E.directEditor.loaded()
		}

		if (inFrame) {
			window.parent.postMessage({
				method: 'onShowMessage',
				param: {
					message,
					type,
					props,
				},
			},
			'*')
			return
		}

		switch (type) {
		case 'success':
			OCP.Toast.success(message, props)
			break
		case 'error':
			OCP.Toast.error(message, props)
			break
		}
	}

	E.refreshHistory = function(response, version) {
		let data = {}
		if (response.error) {
			data = { error: response.error }
		} else {
			let currentVersion = 0
			response.forEach((fileVersion, i) => {
				if (fileVersion.version >= currentVersion) {
					currentVersion = fileVersion.version
				}

				fileVersion.created = moment(fileVersion.created * 1000).format('L LTS')
				if (fileVersion.changes) {
					fileVersion.changes.forEach((change, j) => {
						change.created = moment(change.created + '+00:00').format('L LTS')
					})
				}
			})

			if (version) {
				currentVersion = Math.min(currentVersion, version)
			}

			data = {
				currentVersion,
				history: response,
			}
		}
		E.docEditor.refreshHistory(data)
	}

	E.resize = function() {
		if (E.device !== 'mobile') {
			return
		}

		const header = document.getElementById('header')
		const headerHeight = header ? header.offsetHeight : 50
		const wrapEl = document.querySelector('#app>iframe')
		if (wrapEl) {
			wrapEl.style.height = (screen.availHeight - headerHeight) + 'px'
			window.scrollTo(0, -1)
			wrapEl.style.height = (window.top.innerHeight - headerHeight) + 'px'
		}
	}

	E.resizeEvents = function() {
		if (window.addEventListener) {
			if (/Android/i.test(navigator.userAgent)) {
				window.addEventListener('resize', E.resize)
			}
			if (/iPhone|iPad|iPod/i.test(navigator.userAgent)) {
				window.addEventListener('orientationchange', E.resize)
			}
		}
	}

	E.setViewport = function() {
		document.querySelector('meta[name="viewport"]').setAttribute('content', 'width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=0')
	}

	E.getConfigUrl = function() {
		if (E.directToken) {
			document.documentElement.classList.add('eurooffice-full-page')
		}

		return getConfigUrl({
			fileId: E.fileId,
			filePath: E.filePath,
			shareToken: E.shareToken,
			directToken: E.directToken,
			template: E.template,
			guestName: localStorage.getItem('nick'),
			anchor: E.anchor,
			inframe: E.inframe,
			inviewer: E.inviewer,
			desktop: E.Desktop,
		})
	}

	E.InitEditor(configRequest)

}
