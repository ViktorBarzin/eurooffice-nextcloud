<?php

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
 *
 * All the Product's GUI elements, including illustrations and icon sets, as well as technical
 * writing content are licensed under the terms of the Creative Commons Attribution-ShareAlike 4.0 International.
 * See the License terms at http://creativecommons.org/licenses/by-sa/4.0/legalcode
 *
 */

namespace OCA\Eurooffice\Listeners;

use OCA\Eurooffice\AppConfig;
use OCP\AppFramework\Http\ContentSecurityPolicy;
use OCP\EventDispatcher\Event;
use OCP\EventDispatcher\IEventListener;
use OCP\IRequest;
use OCP\Security\CSP\AddContentSecurityPolicyEvent;

/**
 * Content Security Policy Listener
 */
class ContentSecurityPolicyListener implements IEventListener {

    public function __construct(
        private readonly IRequest $request,
        private readonly AppConfig $appConfig
    ) {}

    public function handle(Event $event): void {
        if (!$event instanceof AddContentSecurityPolicyEvent) {
            return;
        }

        if (!$this->isMainPage()) {
            return;
        }

        $policy = new ContentSecurityPolicy();
        $policy->addAllowedFrameDomain("'self'");

        // main.js starts the editor in the Files page itself, so the page needs what
        // EditorController::index allows on the editor page: api.js and the editor frame
        // from the document server, and blob: frames for "Save as picture".
        if ($this->appConfig->settingsAreSuccessful()) {
            $documentServerUrl = $this->appConfig->getDocumentServerUrl();
            if (preg_match("/^https?:\/\//i", $documentServerUrl)) {
                $policy->addAllowedScriptDomain($documentServerUrl);
                $policy->addAllowedFrameDomain($documentServerUrl);
            }
            $policy->addAllowedFrameDomain("blob:");
        }

        $event->addPolicy($policy);
    }

    private function isMainPage(): bool {
        $scriptName = explode('/', (string) $this->request->getScriptName());
        return end($scriptName) === 'index.php';
    }
}
