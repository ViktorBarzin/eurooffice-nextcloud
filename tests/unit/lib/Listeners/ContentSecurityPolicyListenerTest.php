<?php

declare(strict_types=1);

/**
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-or-later
 */

namespace OCA\Eurooffice\Tests\Unit\Listeners;

use OCA\Eurooffice\AppConfig;
use OCA\Eurooffice\Listeners\ContentSecurityPolicyListener;
use OCP\AppFramework\Http\EmptyContentSecurityPolicy;
use OCP\IRequest;
use OCP\Security\CSP\AddContentSecurityPolicyEvent;
use PHPUnit\Framework\Attributes\CoversClass;
use PHPUnit\Framework\TestCase;

#[CoversClass(ContentSecurityPolicyListener::class)]
class ContentSecurityPolicyListenerTest extends TestCase {
    /**
     * The policies the listener adds for a request
     *
     * @return EmptyContentSecurityPolicy[]
     */
    private function policies(string $scriptName, string $documentServerUrl, bool $settingsOk): array {
        $request = $this->createMock(IRequest::class);
        $request->method("getScriptName")->willReturn($scriptName);

        $appConfig = $this->createMock(AppConfig::class);
        $appConfig->method("getDocumentServerUrl")->willReturn($documentServerUrl);
        $appConfig->method("settingsAreSuccessful")->willReturn($settingsOk);

        $policies = [];
        $event = $this->createMock(AddContentSecurityPolicyEvent::class);
        $event->method("addPolicy")->willReturnCallback(function (EmptyContentSecurityPolicy $policy) use (&$policies) {
            $policies[] = $policy;
        });

        (new ContentSecurityPolicyListener($request, $appConfig))->handle($event);
        return $policies;
    }

    /**
     * The sources of one directive of a policy, e.g. "'self' https://ds.example/"
     */
    private function directive(EmptyContentSecurityPolicy $policy, string $name): string {
        foreach (explode(";", $policy->buildPolicy()) as $directive) {
            $directive = trim($directive);
            if (str_starts_with($directive, $name . " ")) {
                return substr($directive, strlen($name) + 1);
            }
        }
        return "";
    }

    public function testPagesAllowTheDocumentServerFrameAndScript(): void {
        $policies = $this->policies("/index.php", "https://ds.example/", true);

        $this->assertCount(1, $policies);
        $this->assertStringContainsString("https://ds.example/", $this->directive($policies[0], "script-src"));
        $this->assertSame("'self' https://ds.example/ blob:", $this->directive($policies[0], "frame-src"));
    }

    public function testPagesAllowOnlyTheirOwnFramesWhenTheSettingsAreNotValid(): void {
        $policies = $this->policies("/index.php", "https://ds.example/", false);

        $this->assertCount(1, $policies);
        $this->assertStringNotContainsString("ds.example", $policies[0]->buildPolicy());
        $this->assertSame("'self'", $this->directive($policies[0], "frame-src"));
    }

    public function testPagesAllowNoDocumentServerThatIsNotAnHttpUrl(): void {
        $policies = $this->policies("/index.php", "/ds-vpath/", true);

        $this->assertCount(1, $policies);
        $this->assertStringNotContainsString("ds-vpath", $policies[0]->buildPolicy());
        $this->assertSame("'self' blob:", $this->directive($policies[0], "frame-src"));
    }

    public function testOtherEntryPointsGetNoPolicy(): void {
        $this->assertSame([], $this->policies("/remote.php", "https://ds.example/", true));
    }
}
