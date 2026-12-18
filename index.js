// แทนที่ตั้งแต่ async function findVisibleElement(...) จนจบบล็อก async function openLoginPageFromPortal(...)
async function findElementDeep(targetPage, spec, totalTimeoutMs = 15000) {
    const deadline = Date.now() + totalTimeoutMs;
    while (Date.now() < deadline) {
        const frames = targetPage.frames();
        for (const frame of frames) {
            let handle = null;
            try {
                handle = await frame.evaluateHandle((s) => {
                    const collectNodes = (root, selector, out = []) => {
                        try {
                            root.querySelectorAll(selector).forEach(el => out.push(el));
                        } catch (e) {}
                        const all = root.querySelectorAll('*');
                        for (const node of all) {
                            if (node.shadowRoot) {
                                collectNodes(node.shadowRoot, selector, out);
                            }
                        }
                        return out;
                    };

                    const isElementVisible = (el) => {
                        const style = window.getComputedStyle(el);
                        if (style.display === 'none' || style.visibility === 'hidden') return false;
                        if (parseFloat(style.opacity || '1') === 0) return false;
                        const rect = el.getBoundingClientRect();
                        if (rect.width > 0 && rect.height > 0) return true;
                        if (style.display === 'contents') {
                            return Array.from(el.children).some(child => isElementVisible(child));
                        }
                        return false;
                    };

                    for (const css of (s.cssSelectors || [])) {
                        const matches = collectNodes(document, css);
                        const visible = matches.find(el => isElementVisible(el));
                        if (visible) return visible;
                    }

                    if (s.xpath) {
                        try {
                            const res = document.evaluate(
                                s.xpath,
                                document,
                                null,
                                XPathResult.ORDERED_NODE_SNAPSHOT_TYPE,
                                null
                            );
                            for (let i = 0; i < res.snapshotLength; i++) {
                                const node = res.snapshotItem(i);
                                if (node && node.nodeType === 1 && isElementVisible(node)) {
                                    return node;
                                }
                            }
                        } catch (e) {}
                    }

                    if (s.textIncludes) {
                        const candidates = collectNodes(document, 'a, button, [role="button"], [onclick], span');
                        const visibleMatches = candidates.filter(el => {
                            if (!isElementVisible(el)) return false;
                            const txt = (el.textContent || '').replace(/\s+/g, ' ').trim();
                            return txt.includes(s.textIncludes);
                        });
                        const exact = visibleMatches.find(el => {
                            const txt = (el.textContent || '').replace(/\s+/g, ' ').trim();
                            return txt === s.textIncludes;
                        });
                        const picked = exact || visibleMatches[0];
                        if (picked) {
                            return picked.closest('a, button, [role="button"], [onclick]') || picked;
                        }
                    }

                    return null;
                }, spec);

                const el = handle.asElement();
                if (el) {
                    return { element: el, frame };
                }
                await handle.dispose().catch(() => {});
            } catch (e) {
                if (handle) await handle.dispose().catch(() => {});
            }
        }
        await new Promise(r => setTimeout(r, 400));
    }
    return null;
}

// พิมพ์ข้อมูล DOM ลง Log ของ GitHub Actions เมื่อหา #portalLoginDestination ไม่เจอ
async function logPortalDiagnostics(activePage) {
    const frames = activePage.frames();
    console.log(`   [DEBUG] Current URL: ${activePage.url()} | Frames: ${frames.length}`);
    for (let i = 0; i < frames.length; i++) {
        const frame = frames[i];
        try {
            const info = await frame.evaluate(() => {
                const collect = (root, selector, out = [], inShadow = false) => {
                    try {
                        root.querySelectorAll(selector).forEach(el => out.push({ el, inShadow }));
                    } catch (e) {}
                    root.querySelectorAll('*').forEach(node => {
                        if (node.shadowRoot) collect(node.shadowRoot, selector, out, true);
                    });
                    return out;
                };

                const describe = (m) => {
                    const r = m.el.getBoundingClientRect();
                    const st = window.getComputedStyle(m.el);
                    return {
                        tag: m.el.tagName,
                        id: m.el.id || '',
                        text: (m.el.textContent || '').replace(/\s+/g, ' ').trim().slice(0, 40),
                        href: m.el.getAttribute('href') || '',
                        inShadow: m.inShadow,
                        display: st.display,
                        visibility: st.visibility,
                        opacity: st.opacity,
                        size: `${Math.round(r.width)}x${Math.round(r.height)}`
                    };
                };

                const byId = collect(document, '#portalLoginDestination').map(describe);
                const byText = collect(document, 'a, button, [role="button"], span')
                    .filter(m => {
                        const t = (m.el.textContent || '').replace(/\s+/g, ' ').trim().toUpperCase();
                        return t.includes('LOGIN') || t.includes('เข้าสู่ระบบ');
                    })
                    .slice(0, 10)
                    .map(describe);

                return { title: document.title, byId, byText };
            });
            console.log(`   [DEBUG] Frame[${i}] (${frame.url() || 'blank'}) title="${info.title}"`);
            console.log(`   [DEBUG]   #portalLoginDestination count=${info.byId.length}: ${JSON.stringify(info.byId)}`);
            console.log(`   [DEBUG]   LOGIN/เข้าสู่ระบบ matches=${info.byText.length}: ${JSON.stringify(info.byText)}`);
        } catch (e) {
            console.log(`   [DEBUG] Frame[${i}] inspect error: ${e.message}`);
        }
    }
}

// 3 ขั้นตอนก่อนเข้าหน้า Login (รองรับ Shadow DOM, iframe, Fallback ข้อความ และเปิด LOGIN_URL ตรง)
async function openLoginPageFromPortal(activePage, browser, downloadDir) {
    // 1. เข้าเว็บหลัก
    console.log(`1. Opening landing page: ${PORTAL_URL}`);
    await activePage.goto(PORTAL_URL, { waitUntil: 'networkidle2', timeout: 60000 });

    // 2. รอ 5 วินาที แล้วกดปิดหน้าต่าง (#sitePopupModal)
    console.log('2. Waiting 5 seconds before closing popup (#sitePopupModal)...');
    await new Promise(r => setTimeout(r, 5000));

    const isPopupClosed = async () => {
        return activePage.waitForFunction(() => {
            const modal = document.querySelector('#sitePopupModal');
            if (!modal) return true;
            const rect = modal.getBoundingClientRect();
            const style = window.getComputedStyle(modal);
            return (
                style.display === 'none' ||
                style.visibility === 'hidden' ||
                parseFloat(style.opacity || '1') === 0 ||
                rect.width === 0 ||
                rect.height === 0
            );
        }, { timeout: 2500 }).then(() => true).catch(() => false);
    };

    const closeFound = await findElementDeep(activePage, {
        cssSelectors: [
            '#sitePopupModal div.popup-card-panel > button',
            'div.popup-card-panel > button'
        ],
        xpath: '//*[@id="sitePopupModal"]/div[2]/button'
    }, 10000);

    if (closeFound) {
        const closeEl = closeFound.element;
        try {
            try {
                await closeEl.click();
                console.log('   Clicked popup close button (#sitePopupModal div.popup-card-panel > button)');
            } catch (e) {
                console.log(`   Mouse click failed (${e.message}), trying DOM click...`);
                await closeEl.evaluate(node => node.click());
            }

            let closed = await isPopupClosed();
            if (!closed) {
                console.log('   #sitePopupModal still visible — retrying close with DOM click...');
                await closeEl.evaluate(node => node.click()).catch(() => {});
                closed = await isPopupClosed();
            }
            console.log(closed ? '   ✅ #sitePopupModal closed.' : '   ⚠️ #sitePopupModal may still be visible.');
        } finally {
            await closeEl.dispose().catch(() => {});
        }
    } else {
        console.warn('   ⚠️ Popup close button not found (continuing to step 3).');
    }

    // 3. รอ 5 วินาที แล้วกดปุ่ม #portalLoginDestination (มี Fallback ข้อความและ Debug Log)
    console.log('3. Waiting 5 seconds before clicking #portalLoginDestination...');
    await new Promise(r => setTimeout(r, 5000));

    let usedTextFallback = false;
    let loginFound = await findElementDeep(activePage, {
        cssSelectors: ['#portalLoginDestination'],
        xpath: '//*[@id="portalLoginDestination"]'
    }, 10000);

    if (!loginFound) {
        console.warn('   ⚠️ #portalLoginDestination not found or hidden. Running DOM diagnostics...');
        await logPortalDiagnostics(activePage);
        await activePage.screenshot({ path: path.resolve(__dirname, 'portal_debug.png'), fullPage: true }).catch(() => {});

        // Fallback ชั้นที่ 1: ค้นหาจากข้อความปุ่ม "LOGIN เข้าสู่ระบบ"
        loginFound = await findElementDeep(activePage, { textIncludes: 'LOGIN เข้าสู่ระบบ' }, 8000);
        if (loginFound) {
            usedTextFallback = true;
            console.log('   Fallback matched visible element for "LOGIN เข้าสู่ระบบ"');
        }
    }

    // Fallback ชั้นที่ 2: ถ้ายังไม่เจอปุ่มทั้งสองแบบ ให้วิ่งตรงเข้า LOGIN_URL ไม่เสียเวลาวน Retry หน้าแรก
    if (!loginFound) {
        console.log(`   ⚠️ Neither button found. Navigating directly to: ${LOGIN_URL}`);
        await activePage.goto(LOGIN_URL, {
            waitUntil: 'domcontentloaded',
            timeout: 60000,
            referer: PORTAL_URL
        });
        return activePage;
    }

    const loginHandle = loginFound.element;
    const label = usedTextFallback ? 'LOGIN เข้าสู่ระบบ' : '#portalLoginDestination';
    const urlBeforeClick = activePage.url();
    const beforeTargets = new Set(browser.targets());

    const clickedInfo = await loginHandle.evaluate(node => {
        node.scrollIntoView({ behavior: 'instant', block: 'center', inline: 'center' });
        const rect = node.getBoundingClientRect();
        const cx = rect.left + rect.width / 2;
        const cy = rect.top + rect.height / 2;
        const root = (node.getRootNode && typeof node.getRootNode === 'function') ? node.getRootNode() : document;
        const topEl = (root && typeof root.elementFromPoint === 'function')
            ? root.elementFromPoint(cx, cy)
            : document.elementFromPoint(cx, cy);
        const isCovered = !!(topEl && topEl !== node && !node.contains(topEl));
        const anchor = node.tagName === 'A' ? node : node.closest('a');
        const cls = (topEl && typeof topEl.className === 'string') ? topEl.className.split(' ').slice(0, 3).join('.') : '';
        return {
            tag: node.tagName,
            id: node.id || '',
            href: anchor ? (anchor.getAttribute('href') || '') : '',
            resolvedHref: anchor ? (anchor.href || '') : '',
            target: anchor ? (anchor.getAttribute('target') || '') : '',
            isCovered,
            coveredBy: isCovered ? `${topEl.tagName}${cls ? '.' + cls : ''}` : ''
        };
    });
    console.log(`   Found ${label}: ${JSON.stringify(clickedInfo)}`);

    const controller = { stopped: false };
    const navPromise = activePage
        .waitForNavigation({ waitUntil: 'domcontentloaded', timeout: 25000 })
        .then(() => ({ status: 'same_tab_nav_done', page: activePage }))
        .catch(err => ({ status: 'same_tab_nav_timeout', error: err.message, page: activePage }));
    const pollPromise = waitForLoginTransition(activePage, browser, beforeTargets, urlBeforeClick, 25000, controller);

    try {
        if (clickedInfo.isCovered) {
            console.log(`   ⚠️ ${label} is covered by <${clickedInfo.coveredBy}> — using DOM click.`);
            await loginHandle.evaluate(node => node.click());
        } else {
            await loginHandle.click();
        }
        console.log(`   Clicked (attempt 1): ${label}`);
    } catch (e) {
        if ((activePage.url() || '') === urlBeforeClick) {
            console.log(`   Mouse click failed (${e.message}), trying DOM click...`);
            await loginHandle.evaluate(node => node.click()).catch(() => {});
        }
    }

    let transition = await Promise.race([navPromise, pollPromise]);
    controller.stopped = true;
    console.log(`   Transition after click 1: ${transition.status} -> ${transition.page.url()}`);

    if (transition.status === 'same_tab_navigated') {
        const settled = await navPromise;
        console.log(`   Navigation settled: ${settled.status} -> ${activePage.url()}`);
        transition = settled;
    }

    const stillOnPortal = (transition.page.url() || '').indexOf('site.gpslccm.com') !== -1;
    const hasCaptchaAfterClick1 = await transition.page.$('#lwm').catch(() => null);
    if ((transition.status === 'stuck' || transition.status === 'same_tab_nav_timeout') && stillOnPortal && !hasCaptchaAfterClick1) {
        // กรณีคลิก "LOGIN เข้าสู่ระบบ" เพื่อเปิดเมนู/โมดอลก่อน แล้วค่อยเห็น #portalLoginDestination
        if (usedTextFallback) {
            console.log('   Checking if #portalLoginDestination appeared after clicking "LOGIN เข้าสู่ระบบ"...');
            const destFound = await findElementDeep(activePage, {
                cssSelectors: ['#portalLoginDestination'],
                xpath: '//*[@id="portalLoginDestination"]'
            }, 5000);
            if (destFound) {
                const retryCtrl = { stopped: false };
                const retryNav = activePage
                    .waitForNavigation({ waitUntil: 'domcontentloaded', timeout: 20000 })
                    .then(() => ({ status: 'same_tab_nav_done', page: activePage }))
                    .catch(() => ({ status: 'same_tab_nav_timeout', page: activePage }));
                const retryPoll = waitForLoginTransition(activePage, browser, beforeTargets, urlBeforeClick, 20000, retryCtrl);

                await destFound.element.evaluate(node => node.click()).catch(() => {});
                await destFound.element.dispose().catch(() => {});
                transition = await Promise.race([retryNav, retryPoll]);
                retryCtrl.stopped = true;
                console.log(`   Transition after #portalLoginDestination click: ${transition.status} -> ${transition.page.url()}`);
            }
        } else {
            console.log(`   Still on old URL. Retrying ${label} with direct DOM click...`);
            const retryCtrl = { stopped: false };
            const retryNav = activePage
                .waitForNavigation({ waitUntil: 'domcontentloaded', timeout: 15000 })
                .then(() => ({ status: 'same_tab_nav_done', page: activePage }))
                .catch(() => ({ status: 'same_tab_nav_timeout', page: activePage }));
            const retryPoll = waitForLoginTransition(activePage, browser, beforeTargets, urlBeforeClick, 15000, retryCtrl);

            await loginHandle.evaluate(node => node.click()).catch(() => {});
            transition = await Promise.race([retryNav, retryPoll]);
            retryCtrl.stopped = true;
            console.log(`   Transition after click 2: ${transition.status} -> ${transition.page.url()}`);
        }
    }

    await loginHandle.dispose().catch(() => {});

    let resultPage = await findLoginPage(browser) || transition.page;
    if (resultPage !== activePage) {
        await configurePage(resultPage, downloadDir);
        const curUrl = resultPage.url() || '';
        if (!curUrl || curUrl === 'about:blank') {
            await resultPage.waitForNavigation({ waitUntil: 'domcontentloaded', timeout: 20000 }).catch(() => {});
        }
    }

    const onLoginUrl = resultPage.url().includes('dvrai.net') || resultPage.url().includes('808gps/login.html');
    const hasCaptcha = await resultPage.$('#lwm').catch(() => null);
    if (!onLoginUrl && !hasCaptcha) {
        const isValidHref =
            clickedInfo.href &&
            !clickedInfo.href.startsWith('#') &&
            !clickedInfo.href.toLowerCase().startsWith('javascript:') &&
            clickedInfo.resolvedHref.startsWith('http') &&
            clickedInfo.resolvedHref.replace(/\/$/, '') !== urlBeforeClick.replace(/\/$/, '');

        const fallbackUrl = isValidHref ? clickedInfo.resolvedHref : LOGIN_URL;
        console.log(`   ⚠️ Still on old URL (${resultPage.url()}). Navigating directly to: ${fallbackUrl}`);
        await activePage.goto(fallbackUrl, {
            waitUntil: 'domcontentloaded',
            timeout: 60000,
            referer: PORTAL_URL
        });
        resultPage = activePage;
    }

    return resultPage;
}
