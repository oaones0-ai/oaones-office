(function (global) {
    'use strict';

    var PAGE_SELECTOR = 'section.docx';
    var BLOCK_SELECTOR = 'article';
    var MAX_GENERATED_PAGE_GUARD = 2000;
    var OVERFLOW_TOLERANCE = 2;
    var ASSET_READY_TIMEOUT = 5000;

    function toArray(values) {
        return Array.prototype.slice.call(values || []);
    }

    function numericStyle(element, property) {
        var value = parseFloat(global.getComputedStyle(element)[property]);
        return isFinite(value) ? value : 0;
    }

    function isBlankPlaceholder(element) {
        if (!element || !/^(?:P|DIV)$/.test(element.tagName)) {
            return false;
        }
        if (String(element.textContent || '').trim()) {
            return false;
        }
        return !element.querySelector(
            'img,svg,table,br,hr,video,audio,canvas,iframe,object,embed,'
                + '[id],[name],[data-oa-anchor]');
    }

    function trimTrailingPlaceholders(article) {
        if (!article) {
            return;
        }
        var last = article.lastElementChild;
        while (isBlankPlaceholder(last)) {
            var previous = last.previousElementSibling;
            last.remove();
            last = previous;
        }
    }

    function removeImagePlaceholderParagraphs(article, children) {
        children.forEach(function (block, index) {
            if (!block.isConnected
                    || !block.querySelector('[data-oa-floating-image]')) {
                return;
            }
            var next = children[index + 1];
            while (isBlankPlaceholder(next)) {
                var following = next.nextElementSibling;
                next.remove();
                next = following;
            }
        });
    }

    function normalizeFloatingImages(page) {
        var imageBlocks = toArray(page.querySelectorAll(
            'article p img, article div img'));
        imageBlocks.forEach(function (image) {
            var wrapper = image.parentElement;
            if (!wrapper || wrapper.tagName !== 'DIV') {
                return;
            }
            var wrapperWidth = parseFloat(wrapper.style.width);
            if (wrapper.style.position !== 'relative'
                    || (isFinite(wrapperWidth) && wrapperWidth > 0)) {
                return;
            }
            var block = wrapper.closest
                && wrapper.closest('article > p,article > div');
            if (!block) {
                return;
            }
            var article = page.querySelector(BLOCK_SELECTOR);
            var contentWidth = article
                ? Math.max(0, article.clientWidth) : 0;
            var intendedWidth = image.offsetWidth
                || parseFloat(image.style.width) || 0;

            wrapper.style.position = 'static';
            wrapper.style.display = 'block';
            wrapper.style.width = '100%';
            wrapper.style.height = 'auto';
            wrapper.style.left = '0';
            wrapper.style.top = '0';
            wrapper.style.textIndent = '0';
            wrapper.style.textAlign = 'center';
            wrapper.setAttribute('data-oa-floating-image', 'true');

            image.style.position = 'static';
            image.style.left = '0';
            image.style.top = '0';
            image.style.display = 'block';
            image.style.margin = '0 auto';
            image.style.maxWidth = '100%';
            image.style.height = 'auto';
            if (intendedWidth > 0 && contentWidth > 0) {
                image.style.width = Math.min(intendedWidth, contentWidth) + 'px';
            }

            block.style.breakInside = 'avoid';
            block.style.pageBreakInside = 'avoid';
            block.style.textIndent = '0';
        });
    }

    function waitForImage(image) {
        return new Promise(function (resolve) {
            var finished = false;
            var timer = null;

            function finish() {
                if (finished) {
                    return;
                }
                finished = true;
                if (timer !== null) {
                    global.clearTimeout(timer);
                }
                image.removeEventListener('load', onReady);
                image.removeEventListener('error', finish);
                resolve();
            }

            function onReady() {
                if (typeof image.decode === 'function'
                        && image.naturalWidth > 0) {
                    image.decode().catch(function () {
                        // Broken image data must not block document layout.
                    }).then(finish);
                    return;
                }
                finish();
            }

            image.addEventListener('load', onReady);
            image.addEventListener('error', finish);
            if (image.complete && image.getAttribute('src')) {
                if (image.naturalWidth > 0) {
                    onReady();
                } else {
                    finish();
                }
                return;
            }
            timer = global.setTimeout(finish,
                image.getAttribute('src') ? ASSET_READY_TIMEOUT : 250);
        });
    }

    async function waitForLayoutAssets(container) {
        await Promise.all(toArray(container.querySelectorAll('img')).map(
            waitForImage));
        var fonts = global.document && global.document.fonts;
        if (fonts && fonts.ready && typeof fonts.ready.then === 'function') {
            try {
                await fonts.ready;
            } catch (ignore) {
                // Fonts unavailable to the preview must not block pagination.
            }
        }
        await new Promise(function (resolve) {
            if (typeof global.requestAnimationFrame !== 'function') {
                global.setTimeout(resolve, 0);
                return;
            }
            global.requestAnimationFrame(function () {
                global.requestAnimationFrame(resolve);
            });
        });
    }

    function normalizePage(page) {
        var computed = global.getComputedStyle(page);
        var pageHeight = parseFloat(computed.minHeight);
        if (!isFinite(pageHeight) || pageHeight <= 0) {
            pageHeight = parseFloat(computed.height);
        }
        if (!isFinite(pageHeight) || pageHeight <= 0) {
            return;
        }
        page.style.height = pageHeight + 'px';
        normalizeFloatingImages(page);
        var article = page.querySelector(BLOCK_SELECTOR);
        if (!article) {
            return;
        }
        var children = toArray(article.children);
        removeImagePlaceholderParagraphs(article, children);
        trimTrailingPlaceholders(article);
    }

    function createContinuationPage(page) {
        var continuation = page.cloneNode(true);
        continuation.removeAttribute('id');
        continuation.setAttribute('data-oa-generated-page', 'true');
        toArray(continuation.children).forEach(function (child) {
            if (!/^(?:ARTICLE|HEADER|FOOTER)$/.test(child.tagName)) {
                child.remove();
            }
        });
        var articles = toArray(continuation.querySelectorAll(BLOCK_SELECTOR));
        for (var index = 1; index < articles.length; index += 1) {
            articles[index].remove();
        }
        if (articles[0]) {
            articles[0].replaceChildren();
        }
        page.parentNode.insertBefore(continuation, page.nextSibling);
        return continuation;
    }

    function fitOversizedImages(block, availableHeight) {
        var images = toArray(block.querySelectorAll('img'));
        var changed = false;
        var maximum = Math.max(48, availableHeight - 8);
        images.forEach(function (image) {
            if (image.offsetHeight > maximum) {
                image.style.width = 'auto';
                image.style.maxHeight = maximum + 'px';
                image.style.height = 'auto';
                changed = true;
            }
        });
        return changed;
    }

    function paginatePage(page) {
        normalizePage(page);
        var articles = toArray(page.querySelectorAll(BLOCK_SELECTOR));
        if (articles.length !== 1) {
            return null;
        }
        var article = articles[0];
        var children = toArray(article.children);
        if (!children.length) {
            return null;
        }
        var paddingTop = numericStyle(page, 'paddingTop');
        var paddingBottom = numericStyle(page, 'paddingBottom');
        var contentBottom = page.clientHeight - paddingBottom;
        var overflowIndex = -1;
        children.forEach(function (child, index) {
            if (overflowIndex < 0
                    && child.offsetTop + child.offsetHeight
                        > contentBottom + OVERFLOW_TOLERANCE) {
                overflowIndex = index;
            }
        });
        if (overflowIndex < 0) {
            return null;
        }
        if (overflowIndex === 0) {
            var available = contentBottom - paddingTop;
            if (fitOversizedImages(children[0], available)) {
                return {retry: true};
            }
            children[0].setAttribute('data-oa-layout-overflow', 'true');
            return {warning: true};
        }

        var continuation = createContinuationPage(page);
        var continuationArticle = continuation.querySelector(BLOCK_SELECTOR);
        children.slice(overflowIndex).forEach(function (child) {
            continuationArticle.appendChild(child);
        });
        trimTrailingPlaceholders(article);
        return {continuation: continuation};
    }

    function normalizeDocument(container) {
        var warnings = [];
        var generatedPages = 0;
        var queue = toArray(container.querySelectorAll(PAGE_SELECTOR));
        var guard = 0;
        while (queue.length && guard < MAX_GENERATED_PAGE_GUARD) {
            guard += 1;
            var page = queue.shift();
            var result = paginatePage(page);
            if (!result) {
                continue;
            }
            if (result.retry) {
                queue.unshift(page);
            } else if (result.continuation) {
                generatedPages += 1;
                queue.unshift(result.continuation);
            } else if (result.warning
                    && warnings.indexOf('文档包含无法自动拆分的超高内容，'
                        + '已尽量保持原文显示。') < 0) {
                warnings.push('文档包含无法自动拆分的超高内容，'
                    + '已尽量保持原文显示。');
            }
        }
        if (guard >= MAX_GENERATED_PAGE_GUARD) {
            warnings.push('Word 自动分页达到安全上限，部分内容可能未重新分页。');
        }
        return {
            generatedPages: generatedPages,
            warnings: warnings
        };
    }

    async function render(options) {
        var container = options.container;
        var viewport = options.viewport;
        var shadowRoot = options.shadowRoot;
        var model = options.model;
        if (!global.docx || !global.docx.renderDocument) {
            throw new Error('Word 渲染组件未加载');
        }
        container.replaceChildren();
        var nodes = await global.docx.renderDocument(model, {
            inWrapper: true,
            breakPages: true,
            ignoreWidth: false,
            ignoreHeight: false,
            ignoreFonts: false,
            renderHeaders: true,
            renderFooters: true,
            renderFootnotes: true,
            renderEndnotes: true,
            renderAltChunks: false,
            renderComments: false,
            renderChanges: false,
            useBase64URL: false,
            experimental: false
        });
        var styleHost = shadowRoot.querySelector('[data-oa-docx-styles]');
        if (!styleHost) {
            styleHost = document.createElement('div');
            styleHost.setAttribute('data-oa-docx-styles', '');
            shadowRoot.appendChild(styleHost);
        }
        styleHost.replaceChildren();
        nodes.forEach(function (node) {
            if (node.nodeName === 'STYLE') {
                node.textContent = global.OfficeSecurity.cleanCss(node.textContent || '');
                styleHost.appendChild(node);
            } else {
                global.OfficeSecurity.sanitizeDom(node, shadowRoot);
                container.appendChild(node);
            }
        });

        await waitForLayoutAssets(container);
        var layout = normalizeDocument(container);
        var pages = toArray(container.querySelectorAll(PAGE_SELECTOR));
        if (!pages.length) {
            pages = [container];
            pages[0].setAttribute('data-oa-generated-page', 'true');
        }
        pages.forEach(function (page, pageIndex) {
            var pageNumber = pageIndex + 1;
            page.setAttribute('data-oa-page', String(pageNumber));
            page.setAttribute('data-oa-anchor', 'page-' + pageNumber);
            page.id = 'oa-page-' + pageNumber;
            var blocks = page.querySelectorAll(
                'h1,h2,h3,h4,h5,h6,p,table,blockquote,pre,figure');
            Array.prototype.forEach.call(blocks, function (block, blockIndex) {
                var anchor = 'page-' + pageNumber + '/paragraph-' + (blockIndex + 1);
                block.setAttribute('data-oa-block-id',
                    'page-' + pageNumber + '-block-' + (blockIndex + 1));
                block.setAttribute('data-oa-anchor', anchor);
                block.setAttribute('data-oa-order', String(blockIndex + 1));
                block.setAttribute('data-oa-role',
                    /^H[1-6]$/.test(block.tagName) ? 'heading'
                        : block.tagName === 'TABLE' ? 'table' : 'paragraph');
            });
        });

        var baseWidth = 0;
        pages.forEach(function (page) {
            baseWidth = Math.max(baseWidth, page.offsetWidth || 0);
        });
        var currentScale = 1;
        var wrapper = container.querySelector('.docx-wrapper') || container;
        function setZoom(value, fitWidth) {
            var available = Math.max(320, viewport.clientWidth - 48);
            var next = fitWidth && baseWidth > 0
                ? Math.min(1.35, available / baseWidth) : value;
            currentScale = Math.max(0.4, Math.min(2.5, next || 1));
            wrapper.style.zoom = String(currentScale);
            return currentScale;
        }
        function sectionIndexAtViewport() {
            var viewportTop = viewport.getBoundingClientRect().top + 24;
            var result = 0;
            pages.forEach(function (page, index) {
                var rect = page.getBoundingClientRect();
                if (rect.top <= viewportTop + 80) {
                    result = index;
                }
            });
            return result;
        }
        viewport.addEventListener('scroll', function () {
            if (typeof options.onSectionChange === 'function' && !options.destroyed()) {
                options.onSectionChange(sectionIndexAtViewport());
            }
        }, {passive: true});

        return {
            sections: pages.map(function (page, index) {
                return {
                    id: 'page-' + (index + 1),
                    label: '第 ' + (index + 1) + ' 页',
                    kind: 'page',
                    index: index
                };
            }),
            warnings: layout.warnings,
            setZoom: setZoom,
            fitWidth: function () {
                return setZoom(currentScale, true);
            },
            goTo: function (anchor) {
                var target = container.querySelector('[data-oa-anchor="' + cssEscape(anchor) + '"]');
                if (target) {
                    target.scrollIntoView({block: 'start', behavior: 'smooth'});
                    return true;
                }
                return false;
            },
            getCurrentIndex: sectionIndexAtViewport,
            getCurrentAnchor: function () {
                return 'page-' + (sectionIndexAtViewport() + 1);
            },
            destroy: function () {
                wrapper.style.zoom = '';
                container.replaceChildren();
                styleHost.replaceChildren();
            }
        };
    }

    function cssEscape(value) {
        if (global.CSS && typeof global.CSS.escape === 'function') {
            return global.CSS.escape(value);
        }
        return String(value).replace(/["\\]/g, '\\$&');
    }

    global.OfficeRenderers = global.OfficeRenderers || {};
    global.OfficeDocxLayout = {
        normalize: normalizeDocument,
        waitForAssets: waitForLayoutAssets
    };
    global.OfficeRenderers.docx = {
        render: render
    };
})(self);
