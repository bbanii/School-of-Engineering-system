// Polyfill for Element.prototype.matches
if (!Element.prototype.matches) {
    Element.prototype.matches = Element.prototype.msMatchesSelector || 
                              Element.prototype.webkitMatchesSelector;
}

// Polyfill for Element.prototype.closest
if (!Element.prototype.closest) {
    Element.prototype.closest = function(s) {
        var el = this;
        do {
            if (el.matches(s)) return el;
            el = el.parentElement || el.parentNode;
        } while (el !== null && el.nodeType === 1);
        return null;
    };
}

// Polyfill for CustomEvent
(function() {
    if (typeof window.CustomEvent === "function") return false;
    
    function CustomEvent(event, params) {
        params = params || { bubbles: false, cancelable: false, detail: null };
        var evt = document.createEvent('CustomEvent');
        evt.initCustomEvent(event, params.bubbles, params.cancelable, params.detail);
        return evt;
    }
    
    window.CustomEvent = CustomEvent;
})();

// Polyfill for requestAnimationFrame
(function() {
    var lastTime = 0;
    var vendors = ['webkit', 'moz'];
    for(var x = 0; x < vendors.length && !window.requestAnimationFrame; ++x) {
        window.requestAnimationFrame = window[vendors[x]+'RequestAnimationFrame'];
        window.cancelAnimationFrame = window[vendors[x]+'CancelAnimationFrame'] || 
                                    window[vendors[x]+'CancelRequestAnimationFrame'];
    }

    if (!window.requestAnimationFrame) {
        window.requestAnimationFrame = function(callback) {
            var currTime = new Date().getTime();
            var timeToCall = Math.max(0, 16 - (currTime - lastTime));
            var id = window.setTimeout(function() { callback(currTime + timeToCall); }, 
              timeToCall);
            lastTime = currTime + timeToCall;
            return id;
        };
    }

    if (!window.cancelAnimationFrame) {
        window.cancelAnimationFrame = function(id) {
            clearTimeout(id);
        };
    }
}());

// Polyfill for dialog element
(function() {
    if (typeof HTMLDialogElement === 'function') return false;
    
    const dialogPolyfill = {
        registerDialog: function(dialog) {
            if (dialog.show) return;
            
            dialog.show = function() {
                dialog.setAttribute('open', '');
                dialog.style.display = 'block';
            };
            
            dialog.showModal = function() {
                dialog.setAttribute('open', '');
                dialog.style.display = 'block';
                document.body.classList.add('modal-open');
            };
            
            dialog.close = function() {
                dialog.removeAttribute('open');
                dialog.style.display = 'none';
                document.body.classList.remove('modal-open');
            };
        }
    };

    // Auto-register any existing dialogs
    document.querySelectorAll('dialog').forEach(dialog => {
        dialogPolyfill.registerDialog(dialog);
    });

    // Create MutationObserver to register any new dialogs
    const observer = new MutationObserver(mutations => {
        mutations.forEach(mutation => {
            mutation.addedNodes.forEach(node => {
                if (node.nodeName === 'DIALOG') {
                    dialogPolyfill.registerDialog(node);
                }
            });
        });
    });

    observer.observe(document.body, {
        childList: true,
        subtree: true
    });

    window.dialogPolyfill = dialogPolyfill;
})();