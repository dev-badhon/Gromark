(() => {
    const PREFIX = "gromark_form_state:";
    const POS_KEY = "gromark_pos_state";
    const pageKey = `${PREFIX}${window.location.pathname}`;

    function isSuccessResponse() {
        const params = new URLSearchParams(window.location.search);
        if (params.has("success") || params.has("product_id")) return true;
        return Boolean(
            document.querySelector("#product-added-toast, #adjustment-toast, [role='status']")
        );
    }

    function getFieldKey(el, idx) {
        if (el.id) return `id:${el.id}`;
        if (el.name) return `name:${el.name}:${idx}`;
        return null;
    }

    function readState() {
        try {
            return JSON.parse(localStorage.getItem(pageKey) || "{}");
        } catch {
            return {};
        }
    }

    function writeState(state) {
        try {
            localStorage.setItem(pageKey, JSON.stringify(state));
        } catch {
            // Ignore storage quota errors
        }
    }

    function clearPageState() {
        try {
            localStorage.removeItem(pageKey);
        } catch {
            // Ignore
        }
    }

    function clearAllGromarkState() {
        try {
            Object.keys(localStorage).forEach((k) => {
                if (k.startsWith("gromark_")) {
                    localStorage.removeItem(k);
                }
            });
        } catch {
            // Ignore
        }
    }

    document.addEventListener("DOMContentLoaded", () => {
        if (isSuccessResponse()) {
            clearPageState();
        }

        const forms = Array.from(document.querySelectorAll("form"));
        const saved = readState();

        forms.forEach((form, formIdx) => {
            const action = (form.getAttribute("action") || "").toLowerCase();
            if (action.includes("logout")) {
                form.addEventListener("submit", clearAllGromarkState);
                return;
            }
            if (form.classList.contains("delete-form") || form.classList.contains("delete-cat-form")) {
                return;
            }

            const fields = Array.from(form.querySelectorAll("input, select, textarea"));
            fields.forEach((el, fieldIdx) => {
                const type = (el.type || "").toLowerCase();
                if (type === "password" || type === "submit" || type === "button" || type === "file") {
                    return;
                }
                if (el.dataset.noPersist === "true") {
                    return;
                }
                if (type === "hidden" && el.dataset.persist !== "true") {
                    return;
                }

                const key = getFieldKey(el, `${formIdx}:${fieldIdx}`);
                if (!key) return;

                // Restore saved value if present
                if (Object.prototype.hasOwnProperty.call(saved, key)) {
                    if (type === "checkbox" || type === "radio") {
                        el.checked = Boolean(saved[key]);
                    } else if (saved[key] !== null && saved[key] !== undefined) {
                        el.value = saved[key];
                    }
                    el.dispatchEvent(new Event("input", { bubbles: true }));
                    el.dispatchEvent(new Event("change", { bubbles: true }));
                }

                const saveField = () => {
                    const current = readState();
                    if (type === "checkbox" || type === "radio") {
                        current[key] = el.checked;
                    } else {
                        current[key] = el.value;
                    }
                    writeState(current);
                };

                el.addEventListener("input", saveField);
                el.addEventListener("change", saveField);
            });

            form.addEventListener("submit", () => {
                const current = readState();
                fields.forEach((el, fieldIdx) => {
                    const key = getFieldKey(el, `${formIdx}:${fieldIdx}`);
                    if (key) delete current[key];
                });
                writeState(current);
            });
        });
    });

    window.GromarkState = {
        POS_KEY,
        clearPageState,
        clearAllGromarkState,
    };
})();
