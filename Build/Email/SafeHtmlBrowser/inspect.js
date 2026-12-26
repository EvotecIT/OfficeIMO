// Runs in the browser after a page was loaded. Lists what could still act, whether or not it did.
() => {
    const found = [];
    const active = new Set(["SCRIPT", "IFRAME", "FRAME", "FRAMESET", "OBJECT", "EMBED", "APPLET", "BASE", "PORTAL", "FENCEDFRAME", "TEMPLATE", "FORM"]);
    const addresses = /^(href|xlink:href|src|srcdoc|action|formaction|data|codebase|from|to|by|values|background|poster)$/i;
    const visit = root => {
        for (const element of root.querySelectorAll("*")) {
            const name = element.localName;
            if (active.has(element.tagName.toUpperCase())) found.push("element " + name);
            if (element.shadowRoot) { found.push("shadow root in " + name); visit(element.shadowRoot); }
            for (const attribute of element.attributes) {
                if (/^on/i.test(attribute.name)) found.push(name + " " + attribute.name);
                // Sends a request when the link is followed, which this check does not do.
                if (/^(a|area)$/i.test(name) && /^ping$/i.test(attribute.name) && attribute.value.trim()) found.push(name + " ping");
                // The address parser of the browser drops control characters and spaces before the scheme.
                const value = attribute.value.replace(/[\u0000-\u0020]/g, "").toLowerCase();
                if (addresses.test(attribute.name) && /^(javascript|vbscript|livescript|mocha):/.test(value)) found.push(name + " " + attribute.name + "=" + value.slice(0, 40));
                if (/^(href|xlink:href|action|formaction)$/i.test(attribute.name) && /^data:/.test(value) && /^(a|area|form|button|input)$/i.test(name)) found.push(name + " " + attribute.name + "=data:");
            }
        }
    };
    visit(document);
    return found;
}
