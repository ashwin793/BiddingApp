function preparePortrait() {
    const photo = document.querySelector(".portrait img");
    if (!photo) return;

    // Reveal initials for a missing photo or a one-pixel placeholder.
    const checkPhoto = () => { photo.hidden = photo.naturalWidth <= 1; };
    if (photo.complete) checkPhoto();
    else {
        photo.addEventListener("load", checkPhoto);
        photo.addEventListener("error", checkPhoto);
    }
}

preparePortrait();

const toggle = document.querySelector(".screen-toggle");
toggle.hidden = !document.fullscreenEnabled;
toggle.addEventListener("click", () => {
    if (document.fullscreenElement) document.exitFullscreen();
    else document.documentElement.requestFullscreen();
});
document.addEventListener("fullscreenchange", () => {
    toggle.title = document.fullscreenElement ? "Exit full screen" : "Enter full screen";
    toggle.setAttribute("aria-label", toggle.title);
});

// A full document navigation exits browser full screen. Only in projector mode,
// keep the document and display the next server-rendered auction view in place.
document.addEventListener("submit", event => {
    if (!document.fullscreenElement) return;
    event.preventDefault();
    const form = event.target;
    const data = new URLSearchParams(new FormData(form));
    if (form.method === "post") {
        showView(form.action, { method: "POST", body: data });
    } else {
        showView(form.action + "?" + data);
    }
});

document.addEventListener("click", event => {
    const link = event.target.closest("a");
    if (!document.fullscreenElement || !link || link.origin !== location.origin ||
        event.ctrlKey || event.metaKey || event.shiftKey || event.altKey) return;
    event.preventDefault();
    showView(link.href);
});

async function showView(url, options) {
    const main = document.querySelector("main");
    if (main.hasAttribute("aria-busy")) return;
    main.setAttribute("aria-busy", "true");
    try {
        const response = await fetch(url, options);
        if (!response.ok) throw new Error(response.statusText);
        const next = new DOMParser().parseFromString(await response.text(), "text/html");
        const content = next.querySelector("main");
        if (!content) throw new Error("Missing auction view");

        if (!options || response.redirected) history.replaceState(null, "", response.url);
        document.title = next.title;
        document.getElementById("announcement").replaceChildren(...next.getElementById("announcement").children);
        document.querySelector("nav a")?.remove();
        const back = next.querySelector("nav a");
        if (back) toggle.before(back);
        main.replaceWith(content);
        preparePortrait();
        const focusTarget = content.querySelector(".validation-summary-errors") || content.querySelector("h1[tabindex]");
        focusTarget?.focus({ preventScroll: true });
        window.scrollTo(0, 0);
    } catch {
        main.removeAttribute("aria-busy");
        // Never automatically replay a sale when the response is uncertain.
        window.alert(options
            ? "Could not confirm the result. Check Players.xlsx before trying again."
            : "Could not load the page. Please try again.");
    }
}
