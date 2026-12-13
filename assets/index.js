document.addEventListener("DOMContentLoaded", () => {
    const sidebar = document.getElementById("app-sidebar");
    if (!sidebar) return;

    const currentPage = window.location.pathname.split("/").pop() || "index.html";

    const navGroups = [
        {
            title: "Dashboard",
            links: [
                { name: "Main Hub", href: "index.html" },
                { name: "Blog", href: "blog.html" }
            ]
        },
        {
            title: "Document Tools",
            links: [
                { name: "Word to PDF", href: "word-to-pdf.html" },
                { name: "PDF to Word", href: "pdf-to-word.html" },
                { name: "PowerPoint to PDF", href: "powerpoint-to-pdf.html" },
                { name: "PDF to PowerPoint", href: "pdf-to-powerpoint.html" }
            ]
        },
        {
            title: "Image Tools",
            links: [
                { name: "Image Resizer", href: "image-resizer.html" },
                { name: "Image Attach & Merger", href: "image-merge.html" },
                { name: "Images to PDF", href: "images-to-pdf.html" },
                { name: "PDF to Images", href: "pdf-to-images.html" }
            ]
        }
    ];

    sidebar.innerHTML = `
        <h2>HyperEngine v5.0</h2>
        ${navGroups.map(group => `
            <div class="nav-group">
                <div class="nav-group-title">${group.title}</div>
                ${group.links.map(link => `
                    <a href="${link.href}" class="nav-btn ${currentPage === link.href ? "active" : ""}">
                        ${link.name}
                    </a>
                `).join("")}
            </div>
        `).join("")}
    `;
});

function logAction(msg) {
    const consoleEl = document.getElementById("log-console");
    if (consoleEl) {
        consoleEl.innerHTML += `<br>&gt; ${msg}`;
        consoleEl.scrollTop = consoleEl.scrollHeight;
    }
}
