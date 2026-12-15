function copyText(button, s, grid = false) {
    const originalText = button.textContent;
    var text = s.replaceAll(';', '\n');
    if (grid) {
        text = text.replaceAll(',', '\t\t\t');
    }
    navigator.clipboard.writeText(text).then(() => {
        button.textContent = "✔️ Copied";
        setTimeout(() => {
            button.textContent = originalText;
        }, 2000);
    });
}
function toggleCard(header) {
    const card = header.closest('.card');
    card.classList.toggle('collapsed');
}

