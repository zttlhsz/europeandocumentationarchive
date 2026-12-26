export function initTheme() {
    const themeToggle = document.getElementById('themeToggle');
    document.body.classList.add('light-theme');

    const icon = themeToggle?.querySelector('i');
    icon?.classList.toggle('ri-moon-clear-line', true);
    icon?.classList.toggle('ri-sun-line', false);

    if (!themeToggle) return;

    themeToggle.addEventListener('click', () => {
        document.body.classList.toggle('light-theme');

        if (icon) {
            icon.classList.toggle('ri-moon-clear-line', document.body.classList.contains('light-theme'));
            icon.classList.toggle('ri-sun-line', !document.body.classList.contains('light-theme'));
        }
    });
}
