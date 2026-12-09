const toggle = document.querySelector('.menu-toggle');
const navigation = document.getElementById('navigation');
// Preserve links to the former single-page sections.
if (location.pathname === '/' || location.pathname === '/index.html') {
  const legacy = { '#contact': '/contact.html', '#projects': '/vertex-lab.html', '#process': '/services.html' };
  if (legacy[location.hash]) location.replace(legacy[location.hash]);
}
function closeMenu() { navigation?.classList.remove('open'); toggle?.setAttribute('aria-expanded', 'false'); }
toggle?.addEventListener('click', () => {
  const open = toggle.getAttribute('aria-expanded') !== 'true';
  toggle.setAttribute('aria-expanded', String(open));
  navigation?.classList.toggle('open', open);
});
document.addEventListener('keydown', event => { if (event.key === 'Escape') { closeMenu(); toggle?.focus(); } });
navigation?.addEventListener('click', event => { if (event.target.closest('a')) closeMenu(); });
window.matchMedia('(min-width: 721px)').addEventListener('change', closeMenu);
document.querySelectorAll('[data-year]').forEach(element => { element.textContent = new Date().getFullYear(); });
