const modal = document.getElementById('bookingModal');
const openButtons = document.querySelectorAll('.book-open');
const closeButton = document.querySelector('.modal-close');
const form = document.getElementById('bookingForm');
const status = document.getElementById('formStatus');
const menuToggle = document.querySelector('.menu-toggle');
const navLinks = document.getElementById('navLinks');

function openModal(selectedClass) {
  modal.classList.add('open');
  document.body.style.overflow = 'hidden';
  if (selectedClass) form.elements.experience.value = selectedClass;
  form.elements.name.focus();
}

function closeModal() {
  modal.classList.remove('open');
  document.body.style.overflow = '';
  status.textContent = '';
}

openButtons.forEach((button) => button.addEventListener('click', () => openModal(button.dataset.class)));
closeButton.addEventListener('click', closeModal);
modal.addEventListener('click', (event) => { if (event.target === modal) closeModal(); });
document.addEventListener('keydown', (event) => { if (event.key === 'Escape' && modal.classList.contains('open')) closeModal(); });

form.addEventListener('submit', (event) => {
  event.preventDefault();
  status.textContent = 'Thanks! Your request is ready to be reviewed by the Clayhouse team.';
  const submitButton = form.querySelector('button[type="submit"]');
  submitButton.disabled = true;
  setTimeout(() => { form.reset(); submitButton.disabled = false; }, 1500);
});

menuToggle.addEventListener('click', () => {
  const isOpen = navLinks.classList.toggle('open');
  menuToggle.setAttribute('aria-expanded', String(isOpen));
});

navLinks.querySelectorAll('a').forEach((link) => link.addEventListener('click', () => {
  navLinks.classList.remove('open');
  menuToggle.setAttribute('aria-expanded', 'false');
}));
