// Where applications are sent. While this is empty the form checks answers but sends nothing.
const ENDPOINT = '';

{
  const form = document.getElementById('apply');
  const status = document.getElementById('status');
  const send = document.getElementById('send');

  // Show the follow-up box for "self-describe", "referred by" and "other".
  const reveal = () => form.querySelectorAll('[data-reveals]').forEach(input => {
    const box = document.getElementById(input.dataset.reveals);
    box.hidden = !input.checked;
    box.querySelector('input').disabled = !input.checked;
  });
  form.addEventListener('change', reveal);
  reveal();

  const say = text => { status.textContent = text; status.hidden = false; status.focus(); };

  form.addEventListener('submit', async event => {
    event.preventDefault();
    if (!ENDPOINT) {
      say('Every required answer is filled in. This is a preview, so nothing was sent.');
      return;
    }
    send.disabled = true;
    try {
      const reply = await fetch(ENDPOINT, { method: 'POST', body: new FormData(form), headers: { Accept: 'application/json' } });
      if (!reply.ok) throw new Error(reply.status);
      form.reset();
      reveal();
      say('Thank you. We have your application, and our team will be in touch to set up an interview.');
    } catch {
      say("Your application didn't go through. Your answers are still here, so please try again.");
    }
    send.disabled = false;
  });
}
