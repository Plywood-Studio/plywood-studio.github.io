// Where applications are sent: the web app URL from google-apps-script/Code.gs.
// If this is emptied, the form checks answers but sends nothing.
const ENDPOINT = 'https://script.google.com/macros/s/AKfycbyAY6xwgcG1czeLeo-I9rHNBwH6bKAGzsQ3cplBIBPHcwKjUwVUgDh-zk5tQkpX17MQ/exec';

{
  const form = document.getElementById('apply');
  const status = document.getElementById('status');
  const send = document.getElementById('send');
  // The claude.ai preview can't send to other sites, so it only checks answers.
  const preview = !ENDPOINT || location.hostname.endsWith('.claudeusercontent.com');
  // Not crypto.randomUUID(), which is missing when the page is opened over plain http.
  const newId = () => [...crypto.getRandomValues(new Uint8Array(16))].map(n => n.toString(16).padStart(2, '0')).join('');
  let applicationId = newId();

  // Show the follow-up box for "self-describe", "referred by" and "other".
  const reveal = () => form.querySelectorAll('[data-reveals]').forEach(input => {
    const box = document.getElementById(input.dataset.reveals);
    box.hidden = !input.checked;
    box.querySelector('input').disabled = !input.checked;
  });
  form.addEventListener('change', reveal);
  reveal();

  const tour = document.getElementById('tour');
  // The script sends the booking link back once an application is saved, so it isn't in this public code.
  const say = (text, tourUrl) => {
    if (tourUrl) document.getElementById('tour-link').href = tourUrl;
    tour.hidden = !tourUrl;
    status.textContent = text; status.hidden = false; status.focus();
  };

  form.addEventListener('submit', async event => {
    event.preventDefault();
    if (preview) {
      say('Every required answer is filled in. This is a preview, so nothing was sent. On the live site, a "Book a tour" button appears here after someone applies.');
      return;
    }
    send.disabled = true;
    try {
      const answers = new URLSearchParams(new FormData(form));
      answers.set('application_id', applicationId); // Unchanged on a retry, so it is saved once.
      const reply = await fetch(ENDPOINT, { method: 'POST', body: answers });
      const result = await reply.json();
      if (!result.ok) throw new Error(result.error);
      form.reset();
      applicationId = newId();
      reveal();
      say('Thank you. We have your application. ' + (result.tour ? 'Next, book your tour of Plywood Place.' : 'Our team will be in touch.'), result.tour);
    } catch (error) {
      console.error(error);
      say("Your application didn't go through. Your answers are still here, so please try again.");
    }
    send.disabled = false;
  });
}
