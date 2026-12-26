function getShareUrl() {
  return (new URLSearchParams(window.location.search).get('shareUrl') || '').trim();
}

function isValidShareUrl(value) {
  try {
    const url = new URL(value);
    return url.protocol === 'https:' && !url.username && !url.password;
  } catch {
    return false;
  }
}

function requestShareUrl() {
  const value = getShareUrl();
  const form = document.getElementById('share-url-form');
  if (isValidShareUrl(value)) {
    form.hidden = true;
    return value;
  }

  form.hidden = false;
  document.getElementById('share-url-input').value = value;
  document.getElementById('share-url-error').textContent =
    value ? 'Enter a valid HTTPS share URL.' : '';
  return null;
}

function setupShareUrlForm() {
  document.getElementById('share-url-form').addEventListener('submit', (event) => {
    event.preventDefault();
    const input = document.getElementById('share-url-input');
    const value = input.value.trim();
    if (!isValidShareUrl(value)) {
      document.getElementById('share-url-error').textContent = 'Enter a valid HTTPS share URL.';
      input.focus();
      return;
    }

    const pageUrl = new URL(window.location.href);
    pageUrl.searchParams.set('shareUrl', value);
    window.location.assign(pageUrl.href);
  });
}
