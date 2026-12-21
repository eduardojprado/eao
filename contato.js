/* Formulario EAO / Formspree / reCAPTCHA */
(() => {
  const form = document.getElementById('formulario-contato');
  const feedback = document.getElementById('contato-resultado');
  const button = form && form.querySelector('button[type="submit"]');
  const captcha = form && form.querySelector('.g-recaptcha');
  if (!form || !feedback || !button) return;

  function feedbackMostrar(texto, isErro) {
    feedback.textContent = texto;
    feedback.classList.toggle('contato-resultado--erro', Boolean(isErro));
    feedback.classList.toggle('contato-resultado--sucesso', !isErro && Boolean(texto));
  }
  form.addEventListener('submit', async (event) => {
    event.preventDefault();
    if (!form.reportValidity()) return;
    // A chave pública precisa ser cadastrada no Google e a secreta no Formspree.
    const siteKey = captcha ? captcha.dataset.sitekey : '';
    const chavePendente = !siteKey || siteKey === 'CHAVE_PUBLICA_RECAPTCHA_V2';
    if (chavePendente) {
      feedbackMostrar('O reCAPTCHA ainda precisa de configuração. Por favor, tente novamente após a ativação.', true);
      return;
    }
    if (typeof window.grecaptcha === 'undefined' || !window.grecaptcha.getResponse()) {
      feedbackMostrar('Marque a opção “Não sou um robô” para continuar.', true);
      return;
    }
    button.disabled = true;
    const labelAntes = button.textContent;
    button.textContent = 'ENVIANDO...';
    feedbackMostrar('Enviando sua mensagem...', false);
    try {
      const response = await fetch(form.action, {
        method: 'POST',
        body: new FormData(form),
        headers: { Accept: 'application/json' }
      });
      if (!response.ok) throw new Error('Falha no envio');
      form.reset();
      window.grecaptcha.reset();
      feedbackMostrar('Mensagem enviada com sucesso! Obrigado pelo contato.', false);
    } catch (err) {
      feedbackMostrar('Não foi possível enviar agora. Verifique os dados e tente novamente.', true);
      if (typeof window.grecaptcha !== 'undefined') window.grecaptcha.reset();
    } finally {
      button.disabled = false;
      button.textContent = labelAntes;
    }
  });
})();
