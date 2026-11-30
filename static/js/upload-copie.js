/*
 * Copie en mémoire du fichier choisi dans un champ <input type="file">.
 *
 * Sur téléphone (Android surtout), un fichier pris dans Google Drive, dans
 * Téléchargements ou encore ouvert dans Excel peut « changer » entre le moment
 * où on le choisit et l'envoi du formulaire. Le navigateur refuse alors
 * l'envoi avec l'erreur ERR_UPLOAD_FILE_CHANGED.
 *
 * On lit donc le fichier dès qu'il est choisi et on remplace le contenu du
 * champ par cette copie : c'est elle qui part avec le formulaire.
 *
 * À inclure juste après le champ fichier :
 *   <script src="{{ url_for('static', filename='js/upload-copie.js') }}"></script>
 */
(function () {
  document.querySelectorAll('input[type="file"]:not([data-copie-memoire])').forEach(function (input) {
    input.setAttribute('data-copie-memoire', '1');

    input.addEventListener('change', async function () {
      if (!input.files || !input.files.length) return;
      var original = input.files[0];
      var boutons = input.form ? input.form.querySelectorAll('[type="submit"]') : [];
      var message = input.parentNode.querySelector('.upload-copie-erreur');
      if (message) message.remove();

      boutons.forEach(function (b) { b.disabled = true; });
      try {
        var contenu = await original.arrayBuffer();
        if (contenu.byteLength === 0) throw new Error('fichier vide');
        var copie = new File([contenu], original.name, {
          type: original.type || 'application/octet-stream',
          lastModified: Date.now()
        });
        try {
          var dt = new DataTransfer();
          dt.items.add(copie);
          input.files = dt.files;          // ne redéclenche pas « change »
        } catch (e) { /* navigateur ancien : on garde le fichier d'origine */ }
        boutons.forEach(function (b) { b.disabled = false; });
      } catch (e) {
        input.value = '';
        boutons.forEach(function (b) { b.disabled = true; });
        var p =document.createElement('div');
        p.className = 'upload-copie-erreur';
        p.style.cssText = 'margin-top:8px;font-size:13px;color:#b02a37;font-weight:600;';
        p.textContent = '⚠️ Impossible de lire ce fichier. Fermez-le dans Excel ou Drive, ' +
                        'enregistrez-le sur le téléphone puis choisissez-le à nouveau.';
        input.insertAdjacentElement('afterend', p);
      }
    });
  });
})();
