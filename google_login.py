"""Connexion avec Google (OAuth2) — module partagé par les applis de l'association.

Ce fichier est copié tel quel dans chaque appli. Il ne fait que vérifier QUI est la
personne (adresse Gmail confirmée par Google). Les droits (admin, trésorier…) restent
gérés par chaque appli, d'après cette adresse.

Variables d'environnement (Railway) :
    GOOGLE_CLIENT_ID, GOOGLE_CLIENT_SECRET   identifiants créés dans Google Cloud
    GOOGLE_REDIRECT_BASE                     (facultatif) ex. https://dole2028.fr — à renseigner
                                             seulement si l'adresse de retour calculée est fausse

Si GOOGLE_CLIENT_ID / GOOGLE_CLIENT_SECRET sont absents, le bouton Google n'apparaît pas et
la connexion existante continue de fonctionner comme avant.

Utilisation dans une appli :
    from google_login import init_google_login
    init_google_login(app, on_login=ma_fonction)       # ma_fonction(email, nom) -> réponse Flask ou None
Dans le gabarit de connexion :
    {% if google_enabled %}<a href="{{ google_login_url }}">Se connecter avec Google</a>{% endif %}
"""
import json
import os
import secrets
import urllib.error
import urllib.parse
import urllib.request

from flask import Blueprint, current_app, flash, redirect, request, session, url_for

AUTH_URL = "https://accounts.google.com/o/oauth2/v2/auth"
TOKEN_URL = "https://oauth2.googleapis.com/token"
USERINFO_URL = "https://openidconnect.googleapis.com/v1/userinfo"


def google_enabled():
    return bool(os.environ.get("GOOGLE_CLIENT_ID") and os.environ.get("GOOGLE_CLIENT_SECRET"))


def emails_env(nom):
    """Lit une variable Railway contenant des adresses séparées par des virgules."""
    brut = os.environ.get(nom, "").replace(";", ",").replace("\n", ",")
    return {e.strip().lower() for e in brut.split(",") if e.strip()}


def _post_json(url, data):
    req = urllib.request.Request(url, data=urllib.parse.urlencode(data).encode(), method="POST",
                                 headers={"Content-Type": "application/x-www-form-urlencoded"})
    with urllib.request.urlopen(req, timeout=15) as r:
        return json.loads(r.read().decode())


def _get_json(url, token):
    req = urllib.request.Request(url, headers={"Authorization": "Bearer " + token})
    with urllib.request.urlopen(req, timeout=15) as r:
        return json.loads(r.read().decode())


def fetch_userinfo(code, redirect_uri):
    """Échange le code reçu de Google contre l'identité de la personne (e-mail, nom)."""
    jeton = _post_json(TOKEN_URL, {
        "code": code,
        "client_id": os.environ["GOOGLE_CLIENT_ID"],
        "client_secret": os.environ["GOOGLE_CLIENT_SECRET"],
        "redirect_uri": redirect_uri,
        "grant_type": "authorization_code",
    })
    return _get_json(USERINFO_URL, jeton["access_token"])


def _redirect_uri():
    """Adresse de retour envoyée à Google (doit être déclarée à l'identique dans Google Cloud)."""
    chemin = url_for("google_login.google_callback")          # inclut le préfixe si l'appli est montée
    base = os.environ.get("GOOGLE_REDIRECT_BASE", "").rstrip("/")
    if base:
        return base + chemin
    schema = request.headers.get("X-Forwarded-Proto", request.scheme).split(",")[0].strip()
    hote = request.headers.get("X-Forwarded-Host", request.host).split(",")[0].strip()
    return f"{schema}://{hote}{chemin}"


def _suivant_sur(cible):
    """N'accepte qu'un chemin interne à l'appli (pas de redirection vers un autre site)."""
    if cible and cible.startswith("/") and not cible.startswith("//") and "\\" not in cible:
        return cible
    return None


def init_google_login(app, on_login, login_endpoint="login", refus=None, categorie_erreur="danger"):
    """Ajoute /auth/google et /auth/google/callback à l'appli.

    on_login(email, nom) décide qui entre : elle ouvre la session et renvoie une réponse
    Flask (redirection), ou renvoie None si cette adresse n'est pas autorisée.
    refus : message affiché dans ce cas (par défaut : demander à l'administrateur).
    categorie_erreur : catégorie flash des messages d'erreur ("danger", "err", "error"… selon l'appli).
    """
    bp = Blueprint("google_login", __name__)

    @bp.route("/auth/google")
    def google_start():
        if not google_enabled():
            flash("La connexion Google n'est pas configurée.", categorie_erreur)
            return redirect(url_for(login_endpoint))
        session["google_state"] = secrets.token_urlsafe(24)
        session["google_next"] = _suivant_sur(request.args.get("next")) or ""
        params = {
            "client_id": os.environ["GOOGLE_CLIENT_ID"],
            "redirect_uri": _redirect_uri(),
            "response_type": "code",
            "scope": "openid email profile",
            "state": session["google_state"],
            "prompt": "select_account",
        }
        return redirect(AUTH_URL + "?" + urllib.parse.urlencode(params))

    @bp.route("/auth/google/callback")
    def google_callback():
        attendu = session.pop("google_state", None)
        suivant = session.pop("google_next", "")
        if request.args.get("error") or not attendu or request.args.get("state") != attendu \
                or not request.args.get("code"):
            flash("Connexion Google annulée ou expirée. Réessayez.", categorie_erreur)
            return redirect(url_for(login_endpoint))
        try:
            info = fetch_userinfo(request.args["code"], _redirect_uri())
        except (urllib.error.URLError, KeyError, ValueError):
            current_app.logger.exception("Échec de la connexion Google")
            flash("Impossible de joindre Google. Réessayez dans un instant.", categorie_erreur)
            return redirect(url_for(login_endpoint))
        email = (info.get("email") or "").strip().lower()
        if not email or not info.get("email_verified"):
            flash("Google n'a pas confirmé votre adresse e-mail.", categorie_erreur)
            return redirect(url_for(login_endpoint))
        nom = (info.get("name") or "").strip()
        reponse = on_login(email, nom)
        if reponse is None:
            flash(refus or f"Le compte {email} n'a pas accès à cette application. "
                  "Demandez à l'administrateur de l'ajouter.", categorie_erreur)
            return redirect(url_for(login_endpoint))
        if suivant and getattr(reponse, "status_code", 0) in (301, 302, 303, 307, 308):
            return redirect(suivant)
        return reponse

    app.register_blueprint(bp)

    @app.context_processor
    def _google_ctx():
        actif = google_enabled()
        suivant = _suivant_sur(request.args.get("next")) if request else None
        return {
            "google_enabled": actif,
            "google_login_url": url_for("google_login.google_start", next=suivant) if actif else "",
        }
