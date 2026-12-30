# Certificat d'essai

`cert.pem` et `key.pem` forment un certificat auto-signé jetable, au nom de `127.0.0.1`, valable jusqu'en 2036. Les tests s'en servent pour la liaison chiffrée :

- `tests/test_api.py` le donne au proxy pour qu'il serve en TLS, et le fait confiance pour s'y connecter ;
- `tests/test_com.py` le présente à l'adaptateur COM, qui le refuse car aucune autorité de Windows ne le connaît.

**Ce n'est pas un secret** : il ne protège rien et ne donne accès à rien. Ne jamais s'en servir ailleurs que dans les tests. Le certificat d'un vrai service va dans `tls/`, que le dépôt ignore.
