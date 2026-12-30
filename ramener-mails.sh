#!/bin/bash
# Ramener-mails 0.1 : recopie le courrier de la messagerie de secours mailcow vers Microsoft 365.
# Les messages arrivent dans un dossier à part de chaque boîte. Rien n'est supprimé, ni d'un côté ni de l'autre.
# Créé par gabinhocity, https://www.gabinhocity.eu/
#
#   ./ramener-mails.sh --lister                 boîtes et nombre de messages à copier
#   ./ramener-mails.sh --simulation             ce qui serait copié
#   ./ramener-mails.sh                          copie toutes les boîtes
#   ./ramener-mails.sh claire@exemple.fr        copie seulement cette boîte
#
# Se lance en root sur le serveur mailcow. Réglages dans retour.conf, à côté du script.
set -u -o pipefail
ICI=$(cd "$(dirname "$0")" && pwd)
MAILCOW=/opt/mailcow-dockerized
DOSSIER="Courrier de secours"
HOTE=outlook.office365.com
TENANT= APPLICATION= SECRET=
[ -f "$ICI/retour.conf" ] || { echo "Il manque $ICI/retour.conf"; exit 1; }
. "$ICI/retour.conf"

MODE=copie; BOITES=()
for a in "$@"; do case $a in
  --lister) MODE=lister;; --simulation) MODE=simulation;;
  *@*) BOITES+=("${a,,}");; *) echo "Option inconnue : $a"; exit 1;; esac; done

cd "$MAILCOW" || exit 1
dans() { docker compose exec -T dovecot-mailcow "$@" </dev/null; }
JOURNAL="$ICI/ramener-mails-$(date +%Y%m%d-%H%M%S).log"
umask 077

# dossiers laissés de côté : corbeille, indésirables, brouillons, boîtes partagées vues par un membre
EXCLURE='^(Trash|Junk|Drafts|Shared|Public)(/|$)'

compter() { # messages des dossiers qui seront copiés, sans le dossier de destination
  dans doveadm -f tab mailbox status -u "$1" messages '*' 2>/dev/null |
    awk -F'\t' -v ex="$EXCLURE" -v d="$DOSSIER" 'NR>1 && $1 !~ ex && index($1,d)!=1 {n+=$2} END {print n+0}'
}

[ ${#BOITES[@]} -gt 0 ] || mapfile -t BOITES < <(dans doveadm user '*' | tr -d '\r' | grep '@' | grep -v '@mailcow.local$' | sort)
[ ${#BOITES[@]} -gt 0 ] || { echo "Aucune boîte trouvée dans mailcow."; exit 1; }

if [ $MODE = lister ]; then
  for b in "${BOITES[@]}"; do n=$(compter "$b") || n=illisible; printf '%9s  %s\n' "$n" "$b"; done; exit
fi

jeton() { # le jeton de Microsoft dure environ une heure : un nouveau par boîte
  local r
  # le retour à la ligne ajouté par l'éditeur de texte ne fait pas partie du secret
  r=$(tr -d '\r\n' < "$SECRET" | curl -sS --max-time 30 "https://login.microsoftonline.com/$TENANT/oauth2/v2.0/token" \
    --data-urlencode "client_id=$APPLICATION" --data-urlencode "client_secret@-" \
    -d grant_type=client_credentials --data-urlencode "scope=https://outlook.office365.com/.default")
  jq -r '.access_token // empty' <<<"$r"
  jq -r '.error_description // empty' <<<"$r" 2>/dev/null | head -1 >&2
}

T=$(dans mktemp -d /tmp/retour.XXXXXX | tr -d '\r')
trap 'dans rm -rf "$T"' EXIT
# compte maître interne de mailcow, celui de ses propres tâches de synchronisation
dans sh -c "cut -d: -f2- /etc/sogo/sieve.creds > $T/maitre; chmod 600 $T/maitre"
MAITRE=$(dans cut -d: -f1 /etc/sogo/sieve.creds | tr -d '\r')

ok=0; ko=0; vides=0
for b in "${BOITES[@]}"; do
  # une boîte illisible est un échec, pas une boîte vide
  if ! n=$(compter "$b"); then ko=$((ko+1)); echo "$b : boîte illisible dans mailcow"; continue; fi
  if [ "$n" = 0 ]; then vides=$((vides+1)); continue; fi
  if [ -n "${ESSAI_MOT_DE_PASSE:-}" ]; then # essai vers un serveur IMAP ordinaire
    printf %s "$ESSAI_MOT_DE_PASSE" | docker compose exec -T dovecot-mailcow sh -c "umask 077; cat > $T/dest"
    AUTH2=(--passfile2 "$T/dest")
  else
    j=$(jeton)
    [ -n "$j" ] || { echo "Microsoft refuse de donner un jeton : vérifiez TENANT, APPLICATION et le secret."; exit 1; }
    printf '%s\n' "$j" | docker compose exec -T dovecot-mailcow sh -c "umask 077; cat > $T/dest"
    AUTH2=(--authmech2 XOAUTH2 --oauthaccesstoken2 "$T/dest")
  fi
  SEC=(); [ $MODE = simulation ] && SEC=(--dry)
  printf '%-40s %5s message(s) ... ' "$b" "$n"
  s=$(dans imapsync --host1 localhost --port1 143 --notls1 --user1 "$b*$MAITRE" --passfile1 "$T/maitre" \
      --host2 "$HOTE" --port2 993 --ssl2 --sslargs2 SSL_verify_mode=1 --sslargs2 SSL_verifycn_scheme=imap --sslargs2 "SSL_verifycn_name=$HOTE" ${ESSAI_CA:+--sslargs2 "SSL_ca_file=$ESSAI_CA"} --timeout 60 --user2 "$b" "${AUTH2[@]}" \
      --exclude "$EXCLURE" --exclude "^$DOSSIER" \
      --regextrans2 "s,^INBOX\$,$DOSSIER/Re&AOc-us," --regextrans2 "s,^Sent\$,$DOSSIER/Envoy&AOk-s," \
      --regextrans2 "s,^(?!$DOSSIER)(.+)\$,$DOSSIER/\$1," \
      --addheader --nofoldersizes --nofoldersizesatend --nolog --noreleasecheck --tmpdir "$T" "${SEC[@]}" 2>&1)
  c=$?; { echo "===== $b"; echo "$s"; } >> "$JOURNAL"
  copies=$(sed -n 's/^Messages transferred *: *//p' <<<"$s" | awk '{print $1}')
  if [ $c = 0 ]; then ok=$((ok+1)); [ $MODE = simulation ] && echo "connexion réussie, au plus $n à copier" || echo "${copies:-?} copié(s)"
  else ko=$((ko+1)); echo "ÉCHEC (code $c), voir le journal"
    [ $c = 162 ] && echo "    Microsoft refuse l'accès à la boîte. Si vous venez de lancer Preparer-Retour.ps1, attendez une dizaine de minutes et recommencez."; fi
done
echo "Terminé : $ok boîte(s) traitée(s), $vides vide(s), $ko en échec. Journal : $JOURNAL"
[ $ko = 0 ]
