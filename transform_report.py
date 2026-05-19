#!/usr/bin/env python3
"""
KB Fraud Activity Log Viewer - Transformace Kibana exportu
Prevede technicky CSV export z Kibany na citelny Excel report pro Fraud tym, soudy a policii.

Pouziti:
    python3 transform_report.py <vstupni_kibana_export.csv> [vystupni_report.xlsx]

Pokud vystupni soubor neni zadan, vytvori se ve stejne slozce jako vstup s priponou _REPORT.xlsx
"""

import sys
import os
import re
import json
import csv
from datetime import datetime

try:
    import openpyxl
    from openpyxl.styles import (
        Font, PatternFill, Alignment, Border, Side
    )
    from openpyxl.utils import get_column_letter
except ImportError:
    print("CHYBA: Knihovna openpyxl neni nainstalovana.")
    print("Spustte: pip install openpyxl")
    sys.exit(1)

# ─── CODEBOOK: preklad kodu auditni udalosti ─────────────────────────────────
# Zdroj: KB interni codebook (Excel) — nacteno primo ze souboru, bez rucni upravy
CODEBOOK = {
    "AU0003": "Provolani sluzby EVOCH",
    "AU0004": "Predani dat BankID v ramci KYC sluzby",
    "AU0005": "Provolani ISZR",
    "AU0006": "Predani dat BankID v ramci Userinfo sluzby",
    "AU0007": "Vygenerovani notifikace pro BankID (notifikace se generuje v okamziku zmeny dat klienta, napr. zmena tel. cisla, adresy,...)",
    "AU0008": "Zmena notifikacniho zaznamu (v pripade identifikace dalsi zmeny na klientovi)",
    "AU0009": "Zruseni notifikacniho zaznamu (napr. v pripade odchodu klienta z KB)",
    "AU001": "Prihlaseni",
    "AU0010": "Ziskani dat z AIS",
    "AU0011": "Zmena dat v AIS",
    "AU0012": "Zruseni zaznamu v AIS",
    "AU0013": "Odeslani notifikace do Kafky",
    "AU0014": "Neuspesne volani AIS",
    "AU0015": "Ulozeni dat",
    "AU0016": "Neuspesne volani AIS BULK",
    "AU001A": "Prihlaseni 10Y",
    "AU001B": "Prihlaseni 15Y",
    "AU002": "Odhlaseni",
    "AU0025Z": "Podpis dokumentu archivalie",
    "AU003": "Autorizace TX",
    "AU003A": "Autorizace nefinancni TX (10y retence)",
    "AU003B": "Autorizace nefinancni TX (5y retence)",
    "AU003E": "Autorizace nefinancni TX (retence 10y od ukonceni)",
    "AU003E2": "Autorizace nefinancni TX (retence 20y od ukonceni)",
    "AU003F": "Autorizace financni TX (10y retence)",
    "AU004": "Aktivace metody",
    "AU005": "Zaslani aktivacniho kodu",
    "AU006": "Zalozeni identity",
    "AU006CH": "Zmena identity",
    "AU006CHFID": "Zmena na federovane identite",
    "AU006CHFIDMSDI": "Zmena na federovane identite BDI",
    "AU006CHFIDV2": "Zmena na federovane identity V2",
    "AU006FID": "Zalozeni federovane identity",
    "AU006FIDMSDI": "Zalozeni federovane identity BDI",
    "AU006FIDV2": "Zalozeni federovane identity V2",
    "AU007": "Sjednani smlouvy o elektronickych podpisech",
    "AU007A": "Vznik ucelu",
    "AU008": "Zmena kontaktniho mobilniho telefonu",
    "AU009": "Blokace metody",
    "AU010": "Zadost o odblokovani metody",
    "AU011": "Deaktivace metody",
    "AU012": "Zmena kontaktniho e-mailu",
    "AU013": "Zmena hesla pro webove aplikace",
    "AU014": "Zmena uzivatelskeho jmena",
    "AU015": "Neuspesna autentizace",
    "AU015A": "Neuspesna autentizace 10Y",
    "AU015B": "Neuspesna autentizace 15Y",
    "AU016": "Zadost o aktivaci metody",
    "AU017": "Odblokovani metody",
    "AU018": "Dohoda o ukonceni smlouvy o elektronickem podpisu",
    "AU022": "Vydani tokenu",
    "AU022A": "Autorizace vydani tokenu 10Y",
    "AU022B": "Vydani tokenu 15Y",
    "AU023": "Zahajeni cobrowsovaci session",
    "AU024": "Generovani dokumentu",
    "AU025": "Podpis dokumentu",
    "AU025A": "Podpis dokumentu 20E",
    "AU025B": "Podpis dokumentu 5E",
    "AU025C": "Podpis dokumentu 30E",
    "AU025Z": "Podpis dokumentu 100E",
    "AU026": "Zneplatneni tokenu",
    "AU027": "Overeni elektronickeho podpisu v PKI",
    "AU028": "Podepsani certifikatem KB v PKI",
    "AU029": "Dolozeni prijmu a vydaju",
    "AU030": "Pridani nebo odebrani dokumentu pro metodu APOC",
    "AU031": "Pridani identity k FID",
    "AU032": "Slouceni federovanych identit",
    "AU032MSDI": "Slouceni federovanych identit BDI",
    "AU033": "Evidence identifikacniho prostredku v NIA",
    "AU033BSI": "Zmena NIA identity",
    "AU033EXTE": "Aktualni stav dat aktivni NIA identity a jeji NIA prostredku",
    "AU033EXTI": "Aktualni stav dat ukoncene NIA identity a jeji NIA prostredku",
    "AU034": "Odebrani identity z FID",
    "AU035": "Notifikace do NIA",
    "AU035T": "Notifikace ukonceni prostredku v NIA",
    "AU036": "Povoleni service provideru",
    "AU037": "Zakazani service provideru",
    "AU038": "Odeslani smluvni dokumentace",
    "AU039": "Zmena slovniku PAAT",
    "AU040": "Rozdeleni federovane identity",
    "AU041": "Odebrani aplikace",
    "AU042": "Blokace aplikace",
    "AU043": "Zadost o odblokovani aplikace",
    "AU044": "Zadost o vymenu zarizeni",
    "AU045": "Zadost o pridani aplikace",
    "AU046": "Odblokovani barevneho kodu",
    "AU047": "Ziskani UserProfile z BankID",
    "AU048": "Blokace barevneho kodu",
    "AU049": "Overeni metody",
    "AU050": "Aktivace aplikace",
    "AU051": "Potvrzeni marketingove nabidky stavebniho sporeni",
    "AU052": "Podpis zadosti stavebniho sporeni",
    "AU053": "AU Zaslani zasifrovaneho dokumentu emailem",
    "AU054": "Ukonceni SS",
    "AU055": "Vygenerovani vypisu",
    "AU056": "Nastaveni nebo zmena PIN",
    "AU057": "Aktivace biometriky EOL",
    "AU058": "Uzivatel spustil videohovor",
    "AU059": "Uzivatel zacal chatovat",
    "AU060": "BaPo se pripojil/odpojil k chatu",
    "AU061": "Vydani dokumentu s aktivacnim QR kodem na pobocce",
    "AU062": "Odebrani aplikace",
    "AU063": "Klient identifikovan pomoci PerseId",
    "AU064": "Precteni mandatorni zpravy",
    "AU065": "Podpis prolongace stavebniho sporeni",
    "AU066": "Deaktivace metody",
    "AU990": "Zruseni Identity klienta",
    "AU990FID": "Zruseni federovane identity",
    "AU990FIDMSDI": "Zruseni federovane identity BDI",
    "AU990FIDV2": "Zruseni federovane identity V2",
    "AU991": "Uzavreni uctu",
    "AU999": "Odchod klienta z banky",
    "AUBAT001": "Import davky",
    "AUBAT002": "Autorizace davky",
    "AUBAT003": "Ulozeni davky k autorizaci",
    "AUBAT004": "Zruseni davky",
    "AUBAT005": "Zruseni platby v davce",
    "AUCOP111": "Stazeni vygenerovaneho potvrzeni platby",
    "AUCOP112": "Stazeni vygenerovaneho potvrzeni inkasa",
    "AUCOP113": "Stazeni vygenerovaneho vypisu z prehledu plateb do PDF",
    "AUDDO001": "Autorizace Prikazu k inkasu",
    "AUDDO002": "Ruseni Prikazu k inkasu",
    "AURIP011": "Autorizace domaciho prikazu k uhrade",
    "AURIP012": "Zruseni domaciho prikazu k uhrade",
    "AURIP021": "Autorizace domaciho trvaleho prikazu (create, edit)",
    "AURIP022": "Zruseni trvaleho prikazu",
    "AURIP023": "Nastaveni pozastaveni domaciho trvaleho prikazu",
    "AURIP024": "Zruseni pozastaveni domaciho trvaleho prikazu",
    "AURIP031": "Autorizace domaciho povoleni inkasa (create, edit)",
    "AURIP032": "Zruseni domaciho povoleni inkasa",
    "AURIP041": "Vytvoreni pojmenovani protistrany",
    "AURIP042": "Zruseni pojmenovani protistrany",
    "AURIP051": "Vygenerovani ad-hoc vypisu transakci z uctu",
    "AURIP061": "Vytvoreni a editace sablony tuzemske platby",
    "AURIP062": "Zruseni sablony domaci platby",
    "AURIP071": "Autorizace zahranicni platby",
    "AURIP072": "Zruseni zahranicniho prikazu k uhrade",
    "AURIP081": "Autorizace SEPA prikazu k uhrade",
    "AURIP082": "Zruseni SEPA prikazu k uhrade",
    "AURIP091": "Autorizace smeny",
    "AURIP101": "Autorizace povoleni k SIPO (create, edit)",
    "AURIP102": "Zruseni povoleni k SIPO",
    "AU_ACPO_001": "Prehled produktu a dokumentu",
    "AU_ACPO_002": "Prehled smluvnich/NPD dokumentu",
    "AU_AGG_GRANT": "Agregace uctu z jinych bank - udeleni souhlasu",
    "AU_AURUM001": "Initial company setting",
    "AU_AURUM003": "Administrator changed personal role right settings",
    "AU_AURUM004": "Administrator changed company custom limit",
    "AU_AURUM005": "Administrator sent the connection code",
    "AU_AURUM006": "Administrator confirmed the connection of the new user",
    "AU_AURUM009": "Initial company setting of self online onboarding",
    "AU_AURUM010": "Initial company setting with signature schema",
    "AU_AURUM011": "Initial signature schema",
    "AU_AURUM012": "Changed of signature schema",
    "AU_AURUM013": "Initial signature product schema",
    "AU_AURUM014": "Changed of product schema",
    "AU_BAG001": "zalozeni zastavni smlouvy",
    "AU_BAG002": "podpis zastavni smlouvy",
    "AU_BAG003": "ucinnost zastavni smlouvy",
    "AU_BAG004": "ukonceni zastavni smlouvy",
    "AU_BAG005": "zmena na zastavni smlouve - pridani ZAJPR",
    "AU_BAG006": "zmena na zastavni smlouve - odebrani ZAJPR",
    "AU_BAG007": "zmena na zastavni smlouve -pridani noveho zajisteneho uctu",
    "AU_BAG008": "zmena na zastavni smlouve -odebrani zajisteneho uctu",
    "AU_BAG009": "Vyplneni pole na vazbe - Max. hodnota ruceni",
    "AU_BAG010": "Vyplneni pole na vazbe - Zajisteni jistiny",
    "AU_BAG011": "Vyplneni pole na vazbe - Zajisteni poplatku",
    "AU_BAG012": "Vyplneni pole na vazbe m - Zajisteni uroku",
    "AU_BAG013": "Vyplneni pole na vazbe - Zavisla nemovitost",
    "AU_BAG014": "Vytvoreni noveho ZAJPRu",
    "AU_BAG015": "pridani majitele na ZAJPR",
    "AU_BAG016": "odebrani majitele ze ZAJPRu",
    "AU_BAG017": "pridani oceneni na ZAJPR",
    "AU_BAG018": "odebrani oceneni ze ZAJPRu",
    "AU_BAG019": "zmena v oceneni ze ZAJPRu typu nemovitost",
    "AU_BAG020": "zmena v oceneni ze ZAJPRu pro movitost, CP a Ostatni",
    "AU_BAG021": "ZAJPR - zmena ceny za jednotku",
    "AU_BAG022": "uzivatel se prihlasil do aplikace",
    "AU_Broker001": "Broker Jak to probehne",
    "AU_Broker002": "Broker silent autorizace zalozeni portfolia",
    "AU_Broker003": "Broker duvody nezruseni portfolia",
    "AU_Broker004": "Broker rusite - shrnuti",
    "AU_Broker005": "Broker silent autorizace zruseni portfolia",
    "AU_Broker006": "Broker vklad - shrnuti",
    "AU_Broker007": "Broker vyber - shrnuti",
    "AU_Broker008": "Broker nakupni trzni pokyn",
    "AU_Broker009": "Broker prodejni trzni pokyn",
    "AU_Broker010": "Broker nakupni limitni pokyn",
    "AU_Broker011": "Broker prodejni limitni pokyn",
    "AU_Broker012": "Broker Zruseni pokynu",
    "AU_CAAS_051": "Zobrazeni aktivacniho kodu",
    "AU_CAAS_052": "Zanik ucelu",
    "AU_CAAS_054": "Sprava zjednoduseneho prihlasovani",
    "AU_CAAS_055": "Vytvoreni konfigurace pro paat aplikaci",
    "AU_CAAS_056": "Zavedeni duvodu blokace federovane identity",
    "AU_CAAS_057": "Zruseni duvodu blokace federovane identity",
    "AU_CAAS_061": "Sprava systemovych parametru",
    "AU_CAAS_062": "AU Vymena aktivacniho kodu",
    "AU_CAAS_063": "AU Obnova hesla",
    "AU_CCI001": "Zaslani vypisu ke kreditni karte",
    "AU_CCI002": "Zruseni kreditni karty",
    "AU_CCI003": "Zruseni opravneni k uverovemu uctu kreditni karty zmocnenou osobou",
    "AU_CF001": "Prodej kontokorentu",
    "AU_CF002": "Zruseni kontokorentu",
    "AU_CLFN001": "Silent autorizace zadosti o uver",
    "AU_CLFN002": "Zobrazeni shrnuti pred podpisem smluvni dokumentace",
    "AU_CLS001": "Logovani vytvoreni splaceni uveru",
    "AU_CLS002": "Logovani dokonceni splaceni uveru",
    "AU_CLS003": "Logovani vytvoreni mimoradne splatky castecne",
    "AU_CLS004": "Logovani dokonceni mimoradne splatky castecne",
    "AU_CLS005": "Vytvoreni odkladu uveru",
    "AU_CLS006": "Dokonceni odkladu uveru",
    "AU_CLS007": "Ukonceni uveru",
    "AU_CLS008": "Odstoupeni od smlouvy o spotrebitelskem uveru",
    "AU_CONAIR_001": "TRM operation",
    "AU_CONAIR_002": "Default Support Group operation",
    "AU_CS_001": "New case created",
    "AU_CS_002": "Case changed",
    "AU_CS_003": "Case changed status",
    "AU_CS_004": "Case changed type of access restriction",
    "AU_CS_005": "Case changed user restriction",
    "AU_CS_006": "Case relations changed",
    "AU_CTSX001": "Auditni log pro uzavrene obaly",
    "AU_CTSX002": "Auditni log pri pristupu mimo oteviraci dobu",
    "AU_DA001": "Logovani REGUEST/RESPON",
    "AU_DA002": "Logovani REQUEST/RESPONSE",
    "AU_DA003": "Auditni udalost pro API pro notarskou komoru",
    "AU_DIRIG001": "User has authorized (signed) new disposal rights settings",
    "AU_DIRIG002": "User has authorized (signed) removal of all disposal rights",
    "AU_DIRIG003": "Trustee has been added",
    "AU_DIRIG004": "Trustee has been removed",
    "AU_DIRIG005": "User has refused disposal rights",
    "AU_DIRIG006": "User has accepted disposal rights",
    "AU_DIRIG007": "User has authorized new custom limit",
    "AU_DIRIG008": "Changed new self employed custom limit",
    "AU_DIRIG009": "Revoked self employed custom limit",
    "AU_DIRIG010": "Revoked custom limit",
    "AU_DIRIGENT001": "Activation of proceeding",
    "AU_DIRIGENT002": "Changed of proceeding",
    "AU_DIRIGENT003": "Deactivation of proceeding",
    "AU_DOCBOX001": "Zobrazeni seznamu vsech dokumentu",
    "AU_DOCBOX002": "Zobrazeni dokumentu v kontextu produktu",
    "AU_DOCBOX003": "Zobrazeni detailu HTML dokumentu",
    "AU_DOCBOX004": "Zobrazeni detailu PDF dokumentu",
    "AU_DOCBOX005": "Vyhledani aktualne platneho a ucinneho NPD dokumentu",
    "AU_DURABLEMEDIA001": "Added record into durable media registry",
    "AU_DURABLEMEDIA002": "Terminate record within durable media registry",
    "AU_DURABLEMEDIA003": "Terminate records according to product within durable media registry",
    "AU_DURABLEMEDIA004": "Extended date of record within durable media registry",
    "AU_DURABLEMEDIA005": "Added record about NP document into durable media registry",
    "AU_DURABLEMEDIA006": "Deleted record by service request",
    "AU_DURABLEMEDIA007": "Termination of record according to client within durable media registry via event",
    "AU_DURABLEMEDIA008": "Termination of record according to product within durable media registry via event",
    "AU_DURABLEMEDIA009": "Added record into durable media registry by service request",
    "AU_DURABLEMEDIA010": "Modified record within durable media registry by service request",
    "AU_ELAN_001": "Zobrazeni NPD k pojisteni",
    "AU_ELAN_002": "Sjednani ELAN souhrn",
    "AU_EMA001": "emaCustomerExceptionUpdated",
    "AU_EMA002": "emaCustomerExceptionDeleted",
    "AU_EMA_EXCEPTION_EVENT": "Vytvoreni/zmena/zruseni vyjimky klienta",
    "AU_F5CMD001": "Get status of all nodes on all F5 of particular CAAS environment",
    "AU_F5CMD002": "Change node status of particular CAAS environment on F5",
    "AU_F5CMD003": "Change ratio of particular CAAS environment on F5",
    "AU_INSIGN001": "Akce inSign start",
    "AU_INSIGN002": "Akce inSign finish",
    "AU_ISTT_001": "Souhrn sjednavaneho produktu",
    "AU_ISTT_002": "Zobrazeni NPD k pojisteni",
    "AU_KYCDATA": "Predani KYC dat",
    "AU_LEON001": "Odeslani zadosti o business kontokorent",
    "AU_LEON004": "Odeslani zadosti o business provozni uver",
    "AU_LEON010": "Odeslani zadosti o Revolvingovy uver Business",
    "AU_LEON013": "Odeslani zadosti o Investicni uver Business",
    "AU_LIMA_S01": "Lima setter has set new calculations",
    "AU_LIMA_S02": "Lima setter has removed calculations",
    "AU_MCS_EMAIL_001": "Odeslani EMAIL notifikace MCS",
    "AU_MCS_EMAIL_002": "Odeslani EMAIL notifikace MCS",
    "AU_MCS_EMAIL_NPD_001": "Odeslani EMAIL NPD notifikace MCS",
    "AU_MCS_SMS_001": "Odeslani SMS notifikace MCS",
    "AU_MCS_SMS_002": "Odeslani SMS notifikace MCS",
    "AU_MFX001": "Realizace smeny na multimenovem uctu",
    "AU_MPHOME_023": "Uzivatel podepsal zadost o SS v aplikaci",
    "AU_MPHOME_102": "Modra CAAS identita, souhlas a vytvoreni (podpis smlouvy o pouzivani aplikace)",
    "AU_MPHOME_308": "Uzivatel podepsal zadost o cerpani uveru",
    "AU_MSC001": "Akce podepsat",
    "AU_MSC002": "Akce zobrazeni dokumentu",
    "AU_MSC003": "Akce \"odlozeni\" podpisu",
    "AU_MSC004": "Akce zobrazeni souhrnu",
    "AU_Mortgages01": "Zahajeni cerpani",
    "AU_Mortgages02": "Vytvoreni podpisoveho pripadu",
    "AU_Mortgages03": "Podepsani zadosti o cerpani",
    "AU_Mortgages04": "Ukonceni hypoteky",
    "AU_Mortgages05": "Nahrani dokumentu cerpani hypoteky",
    "AU_NCA001": "Akceptace podminek a sjednani BU NDB",
    "AU_NCA002": "Odeslani nepersonalizovane dokumentace pred akceptaci podminek",
    "AU_NCA003": "Odeslani informace o zmene smluvni dokumentace (ZSD)",
    "AU_NCA004": "Autorizace otevreni dalsiho uctu",
    "AU_NCA005": "Autorizace zruseni uctu",
    "AU_NCA006": "Logovani zobrazeni podminek u dalsiho uctu",
    "AU_NCA007": "Logovani hlasky u vyberu vlastniho cisla uctu",
    "AU_NCA008": "Logovani zustatku na uctu, ktery chce klient zavrit",
    "AU_NCA009": "Vygenerovani potvrzeni o sjednani bezneho uctu",
    "AU_NCA011": "Projeveni vule o prevod uctu z JPU",
    "AU_NCA012": "Zadani platebnich instrukci",
    "AU_NCA013": "Prijeti odpovedi z JPU",
    "AU_NCA014": "Odeslani urgence do JPU",
    "AU_NCA015": "Zruseni prichoziho switchingu v JPU",
    "AU_NCA016": "Odeslani zadosti o doplneni do JPU",
    "AU_NCA018": "Logovani zruseni uctu - umrti klienta",
    "AU_NCA019": "Logovani onboarding - zruseni uctu",
    "AU_NCA020": "Prijeti zadosti o odchozi switching",
    "AU_NCA021": "Odeslani odpovedi na odchozi switching",
    "AU_NCA022": "Zpracovani pozadavku k datu zpracovani prevodu",
    "AU_NCA023": "Ukonceni zruseni uctu",
    "AU_NCA024": "Zamitnuti odchoziho switchingu",
    "AU_NCA026": "Sjednani prvniho bezneho uctu s tarifem",
    "AU_NCA027": "Vyporadani zustatku podepsano - umrti klienta",
    "AU_NCA028": "Vyporadani zustatku provedeno - umrti klienta",
    "AU_NCA029": "Smlouva o prevodu uctu na jineho majitele potvrzena",
    "AU_NCA030": "Prevod uctu na jineho majitele proveden",
    "AU_NCA031": "Osetreni platebniho stavu uctu",
    "AU_NCA032": "Vyporadani zustatku zamitnuto - umrti klienta",
    "AU_NCA033": "Odvolani odchoziho switchingu",
    "AU_NCA034": "Projev vule o uhrade exekuce",
    "AU_NCA035": "Duchod ze zahranici",
    "AU_NCA036": "AU Display mena",
    "AU_NCA037": "AU Zadost o zakladni platebni ucet",
    "AU_NCA040": "AU Zruseni uctu - smluvni ukonceni uctu",
    "AU_NCA041": "AU Potlaceni nazvu protiuctu",
    "AU_NCA042": "Parametry uschovy",
    "AU_NCA043": "Pripad uschovy zalozen",
    "AU_NCA044": "Pripad uschovy ukoncen",
    "AU_NCA045": "AU Zruseni uctu - vyplata penez v promlceci lhute",
    "AU_NCA046": "AU Zruseni uctu - spusteno v cizim procesu",
    "AU_NCA047": "https://wiki.kb.cz/spaces/CODT/pages/1155698504/AU Email na ucastniky uschovy odeslan",
    "AU_NCA049": "AU Email prehledu trvalych plateb u odchoziho switchingu",
    "AU_NCA050": "Aktivace OPUA uctu",
    "AU_NCA051": "Zruseni OPUA uctu",
    "AU_NCA052": "Uroceni na uctu",
    "AU_NCA053": "AU Vyber dodatku pri migraci uctu",
    "AU_NCA054": "AU Email odeslani oznameni o zmene hlavni meny na migrovanem uctu",
    "AU_NCA055": "Slozeni castky pro ZK",
    "AU_NCA056": "Autorizace zmeny uctu z ZK na BU business",
    "AU_NCA057": "Zmena castky pro slozeni ZK",
    "AU_NCA058": "Prodlouzeni lhuty pro slozeni ZK",
    "AU_NCA059": "AU Migrovane specialni ucty",
    "AU_NCL001": "Prodej spotrebitelskeho uveru NCL",
    "AU_NIPO001": "Obecna auditni udalost v NIPO",
    "AU_ONB_ACTIVATION_PAYMENT_VALIDATION": "Auditovani vyhodnoceni aktivacni platby",
    "AU_ONB_ACTIVITY_DECLARATION": "Logovani Cestneho prohlaseni o cinnosti",
    "AU_ONB_ADMIN_CONSOLE_ACTION": "Logovani rucniho zasahu do procesu onboardingu provedeneho pres Admin Consoli",
    "AU_ONB_APPR_RES": "Vysledek schvalovaciho procesu klienta",
    "AU_ONB_APPR_RES_BRANCH": "Auditovani automatickeho schvalovani pro AK",
    "AU_ONB_APPR_RES_BRANCH_FOP": "Vysledek automatickeho schvalovani - AK FOP",
    "AU_ONB_APPR_RES_FOP": "Vysledek automatickeho schvalovani - online FOP",
    "AU_ONB_APPR_RES_PO": "Vysledek automatickeho schvalovani - online PO",
    "AU_ONB_AUTH_BANK_ID": "Auditovani prihlaseni pres bankId",
    "AU_ONB_CHILD_ALREADY_CLIENT": "Logovani dat ditete, ktere je jiz klientem a kteremu nastavujeme pouze vazbu na rodice",
    "AU_ONB_CONTACT_CONFIRMED": "Auditovani potvrzeni kontaktnich udaju",
    "AU_ONB_CRS": "Logovani CRS vcetne obsahu a dokumentId",
    "AU_ONB_DATA_CONFIRMED": "Auditovani potvrzeni nactenych udaju",
    "AU_ONB_KYC": "Logovani KYC vcetne obsahu CRS",
    "AU_ONB_LEGAL_PERSON_RELATED_PARTIES": "Logovani odsouhlasenych jednatelu / majitelu pri onboardingu pravnicke osoby.",
    "AU_ONB_SANCTION_QUESTIONNAIRE": "Logovani Dotazniku k mezinarodnim sankcim",
    "AU_ONB_VALIDATION_RESULT_BRANCH": "Auditovani automaticke validace identifikovaneho klienta pro AK",
    "AU_PCBS_001": "Prodej debetni karty v balicku",
    "AU_PCBS_002": "Prodej kreditni karty",
    "AU_PCBS_003": "Administrace debetni karty",
    "AU_PCBS_004": "Administrace kreditni karty",
    "AU_PCBS_005": "Zobrazeni PINu",
    "AU_PCBS_006": "Prodej debetni karty v balicku",
    "AU_PCBS_007": "Vypoved debetni karty",
    "AU_PCBS_008": "Vypoved kreditni karty",
    "AU_PCBS_009": "Stoplistace debetni karty",
    "AU_PCBS_010": "Stoplistace kreditni karty",
    "AU_PCBS_011": "Vypoved karty spolecne s uctem",
    "AU_PCBS_012": "Tokenizace karty pres KB mobilni aplikaci",
    "AU_PCBS_013": "Vypoved fakultativni doplnkove sluzby u debetni karty",
    "AU_PCBS_014": "Vypoved fakultativni doplnkove sluzby u kreditni karty",
    "AU_PCBS_015": "Predani debetni karty/PIN",
    "AU_PCBS_016": "Predani kreditni karty/PIN",
    "AU_PCBS_017": "Zamykani/odemykani tokenu",
    "AU_PCBS_018": "Vraceni karty do evidence",
    "AU_PCBS_019": "Znovuzaslani PIN",
    "AU_PCBS_020": "Prijem karty do evidence",
    "AU_PCBS_021": "Prijem PIN do evicence",
    "AU_PCBS_022": "Prevod na jinou pobocku",
    "AU_PCBS_023": "Navrat prevodu na jinou pobocku",
    "AU_PCBS_024": "Chybny prijem karty do evidence",
    "AU_PCBS_025": "Chybny prijem PIN do evicence",
    "AU_PCBS_026": "Skartace karty/PIN",
    "AU_PCBS_027": "Zmena dat na klientovi",
    "AU_PCBS_028": "Stoplistace/zruseni tokenu ke karte",
    "AU_PCBS_029": "Sjednani fakultativni doplnkove sluzby u debetni karty",
    "AU_PCBS_030": "Sjednani fakultativni doplnkove sluzby u kreditni karty",
    "AU_PCBS_031": "Migrace klienta do NDB",
    "AU_PCBS_032": "Aktivace karty",
    "AU_PCBS_033": "Zobrazení PAN a CVC/CVV",
    "AU_PCBS_034": "Reklamace karetnich transakci ke karte",
    "AU_PCBS_035": "Zmena tarifu a karet k tarifu",
    "AU_PCBS_036": "Zmena dat na uctu",
    "AU_PCBS_037": "Blokovani karetnich transakci z duvodu specifickych stavu uctu",
    "AU_PCBS_038": "Odblokovani karetnich transakci, ktere byly drive zablokovany v dusledku specifickeho stavu uctu",
    "AU_PCBS_039": "Zmena atributu/konfigurace na Karte, kterou vyvolala zmena segmentu nebo jeho prepocet",
    "AU_PCBS_040": "Blokovani novych karetnich autorizaci (migrace CM uctu)",
    "AU_PCBS_041": "Odlokovani novych karetnich autorizaci (migrace CM uctu)",
    "AU_PCBS_042": "Odebrani tokenu z karty pres KB mobilni aplikaci",
    "AU_PCBS_043": "Zmena georiskove kategorie klienta",
    "AU_PCBS_044": "Administrace tokenu karty",
    "AU_PEN001": "Odeslani NPD emailem",
    "AU_PEN002": "NPD pro zobrazeni na obrazovce",
    "AU_PEN004": "Podpis smlouvy DPS",
    "AU_PEN005": "Odstoupeni od smlouvy",
    "AU_PERM_002": "Customer is locked for migration or onboarding",
    "AU_PERM_003": "Customer is unlocked for migration or onboarding",
    "AU_PERM_C01": "Core has set new logical right(s)",
    "AU_PERM_C02": "Core has removed logical right(s)",
    "AU_PERSEID001": "Foceni predni strany OP",
    "AU_PERSEID002": "Foceni zadni strany OP",
    "AU_PERSEID003": "Foceni dalsiho dokladu",
    "AU_PERSEID004": "Nataceni videa",
    "AU_PERSEID005": "Nevalidni vzorek",
    "AU_PERSEID006": "Udeleni souhlasu",
    "AU_PERSEID007": "Inicializace ZenID SDK",
    "AU_PERSEID008": "Zobrazeni pouceni se zpracovanim osobnich udaju",
    "AU_PERSEID101": "ProcessFinishedAuditConfigured",
    "AU_PPI_001": "Zobrazeni NPD k pojisteni",
    "AU_PPI_002": "Sjednani PPI souhrn",
    "AU_PPI_003": "Zruseni PPI Souhrn",
    "AU_PPI_004": "Potvrzeni zdravotniho stavu",
    "AU_PSD2001": "Logovani REGUEST/RESPONSE",
    "AU_PSD2002": "Logovani REGUEST/RESPONSE",
    "AU_PSD2003": "API Business Suite v ramci PSD2_SERVICE_PROVIDER",
    "AU_SAI001": "Logovani zobrazeni podminek a testovaciho rezimu",
    "AU_SAI002": "Autorizace aktivace sporiciho uctu",
    "AU_SAI003": "Vygenerovani potvrzeni o aktivaci sporiciho uctu",
    "AU_SAI004": "Autorizace zruseni uctu",
    "AU_SAI005": "Logovani zustatku na uctu, ktery chce klient zavrit",
    "AU_SAI006": "Vygenerovani potvrzeni o zruseni sporiciho uctu",
    "AU_SAI007": "Autorizace aktivace sporiciho uctu v asistovanem kanale",
    "AU_SAI008": "Autorizace zruseni uctu v asistovanem kanale",
    "AU_SAI009": "Autorizace zalozeni obalky",
    "AU_SAI010": "Autorizace zruseni obalky",
    "AU_SAI011": "Autorizace zmeny cilove castky obalky",
    "AU_SAI012": "Autorizace realokace penez mezi obalkami",
    "AU_SAI013": "Logovani zruseni sporiciho uctu - umrti klienta",
    "AU_SAI015": "Detail a sprava uctu - vytvoreni vypisu ze sporiciho uctu v asistovanem kanale",
    "AU_SUBS004": "Zadost o zmenu poplatkoveho uctu",
    "AU_SUBS005": "Zmena poplatkoveho uctu",
    "AU_TDI001": "Autorizace aktivace terminovaneho uctu",
    "AU_TDI002": "Vygenerovani potvrzeni o aktivaci terminovaneho uctu",
    "AU_TDI003": "Autorizace zruseni terminovaneho uctu",
    "AU_TDI004": "Vygenerovani potvrzeni o zruseni terminovaneho uctu",
    "AU_TDI005": "Preruseni aktivace terminovaneho uctu",
    "AU_TDI006": "Zmena terminovaneho uctu",
    "AU_UTQ_001": "Substitution change",
    "AU_UTQ_002": "Task takeover",
    "AU_VAHR_0300": "sendVoting",
    "AU_VAHR_0301": "saveAccount",
    "AU_VAHR_0400": "gmCreated",
    "AU_VAHR_0401": "gmUpdated",
    "AU_VAHR_0402": "gmPublished",
    "AU_VAHR_0403": "gmNoMergeAdded",
    "AU_VAHR_0404": "gmNoMergeDeleted",
    "AU_VAHR_0405": "gmUploadDocument",
    "AU_VAHR_0406": "gmDeleteDocument",
    "AU_VAHR_0407": "gmDataImported",
    "AU_VAHR_0408": "gmProposalRestriction",
    "AU_VAHR_0411": "gmShareholderUserAdded",
    "AU_VAHR_0412": "gmShareholderUserDeleted",
    "AU_VAHR_0413": "gmShareholderCompanyUserAdded",
    "AU_VAHR_0414": "gmShareholderCompanyUserDeleted",
    "AU_VAHR_0415": "organizationAdminAdded",
    "AU_VAHR_0416": "organizationAdminDeleted",
    "AU_VAHR_0500": "oraganizationCreated",
    "AU_VAHR_0501": "oraganizationUpdated",
    "AU_VAHR_0502": "oraganizationDeleted",
    "AU_VAHR_GF_0301": "saveAccount",
    "AU_VAHR_GF_0400": "gmCreated",
    "AU_VAHR_GF_0401": "gmUpdated",
    "AU_VAHR_GF_0402": "gmPublished",
    "AU_VAHR_GF_0405": "gmUploadDocument",
    "AU_VAHR_GF_0406": "gmDeleteDocument",
    "BAW_CSW_AE001": "TASK_CREATED",
    "BAW_CSW_AE002": "TASK_OPENED",
    "BAW_CSW_AE003": "TASK_FINISHED",
    "BAW_CSW_AE004": "REQUEST_CREATED",
    "BAW_CSW_AE005": "REUQEST_FINISHED",
    "BAW_CSW_AE006": "REQUEST_CANCELATION_CREATED",
    "BAW_CSW_AE007": "REQUEST_CANCELATION_FINISHED",
    "BAW_CSW_AE008": "REQUEST_ABORTED",
    "BAW_CSW_AE009": "REQUEST_DENIED",
    "BAW_CSW_AE010": "REQUEST_RETURNED",
    "BAW_CSW_AE011": "PAYMENT_INSTRUCTIONS_CREATED",
    "BAW_CSW_AE012": "PAYMENT_INSTRUCTIONS_CANCELLED",
    "BAW_CSW_AE013": "ACCOUNT_STATE_CHANGED",
    "BAW_CSW_AE014": "DOCUMENT_CREATED",
    "BAW_CSW_AE015": "DOCUMENT_DOWNLOADED",
    "BAW_CSW_AE016": "REQUEST_DETAIL_DISPLAYED",
    "COOL001": "AU Zadost o blokaci certifikatu",
    "COOL002": "AU Operace s certifikatem",
    "COOL003": "AU Zadost o certifikat",
    "DOC101": "Vytvoreni dokumentu",
    "DOC102": "Naverzovani dokumentu",
    "DOC103": "Pridani contentu k dokumentu",
    "DOC104": "Odebrani contentu dokumentu",
    "DOC105": "Uzamceni dokumentu uzivatelem",
    "DOC106": "Odemknuti dokumentu uzivatelem",
    "DOC107": "Aktualizace metadat dokumentu",
    "DOC201": "Ziskani metadat dokumentu",
    "DOC202": "Ziskani obsahu dokumentu",
    "DOC203": "Vyhledani dokumentu",
    "DOC204": "Ziskani verze dokumentu",
    "DOC301": "Vytvoreni udalosti nad dokumentem",
    "DOC990": "Smazani dokumentu - finalni udalost pro ostatni AU",
    "DPS001": "Vyber tarifu",
    "DPS002": "Nabidka tarifu",
    "DPS003": "Potvrzeni zmeny tarifu",
    "DPS004": "Zmena poplatkovaciho uctu",
    "ESB001": "Zobrazeni NPD k pojisteni",
    "ESB002": "Sjednani sluzby souhrn",
    "ESB003": "Zmena varianty souhrn",
    "ESB004": "Zruseni sluzby souhrn",
    "ESB005": "Odstoupeni na pobocce souhrn",
    "ESC001": "Zobrazeni NPD k pojisteni",
    "ESC002": "Sjednani sluzby souhrn",
    "ESC003": "Zmena varianty souhrn",
    "ESC004": "Zruseni sluzby souhrn",
    "ESC005": "Odstoupeni na pobocce souhrn",
    "ESCB001": "Zobrazeni NPD k pojisteni",
    "ESCB002": "Sjednani sluzby souhrn",
    "ESCB003": "Zmena varianty souhrn",
    "ESCB004": "Zruseni sluzby souhrn",
    "ESCB005": "Odstoupeni na pobocce souhrn",
    "ESP001": "Zobrazeni NPD k pojisteni",
    "ESP002": "Sjednani sluzby souhrn",
    "ESP003": "Zmena varianty souhrn",
    "ESP004": "Zruseni sluzby souhrn",
    "ESP005": "Odstoupeni na pobocce souhrn",
    "GT001": "Gate auditni log",
    "MCS_EMAIL_50": "Auditni udalost HF v EMAIL kanalu",
    "MCS_SMS_50": "Auditni udalost HF v SMS kanalu",
    "MIG001": "Potvrzeni migrace - podpis",
    "MIG002": "Obrazovka Do KB+ vam prevedeme",
    "MIG003": "Obrazovka Do KB+ vam prevedeme",
    "MIG004": "Obrazovka Sporici ucet v KB+",
    "MIG005": "Obrazovka Zlata karta se meni",
    "MIG006": "Obrazovka Z MujUcet Junior se stava standardni bezny ucet",
    "MIG007": "Obrazovka Prevedeme vase terminovane ucty",
    "MIG008": "Obrazovka Stribrne karty se meni",
    "MJPAU001": "Prijeti podminek sluzby",
    "MJPAU002": "Pristup k dokumentu",
    "NDB001": "Nahled BaPo na Homepage",
    "NDB002": "Podepsani a aktivace Ramcove smlouvy o produktech a sluzbach",
    "NDB003": "Zruseni Ramcove smlouvy o produktech a sluzbach",
    "NDB004": "Podepsani a aktivace Ramcove smlouvy o produktech a sluzbach pro fyzicke osoby podnikatele a pravnicke osoby",
    "NDB005": "Zruseni Ramcove smlouvy o produktech a sluzbach pro fyzicke osoby podnikatele a pravnicke osoby",
    "NOS_EMAIL_AU10Y": "Auditni udalost NOS tykajici se EMAILu s retenci 10 let",
    "NOS_EMAIL_AU5Y": "CAAS auditni udalost z NOS tykajici se EMAILu s retenci 5 let",
    "NOS_SMS_AU10Y": "CAAS auditni udalost z NOS tykajici se SMS s retenci 10 let",
    "NOS_SMS_AU5Y": "CAAS auditni udalost z NOS tykajici se SMS s retenci 5 let",
    "NPD001": "Odeslani NPD dokumentace",
    "NSP001": "user access windows domain and NSP servers",
    "NSP002": "user access content in Editorial System",
    "NSP003": "user second factor authentication in NS Publish",
    "NSP004": "user accesses NS Publish portal page",
    "OLEG001": "NOS zpetna vazba pro OLEG",
    "TF001": "Poskytnuti produktu Trade Finance",
    "TF002": "Poskytnuti produktu Trade Finance s celnim dluhem",
    "TF003": "Zmena podpisovych opravneni",
    "TF004": "Administracni akce v aplikaci",
    "TF005": "Zmena transakce v aplikaci Trade Finance (retence 10y od ukonceni TF001)",
    "TF006": "Zmena transakce u produktu s celnim dluhem v aplikaci Trade Finance (retence 20y od ukonceni TF002)",
}

# ─── MAPOVANI SLOUPCU: technicke jmeno → cesky preklad ───────────────────────
COLUMN_MAP = {
    "@timestamp":                    "Cas udalosti",
    "header.actor.id":               "ID Aktéra (BaPo / Klient)",
    "header.actor.idSchema":         "Typ ID Aktéra",
    "header.actor.name":             "Jméno Aktéra",
    "header.identities.id":          "ID Subjektu (Klient / Ucet)",
    "header.identities.idSchema":    "Typ ID Subjektu",
    "header.identities.name":        "Jméno Subjektu",
    "header.identities.type":        "Typ Subjektu",
    "header.products.id":            "ID Produktu",
    "header.event.type.id":          "Kód Auditní Události",
    "header.event.type.description": "Popis Auditní Události",   # pokud existuje
    "body.objectsBefore":            "Stav PRED udalostí (JSON)",
    "body.objectsAfter":             "Stav PO udalosti (JSON)",
    "_index":                        "Zdrojový Index (Logman)",
    "header.event.source.session":   "Session ID",
}

# Sloupce ktere chceme ve VYSTUPNIM reportu (poradi)
OUTPUT_COLUMNS = [
    "Popis události (narativ)",
    "Cas udalosti",
    "ID Aktéra (BaPo / Klient / Systém)",
    "Typ ID Aktéra",
    "Jméno Aktéra",
    "ID Subjektu (Klient)",
    "Typ ID Subjektu",
    "Jméno Subjektu",
    "Typ Subjektu",
    "ID Produktu",
    "Typ Produktu",
    "Kód Auditní Události",
    "Verze Události",
    "Popis Auditní Události",
    "Zdrojová Komponenta (ID)",
    "Zdrojová Komponenta (Název)",
    "Korelační ID (traceId)",
    "Session ID",
    "Stav PRED událostí",
    "Stav PO události",
    "Zdrojový Index (Logman)",
]

# POZNAMKA: Zadne prekladove slovniky pro hodnoty poli (channel, accountTypeCode, atd.)
# nejsou definovany — hodnoty se zobrazuji raw tak jak jsou v datech.
# Preklad bude doplnen az po dodani oficialniho mapovani.

# ─── CISELNIK KANALU ─────────────────────────────────────────────────────────
# Zdroj: KB ciselnik kanalu (oficialni dokumentace)
CHANNEL_LABELS = {
    "CH0001": "Prepazka - KB Group - asistovany kanal (MujKlient)",
    "CH0002": "Mobilni prodejce",
    "CH0003": "Expresni linka - operator",
    "CH0004": "Expresni linka - pouze IVR",
    "CH0005": "Prichozi hovory - ostatni sluzby",
    "CH0006": "Prichozi hovory - ostatni sluzby - pouze IVR",
    "CH0007": "Odchozi hovory",
    "CH0008": "Website",
    "CH0009": "Mobilni banka-neautoriz.",
    "CH0010": "MojeBanka",
    "CH0011": "MojeBanka Business",
    "CH0012": "Profibanka",
    "CH0013": "Davkovy vstup do ucetnictvi pres MojeBanka (sluzba Primy kanal)",
    "CH0014": "Multicash",
    "CH0015": "PFKB Web",
    "CH0016": "e-trading",
    "CH0017": "Mobilni banka-autoriz.",
    "CH0018": "TF On-line",
    "CH0019": "Internet",
    "CH0020": "Noviny",
    "CH0021": "Televize",
    "CH0022": "Ostatni verejna media",
    "CH0023": "POS",
    "CH0024": "ATM",
    "CH0025": "Dopis",
    "CH0026": "Priloha k vypisu",
    "CH0027": "SMS",
    "CH0028": "e-mail",
    "CH0029": "msg-box",
    "CH0030": "Zirobox",
    "CH0031": "Nocni trezor",
    "CH0032": "Uzavreny obal",
    "CH0033": "EDI",
    "CH0034": "Primy kanal-nespecifikovano",
    "CH0035": "Radio",
    "CH0037": "KB ATM",
    "CH0038": "nonKB ATM",
    "CH0039": "KB/WL POS",
    "CH0040": "nonKB/WL POS",
    "CH0042": "Prepazka - mimo KB Group",
    "CH0044": "Navsteva u klienta",
    "CH0045": "Kuryr",
    "CH0046": "IB Sales Phone",
    "CH0047": "Expresni linka Plus",
    "CH0048": "SIAM (GTB)",
    "CH0049": "KB ATM - RATM",
    "CH0050": "KB ATM - nonRATM",
    "CH0051": "PSD2 API",
    "CH0052": "MujProfil",
    "CH0053": "Komunikacni aplikace",
    "CH0054": "Contact Request",
    "CH0055": "Mobilni banka 2 Business-neautoriz.",
    "CH0056": "Mobilni banka 2 Individual-neautoriz.",
    "CH0057": "Mobilni banka 2 Business-autoriz.",
    "CH0058": "Mobilni banka 2 Individual-autoriz.",
    "CH0059": "Mojeplatba - eshop",
    "CH0060": "Mojeplatba - kupujici",
    "CH0061": "Gate (DCE)",
    "CH0062": "KB Klic - KB Podpis",
    "CH0063": "KB+ Mobilni banka-neautoriz.",
    "CH0064": "KB+ Mobilni banka-autoriz.",
    "CH0065": "Chatbot - online asistent",
    "CH0066": "KB Klic - Muj Podpis",
    "CH0067": "E-kuryr",
    "CH0068": "BPMDocflow (DASA)",
    "CH0069": "Datova schranka",
    "CH0070": "Push notifikace",
    "CH0071": "MP Home",
    "CH0072": "we.trade",
    "CH0073": "KB+ Internet banking",
    "CH0074": "Open Banking",
    "CH0075": "Essox FINIT",
    "CH0076": "Videohovor",
    "CH0077": "Telefonicky hovor",
    "CH0078": "IBAdmin",
    "CH0079": "Aplikace Karta",
    "CH0999": "Ostatni",
}

def safe_json(raw):
    """Bezpecne parsuj JSON string, vrat None pri chybe."""
    raw = str(raw).strip()
    if raw in ("-", "", "nan", "None"):
        return None
    try:
        return json.loads(raw)
    except Exception:
        return None

def parse_objects(event_code, before_raw, after_raw):
    """
    Preloz body.objectsBefore a body.objectsAfter na citelny text dle kodu udalosti.
    Vrati (before_text, after_text).
    Neznamy kod: vrati hezky formatovany JSON (ne raw string).
    """
    code = str(event_code).strip()

    # ── AU_NCA504 / AU_NCA503 / AU_NCA5xx ────────────────────────────
    if re.match(r"AU_NCA5\d+", code) or code in ("AU_NCA504", "AU_NCA503"):
        return _fmt_nca_body(before_raw), _fmt_nca_body(after_raw)

    # ── AU_NCA026 — Sjednani prvniho bezneho uctu s tarifem ──────────
    if code == "AU_NCA026":
        return _fmt_simple_before(before_raw), _fmt_nca_body(after_raw)

    # ── AU_NCA006 — Logovani zobrazeni podminek u dalsiho uctu ───────
    if code == "AU_NCA006":
        return _fmt_simple_before(before_raw), _fmt_nca006_after(after_raw)

    # ── AU_NCA007 — Logovani hlasky u vyberu vlastniho cisla uctu ────
    if code == "AU_NCA007":
        return _fmt_simple_before(before_raw), _fmt_nca007_after(after_raw)

    # ── AU_NCA004 — Autorizace otevreni uctu ─────────────────────────
    if code == "AU_NCA004":
        return _fmt_simple_before(before_raw), _fmt_nca004_after(after_raw)

    # ── AU_NCA009 — Vygenerovani dilci smlouvy o sjednani BU ─────────
    if code == "AU_NCA009":
        return _fmt_simple_before(before_raw), _fmt_nca009_after(after_raw)

    # ── DPS002 — Nabidka tarifu ───────────────────────────────────────
    if code == "DPS002":
        return _fmt_simple_before(before_raw), _fmt_dps002_after(after_raw)

    # ── DPS001 — Vyber tarifu ─────────────────────────────────────────
    if code == "DPS001":
        return _fmt_simple_before(before_raw), _fmt_dps001_after(after_raw)

    # ── Fallback: formatovany JSON ────────────────────────────────────
    return _fmt_fallback(before_raw), _fmt_fallback(after_raw)


def _fmt_nca5xx_before(raw):
    """NCA5xx before — struktura stejna jako after, zobraz stejne."""
    return _fmt_nca_body(raw)

def _fmt_nca5xx_after(raw):
    """NCA5xx after — pouzij obecny NCA parser."""
    return _fmt_nca_body(raw)

def _fmt_nca026_after(raw):
    """AU_NCA026 after — pouzij obecny NCA parser."""
    return _fmt_nca_body(raw)

def _fmt_nca_body(raw):
    """
    Obecny parser pro body.objectsBefore / body.objectsAfter NCA udalosti.
    Pole a jejich popisy dle oficialni dokumentace NCA audit logu.
    """
    data = safe_json(raw)
    if data is None:
        return ""
    if isinstance(data, list) and len(data) > 0:
        obj = data[0]
    else:
        obj = data
    if not isinstance(obj, dict):
        return _fmt_fallback(raw)

    lines = []

    # Kanal
    if "channel" in obj:
        ch = obj["channel"]
        lines.append(f"Kanal:                    {CHANNEL_LABELS.get(ch, ch)}")

    # Technické ID procesu otevírání účtu
    if "accountOpeningId" in obj:
        lines.append(f"ID procesu otevreni uctu: {obj['accountOpeningId']}")

    # Číslo zakládaného účtu
    if "accountNumber" in obj:
        lines.append(f"Cislo uctu:               {obj['accountNumber']}")

    # Měna
    if "currency" in obj:
        lines.append(f"Mena:                     {obj['currency']}")

    # Kód typu účtu vybraný klientem
    if "accountTypeCode" in obj:
        lines.append(f"Typ uctu (kod):           {obj['accountTypeCode']}")

    # Kód tarifu
    if "tariffObjectCode" in obj:
        lines.append(f"Kod tarifu:               {obj['tariffObjectCode']}")

    # Shrnutí tarifu ze souhrnné stránky (název tarifu, cena, číslo účtu)
    if "summaryText" in obj and str(obj["summaryText"]).strip():
        summary = str(obj["summaryText"]).replace("\xa0", " ").strip()
        lines.append(f"\nSouhrn tarifu (ze souhrnne stranky):")
        for part in summary.split("\n"):
            if part.strip():
                lines.append(f"  {part.strip()}")

    # Text potvrzení nabídky ze stránky Souhrn aktivace účtu
    if "offerConfirmationText" in obj and str(obj["offerConfirmationText"]).strip():
        txt = str(obj["offerConfirmationText"]).replace("\xa0", " ").strip()
        # Zkrat pokud je prilis dlouhy — relevantni je zda byl zobrazen, ne cely text
        if len(txt) > 200:
            txt = txt[:200] + "..."
        lines.append(f"\nText potvrzeni nabidky:")
        lines.append(f"  {txt}")

    # Rozcestník podmínek — ID odkazu do CMS
    if "termsAndConditionsEntryId" in obj:
        lines.append(f"\nID rozcestniku podminek (CMS): {obj['termsAndConditionsEntryId']}")

    # Obsah rozcestníku podmínek — jen typy dokumentů, ne celý text
    if "termsAndConditionsGuideContent" in obj:
        content = str(obj["termsAndConditionsGuideContent"]).strip()
        # Extrahuj jen docTypes pokud jsou v textu
        doc_types = []
        import re as _re
        for match in _re.finditer(r'docTypes:\s*\[([^\]]+)\]', content):
            doc_types.extend([t.strip() for t in match.group(1).split(",")])
        if doc_types:
            lines.append(f"\nTypy dokumentu v rozcestniku podminek:")
            for dt in doc_types:
                lines.append(f"  - {dt}")

    # Seznam odeslaných dokumentů — název, typ, formát (bez hashů)
    docs = obj.get("npdDocuments", [])
    if docs:
        seen = {}
        for d in docs:
            name = d.get("documentName", d.get("documentType", ""))
            dtype = d.get("documentType", "")
            fmt  = d.get("documentFormat", "").upper()
            key  = dtype or name
            if key not in seen:
                seen[key] = {"name": name, "type": dtype, "formats": []}
            seen[key]["formats"].append(fmt)
        lines.append(f"\nOdeslane dokumenty ({len(seen)}):")
        for entry in seen.values():
            label = entry["name"] or entry["type"]
            fmts  = ", ".join(entry["formats"])
            lines.append(f"  - {label}  [{fmts}]")

    return "\n".join(lines) if lines else _fmt_fallback(raw)
    """DPS002 objectsAfter: seznam cisel uctu ke kterym je nabidka tarifu."""
    data = safe_json(raw)
    if data is None:
        return ""
    if isinstance(data, list):
        if len(data) == 0:
            return "Zadne ucty"
        ucty = "\n".join(f"  - {u}" for u in data)
        return f"Ucty zahrnuté do nabídky tarifu ({len(data)}):\n{ucty}"
    return _fmt_fallback(raw)

def _fmt_nca007_after(raw):
    """
    AU_NCA007 — Logovani hlasky u vyberu vlastniho cisla uctu.
    Zdroj: AU dokumentace KB.
    Pole dle dokumentace:
      accountNumberSelectedWarningText (A) — zobrazeny varovny text
      accountNumber (A) — vybrane cislo uctu
    """
    data = safe_json(raw)
    if data is None:
        return ""
    if isinstance(data, list) and len(data) > 0:
        obj = data[0]
    else:
        obj = data
    if not isinstance(obj, dict):
        return _fmt_fallback(raw)

    lines = []
    if "accountNumber" in obj:
        lines.append(f"Vybrané číslo účtu:   {obj['accountNumber']}")
    if "accountNumberSelectedWarningText" in obj:
        lines.append(f"Zobrazené upozornění: {obj['accountNumberSelectedWarningText']}")
    return "\n".join(lines) if lines else _fmt_fallback(raw)


def _fmt_nca004_after(raw):
    """
    AU_NCA004 — Autorizace otevreni uctu.
    Zdroj: AU dokumentace KB.
    Pole dle dokumentace:
      accountOpeningId (A) — technicke ID procesu
      accNo (A) — cislo uctu
      bankCode (A) — bankovni kod
      currency (A) — mena ISO
      servedPersonId (N) — obsluhovaný uzivatel (dvojvazba)
      servedPersonName (N) — jmeno obsluhovaného
      servedPersonRelationshipCode (N) — kod vazby
      servedPersonRelationshipName (N) — nazev vazby
      servedPersonCompanyId (N) — ID organizace (trojvazba)
      servedPersonCompanyName (N) — nazev organizace
      capitalContributionAmount (N) — castka zakladniho kapitalu
      sigantureElementId (N) — prvek/tlacitko projeveni vule
      mscCaseId (N) — ID podepisujiciho pripadu v MSC
    """
    data = safe_json(raw)
    if data is None:
        return ""
    if isinstance(data, list) and len(data) > 0:
        obj = data[0]
    else:
        obj = data
    if not isinstance(obj, dict):
        return _fmt_fallback(raw)

    lines = []
    if "accountOpeningId" in obj:
        lines.append(f"ID procesu otevření účtu: {obj['accountOpeningId']}")
    if "accNo" in obj:
        cislo = obj['accNo']
        kod   = obj.get('bankCode', '')
        lines.append(f"Číslo účtu:               {cislo}/{kod}" if kod else f"Číslo účtu:               {cislo}")
    if "currency" in obj:
        lines.append(f"Měna:                     {obj['currency']}")
    if "capitalContributionAmount" in obj:
        lines.append(f"Částka základního kapitálu: {obj['capitalContributionAmount']}")
    if "sigantureElementId" in obj:
        lines.append(f"Prvek projevení vůle:     {obj['sigantureElementId']}")
    if "mscCaseId" in obj:
        lines.append(f"MSC Case ID:              {obj['mscCaseId']}")
    # Vazba — obsluhovaná osoba
    if "servedPersonId" in obj:
        lines.append("")
        lines.append("Obsluhovaná osoba (vazba):")
        lines.append(f"  ID:     {obj['servedPersonId']}")
        if "servedPersonName" in obj:
            lines.append(f"  Jméno:  {obj['servedPersonName']}")
        if "servedPersonRelationshipCode" in obj:
            lines.append(f"  Vazba:  {obj.get('servedPersonRelationshipName', '')} ({obj['servedPersonRelationshipCode']})")
    # Trojvazba — organizace
    if "servedPersonCompanyId" in obj:
        lines.append(f"  Organizace: {obj.get('servedPersonCompanyName', '')} ({obj['servedPersonCompanyId']})")
    return "\n".join(lines) if lines else _fmt_fallback(raw)


def _fmt_nca006_after(raw):
    """
    AU_NCA006 — Logovani zobrazeni podminek u dalsiho uctu.
    Zdroj: AU dokumentace KB.
    Pole dle dokumentace:
      accountOpeningId (A) — UUID procesu
      offerConfirmationText (N) — hláška (jen pokud je prázdný tariffObjectCode)
      termsAndConditionsGuideContent (N) — obsah rozcestníku podmínek + docTypes
      npdDocuments (N) — seznam dokumentů (jen pokud je prázdný tariffObjectCode)
      tariffObjectCode (N) — kod upsell tarifu
      accountTypeCode (N) — kod typu uctu
    """
    data = safe_json(raw)
    if data is None:
        return ""
    if isinstance(data, list) and len(data) > 0:
        obj = data[0]
    else:
        obj = data
    if not isinstance(obj, dict):
        return _fmt_fallback(raw)

    lines = []
    if "accountOpeningId" in obj:
        lines.append(f"ID procesu otevření účtu: {obj['accountOpeningId']}")
    if "accountTypeCode" in obj:
        lines.append(f"Typ účtu (kód):           {obj['accountTypeCode']}")
    if "tariffObjectCode" in obj:
        lines.append(f"Kód upsell tarifu:        {obj['tariffObjectCode']}")
    if "offerConfirmationText" in obj and str(obj["offerConfirmationText"]).strip():
        txt = str(obj["offerConfirmationText"]).replace("\xa0", " ").strip()
        if len(txt) > 200:
            txt = txt[:200] + "..."
        lines.append(f"\nText nabídky zobrazený klientovi:")
        lines.append(f"  {txt}")
    # Typy dokumentů z rozcestníku podmínek
    if "termsAndConditionsGuideContent" in obj:
        content = str(obj["termsAndConditionsGuideContent"]).strip()
        doc_types = []
        for match in re.finditer(r'docTypes:\s*\[([^\]]+)\]', content):
            doc_types.extend([t.strip() for t in match.group(1).split(",")])
        if doc_types:
            lines.append(f"\nTypy dokumentů v rozcestníku podmínek:")
            for dt in doc_types:
                lines.append(f"  - {dt}")
    # Seznam dokumentů
    docs = obj.get("npdDocuments", [])
    if docs:
        seen = {}
        for d in docs:
            dtype = d.get("documentType", "")
            name  = d.get("documentName", dtype)
            fmt   = d.get("documentFormat", d.get("documentFromat", "")).upper()
            key   = dtype or name
            if key not in seen:
                seen[key] = {"name": name, "formats": []}
            seen[key]["formats"].append(fmt)
        lines.append(f"\nOdeslané dokumenty ({len(seen)}):")
        for entry in seen.values():
            lines.append(f"  - {entry['name']}  [{', '.join(entry['formats'])}]")
    return "\n".join(lines) if lines else _fmt_fallback(raw)


def _fmt_nca009_after(raw):
    """
    AU_NCA009 — Vygenerovani dilci smlouvy o sjednani bezneho uctu.
    Zdroj: AU dokumentace KB.
    Pole dle dokumentace:
      accountNumber (A) — cislo zalozeneho uctu
      confirmationDocuments (A) — seznam dokumentu potvrzeni (dokumentId, typ, nazev, hash, format)
    Hashe dokumentu jsou uvedeny — jsou soucasti forenzniho zaznamu.
    """
    data = safe_json(raw)
    if data is None:
        return ""
    if isinstance(data, list) and len(data) > 0:
        obj = data[0]
    else:
        obj = data
    if not isinstance(obj, dict):
        return _fmt_fallback(raw)

    lines = []
    if "accountNumber" in obj:
        lines.append(f"Číslo založeného účtu: {obj['accountNumber']}")

    docs = obj.get("confirmationDocuments", [])
    if docs:
        lines.append(f"\nVygenerované potvrzující dokumenty ({len(docs)}):")
        for d in docs:
            doc_id   = d.get("documentId", "")
            doc_name = d.get("documentName", d.get("documentType", ""))
            filename = d.get("fileName", "")
            fmt      = d.get("documentFormat", d.get("documentFromat", "")).upper()
            hashval  = d.get("documentHash", "")
            hashfn   = d.get("hashFunction", "")
            line = f"  - {doc_name}"
            if filename:
                line += f"\n      Soubor:  {filename}"
            if doc_id:
                line += f"\n      ID dok.: {doc_id}"
            if fmt:
                line += f"\n      Formát:  {fmt}"
            if hashval:
                line += f"\n      Hash ({hashfn}): {hashval}"
            lines.append(line)
    return "\n".join(lines) if lines else _fmt_fallback(raw)


def _fmt_dps002_after(raw):
    """DPS002 objectsAfter: seznam cisel uctu ke kterym je nabidka tarifu."""
    data = safe_json(raw)
    if data is None:
        return ""
    if isinstance(data, list):
        if len(data) == 0:
            return "Zadne ucty"
        ucty = "\n".join(f"  - {u}" for u in data)
        return f"Ucty zahrnuté do nabídky tarifu ({len(data)}):\n{ucty}"
    return _fmt_fallback(raw)

def _fmt_dps001_after(raw):
    """DPS001 objectsAfter: info o vybranem tarifu (struktura muze byt objekt)."""
    data = safe_json(raw)
    if data is None:
        return ""
    if isinstance(data, list) and len(data) > 0:
        data = data[0]
    if isinstance(data, dict):
        lines = []
        for k, v in data.items():
            lines.append(f"{k}: {v}")
        return "\n".join(lines)
    return _fmt_fallback(raw)


def _fmt_simple_before(raw):
    """Jednoduchy before: pokud '-' nebo prazdny, vrat prazdny string."""
    raw = str(raw).strip()
    if raw in ("-", "", "nan", "None"):
        return "(bez predchozího stavu)"
    return _fmt_fallback(raw)

def _fmt_fallback(raw):
    """Pokus se hezky formatovat JSON, jinak vrat raw."""
    data = safe_json(raw)
    if data is None:
        raw = str(raw).strip()
        return "" if raw in ("-", "", "nan", "None") else raw
    try:
        return json.dumps(data, ensure_ascii=False, indent=2)
    except Exception:
        return str(raw)


# ─── BAREVNA PALETA ──────────────────────────────────────────────────────────
COLOR_HEADER_BG  = "1B3A6B"   # tmave modra KB
COLOR_HEADER_FG  = "FFFFFF"
COLOR_ROW_ALT    = "EBF0FA"   # svetle modra
COLOR_ROW_NORMAL = "FFFFFF"
COLOR_WARN_BG    = "FFF3CD"   # zluta - neregistrovana udalost
COLOR_WARN_FG    = "7B4F00"
COLOR_META_BG    = "F2F2F2"
COLOR_BORDER     = "BFBFBF"

def translate_event(code):
    """Preloz kod udalosti na cesky popis. Neznamy kod oznaci jako NEREGISTROVANA."""
    code_clean = str(code).strip()
    if code_clean in ("-", "", "nan", "None"):
        return ""
    label = CODEBOOK.get(code_clean)
    if label:
        return label
    # NCA5xx pattern - neregistrovane
    if re.match(r"AU_NCA5\d+", code_clean):
        return f"(NEREGISTROVANA udalost NCA5xx)"
    return f"(NEZNAME - {code_clean})"

def is_unknown_event(code):
    """Vrati True pokud jde o neregistrovanou nebo neznamous udalost."""
    code_clean = str(code).strip()
    if code_clean in ("-", "", "nan", "None"):
        return False
    if code_clean in CODEBOOK:
        return False
    return True

def format_timestamp(ts):
    """Vrati timestamp v citelnem formatu."""
    ts = str(ts).strip()
    # Zkus parsovat ruzne formaty
    for fmt in ("%Y-%m-%d %H:%M:%S.%f", "%Y-%m-%dT%H:%M:%S.%fZ",
                "%Y-%m-%dT%H:%M:%SZ", "%Y-%m-%d %H:%M:%S"):
        try:
            dt = datetime.strptime(ts[:len(fmt)+4], fmt)
            return dt.strftime("%d.%m.%Y  %H:%M:%S")
        except:
            continue
    return ts   # fallback - ponech jak je

def parse_kibana_csv(filepath):
    """
    Kibana exportuje CSV se specialnim obalenim - cely radek je jeden velky quoted string.
    Tato funkce ho spravne rozparsuje.
    """
    rows = []
    with open(filepath, "r", encoding="utf-8-sig", newline="") as f:
        raw = f.read()

    # Kazdy radek je obaleny v uvozovkach, vnitrni uvozovky jsou zdvojene
    lines = raw.strip().split("\r\n")
    if len(lines) < 2:
        lines = raw.strip().split("\n")

    for i, line in enumerate(lines):
        # Odstrihni vnejsi uvozovky
        if line.startswith('"') and line.endswith('"'):
            line = line[1:-1]
        # Nahrad zdvojene uvozovky jednoduchymi
        line = line.replace('""', '"')
        # Parsuj jako CSV
        reader = csv.reader([line])
        for row in reader:
            rows.append(row)

    if not rows:
        return [], []

    headers = rows[0]
    data = rows[1:]
    return headers, data

# ─── HELPERS PRO SINGULAR/PLURAL INKONZISTENCI ───────────────────────────────
# SPEED schema pouziva nekdy singular (header.identity, header.product),
# nekdy plural (header.identities, header.products). Cteme obe varianty.

def get_field(row_dict, *keys):
    """Vrati prvni neprazdnou hodnotu z vice moznych klicu (singular/plural fallback)."""
    for key in keys:
        val = row_dict.get(key, "")
        if val and val.strip() not in ("", "-", "nan", "None"):
            return val.strip()
    return ""

def get_identity_id(row_dict):
    return get_field(row_dict, "header.identities.id", "header.identity.id")

def get_identity_schema(row_dict):
    return get_field(row_dict, "header.identities.idSchema", "header.identity.idSchema")

def get_identity_name(row_dict):
    return get_field(row_dict, "header.identities.name", "header.identity.name")

def get_identity_type(row_dict):
    return get_field(row_dict, "header.identities.type", "header.identity.type")

def get_product_id(row_dict):
    return get_field(row_dict, "header.products.id", "header.product.id")

def get_product_type(row_dict):
    return get_field(row_dict, "header.products.type", "header.product.type")



def actor_label(actor_id, actor_schema, actor_name):
    """Vrati citelny popis aktéra dle schématu."""
    name = actor_name.strip() if actor_name and actor_name.strip() not in ("", "(empty)", "-") else None
    # Systemovy akter — komponenta nebo robot
    if actor_schema not in ("KBUID", "KBID") or actor_id.startswith("BC_") or actor_id.startswith("ROBOT_"):
        return f"systém / komponenta ({actor_id})"
    if actor_schema == "KBUID":
        role = "bankovní poradce (BaPo)"
    elif actor_schema == "KBID":
        role = "klient KB"
    else:
        role = "uživatel"
    if name:
        return f"{role} {name} ({actor_id})"
    else:
        return f"{role} neznámého jména ({actor_id})"

def subject_label(subj_id, subj_schema, subj_name):
    """Vrati citelny popis subjektu (klienta/uctu)."""
    name = subj_name.strip() if subj_name and subj_name.strip() not in ("", "(empty)", "-") else None
    if subj_schema == "KBID":
        role = "klient"
    else:
        role = "subjekt"
    if name:
        return f"{role} {name} ({subj_id})"
    elif subj_id and subj_id not in ("-", ""):
        return f"{role} ({subj_id})"
    else:
        return "neznámý subjekt"

def build_narrative_row(row_dict, event_code, after_text):
    """
    Sestavi lidsky citelny popis jedne auditni udalosti.
    Vychazi VYHRADNE z codebooku a officialniho popisu poli.
    Pro neregistrovane udalosti vraci explicitni upozorneni.
    """
    actor_id     = row_dict.get("header.actor.id", "")
    actor_schema = row_dict.get("header.actor.idSchema", "")
    actor_name   = row_dict.get("header.actor.name", "")
    subj_id      = get_identity_id(row_dict)
    subj_schema  = get_identity_schema(row_dict)
    subj_name    = get_identity_name(row_dict)
    product_id   = get_product_id(row_dict)
    timestamp    = format_timestamp(row_dict.get("@timestamp", ""))
    session      = row_dict.get("header.event.source.session", "")
    index        = row_dict.get("_index", "")
    source_id    = get_field(row_dict, "header.event.source.id")

    actor   = actor_label(actor_id, actor_schema, actor_name)
    subject = subject_label(subj_id, subj_schema, subj_name)
    product = f" nad produktem {product_id}" if product_id and product_id not in ("-", "") else ""

    event_desc = CODEBOOK.get(event_code.strip(), None)

    # ── Neregistrovana udalost ────────────────────────────────────────
    if event_desc is None:
        return (
            f"[{timestamp}] POZOR: Auditní událost s kódem '{event_code}' NENÍ registrována "
            f"v katalogu auditních událostí KB. Tuto událost NELZE použít jako důkaz před soudem "
            f"(není pod HI-MAC kontrolou, může být zpochybnitelná). "
            f"Aktér: {actor}. Subjekt: {subject}{product}. "
            f"Zdrojový index: {index}."
        )

    # ── Registrovane udalosti — sablony dle codebooku ─────────────────
    # Prihlaseni / odhlaseni
    if event_code in ("AU001", "AU001A", "AU001B"):
        return f"[{timestamp}] {actor.capitalize()} se přihlásil do systému. Session: {session}."

    if event_code == "AU002":
        return f"[{timestamp}] {actor.capitalize()} se odhlásil ze systému. Session: {session}."

    if event_code in ("AU015", "AU015A", "AU015B"):
        return f"[{timestamp}] {actor.capitalize()} — neúspěšný pokus o autentizaci do systému."

    # Autorizace
    if event_code in ("AU003", "AU003A", "AU003B", "AU003E", "AU003E2", "AU003F"):
        return f"[{timestamp}] {actor.capitalize()} autorizoval transakci{product} pro {subject}."

    # Podpis dokumentu
    if event_code in ("AU025", "AU025A", "AU025B", "AU025C", "AU025Z", "AU0025Z"):
        return f"[{timestamp}] {actor.capitalize()} podepsal dokument pro {subject}{product}."

    # Generovani dokumentu
    if event_code == "AU024":
        return f"[{timestamp}] {actor.capitalize()} vygeneroval dokument pro {subject}{product}."

    # NCA026 — Sjednání prvního běžného účtu s tarifem
    if event_code == "AU_NCA026":
        # Extrahuj klic info z after_text
        cislo = ""
        tarif = ""
        kanal = ""
        docs_count = ""
        for line in after_text.split("\n"):
            if "Cislo uctu:" in line:
                cislo = line.split(":", 1)[1].strip()
            if "Souhrn tarifu" in line:
                pass
            if "Kanal:" in line:
                kanal = line.split(":", 1)[1].strip()
            if "Odeslane dokumenty" in line:
                import re as _re
                m = _re.search(r'\((\d+)\)', line)
                if m:
                    docs_count = m.group(1)
            if "Standard" in line or "Komfort" in line or "Start" in line or "Exclusive" in line or "Digital" in line:
                tarif = line.strip()

        cislo_str = f" s číslem {cislo}" if cislo else ""
        tarif_str = f" s tarifem {tarif}" if tarif else ""
        kanal_str = f" prostřednictvím kanálu '{kanal}'" if kanal else ""
        docs_str  = f" Klientovi bylo odesláno {docs_count} smluvních dokumentů." if docs_count else ""

        return (
            f"[{timestamp}] {actor.capitalize()}{kanal_str} sjednal první běžný účet{cislo_str}"
            f"{tarif_str} pro {subject}.{docs_str}"
        )

    # NCA004 — Autorizace otevření účtu
    if event_code == "AU_NCA004":
        cislo = ""
        for line in after_text.split("\n"):
            if "Číslo účtu:" in line:
                cislo = line.split(":", 1)[1].strip()
                break
        cislo_str = f" č. {cislo}" if cislo else ""
        return (
            f"[{timestamp}] {actor.capitalize()} autorizoval otevření účtu{cislo_str} pro {subject}."
        )

    # NCA006 — Logování zobrazení podmínek u dalšího účtu
    if event_code == "AU_NCA006":
        doc_types = []
        for line in after_text.split("\n"):
            if line.strip().startswith("- ") and "NPD_" in line:
                doc_types.append(line.strip()[2:])
        docs_str = f" Zobrazeny dokumenty: {', '.join(doc_types)}." if doc_types else ""
        return (
            f"[{timestamp}] {actor.capitalize()} si zobrazil podmínky produktů a služeb "
            f"při zakládání dalšího účtu.{docs_str}"
        )

    # NCA007 — Logování hlášky u výběru vlastního čísla účtu
    if event_code == "AU_NCA007":
        cislo = ""
        for line in after_text.split("\n"):
            if "Vybrané číslo účtu:" in line:
                cislo = line.split(":", 1)[1].strip()
                break
        cislo_str = f" Zvolené číslo: {cislo}." if cislo else ""
        return (
            f"[{timestamp}] {actor.capitalize()} vybíral vlastní číslo účtu — "
            f"bylo mu zobrazeno upozornění na viditelnost čísla účtu pro třetí strany.{cislo_str}"
        )

    # NCA009 — Vygenerování dílčí smlouvy o sjednání běžného účtu
    if event_code == "AU_NCA009":
        cislo = ""
        docs_count = ""
        for line in after_text.split("\n"):
            if "Číslo založeného účtu:" in line:
                cislo = line.split(":", 1)[1].strip()
            if "Vygenerované potvrzující dokumenty" in line:
                m = re.search(r'\((\d+)\)', line)
                if m:
                    docs_count = m.group(1)
        cislo_str = f" č. {cislo}" if cislo else ""
        docs_str  = f" Vygenerováno {docs_count} potvrzujících dokumentů." if docs_count else ""
        return (
            f"[{timestamp}] Byla vygenerována dílčí smlouva o sjednání běžného účtu{cislo_str} "
            f"pro {subject}.{docs_str}"
        )

    # DPS002 — Nabídka tarifu
    if event_code == "DPS002":
        ucty = []
        for line in after_text.split("\n"):
            if line.strip().startswith("- "):
                ucty.append(line.strip()[2:])
        ucty_str = ", ".join(ucty) if ucty else "neuvedeny"
        return (
            f"[{timestamp}] Systém vygeneroval nabídku tarifu pro {subject}. "
            f"Nabídka se vztahovala na účty: {ucty_str}."
        )

    # DPS001 — Výběr tarifu
    if event_code == "DPS001":
        return f"[{timestamp}] {actor.capitalize()} vybral tarif pro {subject}{product}."

    # DPS003 — Potvrzení změny tarifu
    if event_code == "DPS003":
        return f"[{timestamp}] {actor.capitalize()} potvrdil změnu tarifu pro {subject}{product}."

    # NDB001 — Náhled BaPo na Homepage
    if event_code == "NDB001":
        return f"[{timestamp}] {actor.capitalize()} zobrazil úvodní stránku (Homepage) klienta {subject}."

    # Aktivace / deaktivace / blokace metod
    if event_code == "AU004":
        return f"[{timestamp}] {actor.capitalize()} aktivoval autentizační metodu pro {subject}."
    if event_code == "AU009":
        return f"[{timestamp}] {actor.capitalize()} zablokoval autentizační metodu pro {subject}."
    if event_code == "AU011":
        return f"[{timestamp}] {actor.capitalize()} deaktivoval autentizační metodu pro {subject}."
    if event_code == "AU017":
        return f"[{timestamp}] {actor.capitalize()} odblokoval autentizační metodu pro {subject}."

    # Zmeny kontaktnich udaju
    if event_code == "AU008":
        return f"[{timestamp}] {actor.capitalize()} změnil kontaktní mobilní telefon pro {subject}."
    if event_code == "AU012":
        return f"[{timestamp}] {actor.capitalize()} změnil kontaktní e-mail pro {subject}."
    if event_code == "AU013":
        return f"[{timestamp}] {actor.capitalize()} změnil heslo pro webové aplikace ({subject})."

    # Zalozeni / zmena identity
    if event_code in ("AU006", "AU006CH", "AU006FID", "AU006FIDV2", "AU006CHFID", "AU006CHFIDV2"):
        return f"[{timestamp}] {actor.capitalize()} provedl operaci se záznamen identity pro {subject}."

    # Zruseni identity / uctu
    if event_code in ("AU990", "AU990FID", "AU990FIDV2"):
        return f"[{timestamp}] {actor.capitalize()} zrušil identitu klienta {subject}."
    if event_code == "AU991":
        return f"[{timestamp}] {actor.capitalize()} uzavřel účet{product} pro {subject}."
    if event_code == "AU999":
        return f"[{timestamp}] Klient {subject} odešel z banky."

    # Vydani / zneplatneni tokenu
    if event_code in ("AU022", "AU022A", "AU022B"):
        return f"[{timestamp}] {actor.capitalize()} vydal přístupový token pro {subject}."
    if event_code == "AU026":
        return f"[{timestamp}] {actor.capitalize()} zneplatnil přístupový token pro {subject}."

    # Vypis / dokument
    if event_code == "AU055":
        return f"[{timestamp}] {actor.capitalize()} vygeneroval výpis pro {subject}{product}."

    # Obecny fallback pro registrovane udalosti bez specificke sablony
    return (
        f"[{timestamp}] {actor.capitalize()} provedl auditní událost '{event_desc}' "
        f"({event_code}) pro {subject}{product}."
    )


def build_narrative_summary(all_rows):
    """
    Sestavi souhrnny narativ ve trech pohledech:
    - Pohled BaPo (KBUID aktéři)
    - Pohled Klient (KBID aktéři nebo KBID subjekty)
    - Pohled Účet (dle products.id)
    Vychazi VYHRADNE z dat v reportu.
    """
    from collections import defaultdict

    bapo_events   = defaultdict(list)   # bapo_id -> [row_dict, ...]
    klient_events = defaultdict(list)   # klient_id -> [row_dict, ...]
    ucet_events   = defaultdict(list)   # ucet_id -> [row_dict, ...]

    for rd in all_rows:
        actor_id     = rd.get("header.actor.id", "")
        actor_schema = rd.get("header.actor.idSchema", "")
        subj_id      = get_identity_id(rd)
        subj_schema  = get_identity_schema(rd)
        product_id   = get_product_id(rd)

        is_system = (actor_schema not in ("KBUID", "KBID")
                     or actor_id.startswith("BC_") or actor_id.startswith("ROBOT_"))

        if not is_system and actor_schema == "KBUID" and actor_id not in ("-", ""):
            bapo_events[actor_id].append(rd)
        if not is_system and actor_schema == "KBID" and actor_id not in ("-", ""):
            klient_events[actor_id].append(rd)
        if subj_schema == "KBID" and subj_id not in ("-", "") and subj_id != actor_id:
            klient_events[subj_id].append(rd)
        if product_id not in ("-", "", "nan", "None"):
            ucet_events[product_id].append(rd)

    sections = []

    # ── Pohled BaPo ──────────────────────────────────────────────────
    if bapo_events:
        sections.append("=" * 70)
        sections.append("POHLED: BANKOVNÍ PORADCE (BaPo)")
        sections.append("=" * 70)
        for bapo_id, rows in sorted(bapo_events.items()):
            rows_sorted = sorted(rows, key=lambda r: r.get("@timestamp", ""))
            name = rows_sorted[0].get("header.actor.name", "")
            name_str = name if name and name not in ("(empty)", "-", "") else "neznámého jména"
            t_min = format_timestamp(rows_sorted[0].get("@timestamp", ""))
            t_max = format_timestamp(rows_sorted[-1].get("@timestamp", ""))
            # Unikátní subjekty nad kterými BaPo jednal
            subjekty = set(r.get("header.identities.id","") for r in rows if r.get("header.identities.id","") not in ("-",""))
            sections.append(f"\nBaPo: {name_str} ({bapo_id})")
            sections.append(f"Období aktivity: {t_min} — {t_max}")
            sections.append(f"Celkem akcí v reportu: {len(rows)}")
            if subjekty:
                sections.append(f"Jednáno nad subjekty: {', '.join(sorted(subjekty))}")
            sections.append("")
            for rd in rows_sorted:
                ec   = rd.get("header.event.type.id", "")
                desc = CODEBOOK.get(ec.strip())
                ts   = format_timestamp(rd.get("@timestamp", ""))
                subj = rd.get("header.identities.id", "-")
                prod = rd.get("header.products.id", "-")
                if desc:
                    sections.append(f"  {ts}  |  {ec}  |  {desc}  |  subjekt: {subj}  |  produkt: {prod}")
                else:
                    sections.append(f"  {ts}  |  {ec}  |  [NEREGISTROVANA UDALOST]  |  subjekt: {subj}  |  produkt: {prod}")

    # ── Pohled Klient ─────────────────────────────────────────────────
    if klient_events:
        sections.append("\n")
        sections.append("=" * 70)
        sections.append("POHLED: KLIENT")
        sections.append("=" * 70)
        for klient_id, rows in sorted(klient_events.items()):
            # Deduplikuj radky (stejny radek muze byt pridany vicekrat)
            seen_ts = set()
            unique_rows = []
            for r in rows:
                key = (r.get("@timestamp",""), r.get("header.event.type.id",""))
                if key not in seen_ts:
                    seen_ts.add(key)
                    unique_rows.append(r)
            rows_sorted = sorted(unique_rows, key=lambda r: r.get("@timestamp", ""))
            name = next((r.get("header.identities.name","") for r in rows_sorted
                         if r.get("header.identities.name","") not in ("(empty)","-","")), "")
            name_str = name if name else "neznámého jména"
            t_min = format_timestamp(rows_sorted[0].get("@timestamp", ""))
            t_max = format_timestamp(rows_sorted[-1].get("@timestamp", ""))
            sections.append(f"\nKlient: {name_str} ({klient_id})")
            sections.append(f"Období aktivity: {t_min} — {t_max}")
            sections.append(f"Celkem akcí v reportu: {len(rows_sorted)}")
            sections.append("")
            for rd in rows_sorted:
                ec    = rd.get("header.event.type.id", "")
                desc  = CODEBOOK.get(ec.strip())
                ts    = format_timestamp(rd.get("@timestamp", ""))
                actor = rd.get("header.actor.id", "-")
                a_sch = rd.get("header.actor.idSchema", "")
                actor_role = "BaPo" if a_sch == "KBUID" else ("klient" if a_sch == "KBID" else "systém")
                prod  = rd.get("header.products.id", "-")
                if desc:
                    sections.append(f"  {ts}  |  {ec}  |  {desc}  |  aktér: {actor_role} {actor}  |  produkt: {prod}")
                else:
                    sections.append(f"  {ts}  |  {ec}  |  [NEREGISTROVANA UDALOST]  |  aktér: {actor_role} {actor}  |  produkt: {prod}")

    # ── Pohled Účet ───────────────────────────────────────────────────
    if ucet_events:
        sections.append("\n")
        sections.append("=" * 70)
        sections.append("POHLED: ÚČET / PRODUKT")
        sections.append("=" * 70)
        for ucet_id, rows in sorted(ucet_events.items()):
            rows_sorted = sorted(rows, key=lambda r: r.get("@timestamp", ""))
            t_min = format_timestamp(rows_sorted[0].get("@timestamp", ""))
            t_max = format_timestamp(rows_sorted[-1].get("@timestamp", ""))
            sections.append(f"\nÚčet / produkt: {ucet_id}")
            sections.append(f"Období aktivity: {t_min} — {t_max}")
            sections.append(f"Celkem akcí v reportu: {len(rows_sorted)}")
            sections.append("")
            for rd in rows_sorted:
                ec    = rd.get("header.event.type.id", "")
                desc  = CODEBOOK.get(ec.strip())
                ts    = format_timestamp(rd.get("@timestamp", ""))
                actor = rd.get("header.actor.id", "-")
                a_sch = rd.get("header.actor.idSchema", "")
                actor_role = "BaPo" if a_sch == "KBUID" else ("klient" if a_sch == "KBID" else "systém")
                subj  = rd.get("header.identities.id", "-")
                if desc:
                    sections.append(f"  {ts}  |  {ec}  |  {desc}  |  aktér: {actor_role} {actor}  |  subjekt: {subj}")
                else:
                    sections.append(f"  {ts}  |  {ec}  |  [NEREGISTROVANA UDALOST]  |  aktér: {actor_role} {actor}  |  subjekt: {subj}")

    return "\n".join(sections)


def build_report(input_path, output_path):
    print(f"  Nacitam: {input_path}")
    headers, data = parse_kibana_csv(input_path)

    if not headers:
        print("CHYBA: Nelze nacist CSV.")
        sys.exit(1)

    print(f"  Nalezeno sloupcu: {len(headers)}, radku dat: {len(data)}")

    # Vytvor Excel workbook
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Auditni Log"

    # ── Titulni radek ────────────────────────────────────────────────
    gen_time = datetime.now().strftime("%d.%m.%Y %H:%M")
    ws.merge_cells("A1:U1")
    title_cell = ws["A1"]
    title_cell.value = f"KB Fraud Activity Log Viewer  |  Auditni log  |  Generovano: {gen_time}"
    title_cell.font = Font(name="Arial", bold=True, size=11, color=COLOR_HEADER_FG)
    title_cell.fill = PatternFill("solid", fgColor=COLOR_HEADER_BG)
    title_cell.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 22

    # Legenda pro neregistrovane udalosti
    ws.merge_cells("A2:U2")
    leg_cell = ws["A2"]
    leg_cell.value = (
        "UPOZORNENI: Radky oznacene zlutou barvou obsahuji NEREGISTROVANOU auditni udalost "
        "(kod neni v katalogu registrovanych AU). Tato data mohou byt predmetem overeni."
    )
    leg_cell.font = Font(name="Arial", size=9, color=COLOR_WARN_FG, italic=True)
    leg_cell.fill = PatternFill("solid", fgColor=COLOR_WARN_BG)
    leg_cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ws.row_dimensions[2].height = 30

    # ── Hlavicka tabulky ────────────────────────────────────────────
    header_row = 3
    thin = Side(style="thin", color=COLOR_BORDER)
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    output_cols_actual = [c for c in OUTPUT_COLUMNS]

    for col_idx, col_name in enumerate(output_cols_actual, start=1):
        cell = ws.cell(row=header_row, column=col_idx, value=col_name)
        cell.font = Font(name="Arial", bold=True, size=10, color=COLOR_HEADER_FG)
        cell.fill = PatternFill("solid", fgColor=COLOR_HEADER_BG)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border
    ws.row_dimensions[header_row].height = 30

    # Zmraz hlavicku
    ws.freeze_panes = ws.cell(row=header_row + 1, column=1)

    # ── Datove radky ────────────────────────────────────────────────
    all_rows_for_summary = []   # pro souhrnny narativ
    for row_idx, row_data in enumerate(data):
        # Mapuj hodnoty dle pozice v headers
        row_dict = {}
        for i, h in enumerate(headers):
            row_dict[h.strip()] = row_data[i].strip() if i < len(row_data) else ""

        event_code = row_dict.get("header.event.type.id", "")
        event_desc = translate_event(event_code)
        unknown = is_unknown_event(event_code)

        before_raw = row_dict.get("body.objectsBefore", "")
        after_raw  = row_dict.get("body.objectsAfter", "")
        before_text, after_text = parse_objects(event_code, before_raw, after_raw)

        # Narativ pro tento radek
        narativ = build_narrative_row(row_dict, event_code, after_text)
        all_rows_for_summary.append(row_dict)

        # Sestav vystupni radek
        out_row = {
            "Popis události (narativ)":           narativ,
            "Cas udalosti":                       format_timestamp(row_dict.get("@timestamp", "")),
            "ID Aktéra (BaPo / Klient / Systém)": row_dict.get("header.actor.id", ""),
            "Typ ID Aktéra":                      row_dict.get("header.actor.idSchema", ""),
            "Jméno Aktéra":                       row_dict.get("header.actor.name", ""),
            "ID Subjektu (Klient)":               get_identity_id(row_dict),
            "Typ ID Subjektu":                    get_identity_schema(row_dict),
            "Jméno Subjektu":                     get_identity_name(row_dict),
            "Typ Subjektu":                       get_identity_type(row_dict),
            "ID Produktu":                        get_product_id(row_dict),
            "Typ Produktu":                       get_product_type(row_dict),
            "Kód Auditní Události":               event_code,
            "Verze Události":                     get_field(row_dict, "header.event.type.version"),
            "Popis Auditní Události":             event_desc,
            "Zdrojová Komponenta (ID)":           get_field(row_dict, "header.event.source.id"),
            "Zdrojová Komponenta (Název)":        get_field(row_dict, "header.event.source.name"),
            "Korelační ID (traceId)":             get_field(row_dict, "header.event.correlation"),
            "Session ID":                         row_dict.get("header.event.source.session", ""),
            "Stav PRED událostí":                 before_text,
            "Stav PO události":                   after_text,
            "Zdrojový Index (Logman)":            row_dict.get("_index", ""),
        }

        excel_row = header_row + 1 + row_idx
        fill_bg = COLOR_WARN_BG if unknown else (COLOR_ROW_ALT if row_idx % 2 == 0 else COLOR_ROW_NORMAL)
        fill_fg = COLOR_WARN_FG if unknown else "000000"

        # Sloupce kde povolime wrap_text (parsovany obsah)
        wrap_cols = {"Stav PRED událostí", "Stav PO události", "Popis události (narativ)"}

        for col_idx, col_name in enumerate(output_cols_actual, start=1):
            val = out_row.get(col_name, "")
            cell = ws.cell(row=excel_row, column=col_idx, value=val)
            cell.font = Font(name="Arial", size=9, color=fill_fg)
            cell.fill = PatternFill("solid", fgColor=fill_bg)
            cell.alignment = Alignment(vertical="top", wrap_text=(col_name in wrap_cols))
            cell.border = border

        # Vyska radku: vetsi pokud jsou ve stavu vice radku
        max_lines = max(
            before_text.count("\n") + 1 if before_text else 1,
            after_text.count("\n") + 1 if after_text else 1,
        )
        ws.row_dimensions[excel_row].height = max(16, min(max_lines * 14, 120))

    # ── Sirky sloupcu ────────────────────────────────────────────────
    col_widths = {
        1:  60,  # Narativ
        2:  20,  # Cas
        3:  14,  # ID Aktéra
        4:  10,  # Typ ID Aktéra
        5:  18,  # Jméno Aktéra
        6:  16,  # ID Subjektu
        7:  10,  # Typ ID Subjektu
        8:  18,  # Jméno Subjektu
        9:  12,  # Typ Subjektu
        10: 18,  # ID Produktu
        11: 14,  # Typ Produktu
        12: 16,  # Kód Události
        13: 8,   # Verze
        14: 40,  # Popis Události
        15: 20,  # Zdrojová Komponenta ID
        16: 24,  # Zdrojová Komponenta Název
        17: 28,  # Korelační ID
        18: 35,  # Session ID
        19: 35,  # Before
        20: 50,  # After
        21: 35,  # Index
    }
    for col, width in col_widths.items():
        ws.column_dimensions[get_column_letter(col)].width = width

    # Autofilter
    ws.auto_filter.ref = ws.cell(row=header_row, column=1).coordinate + ":" + \
                         ws.cell(row=header_row, column=len(output_cols_actual)).coordinate

    # ── Treti list: Souhrnny narativ ──────────────────────────────────
    ws_narativ = wb.create_sheet("Souhrnný narativ")
    summary_text = build_narrative_summary(all_rows_for_summary)
    summary_lines = summary_text.split("\n")

    ws_narativ.column_dimensions["A"].width = 120

    # Titulni radek
    ws_narativ["A1"] = f"KB Fraud Activity Log Viewer  |  Souhrnný narativ  |  Generováno: {gen_time}"
    ws_narativ["A1"].font = Font(name="Arial", bold=True, size=11, color=COLOR_HEADER_FG)
    ws_narativ["A1"].fill = PatternFill("solid", fgColor=COLOR_HEADER_BG)
    ws_narativ["A1"].alignment = Alignment(horizontal="left", vertical="center")
    ws_narativ.row_dimensions[1].height = 22

    for i, line in enumerate(summary_lines, start=2):
        cell = ws_narativ.cell(row=i, column=1, value=line)
        cell.alignment = Alignment(wrap_text=False, vertical="top")
        if line.startswith("="):
            cell.font = Font(name="Arial", bold=True, size=10, color=COLOR_HEADER_FG)
            cell.fill = PatternFill("solid", fgColor=COLOR_HEADER_BG)
            ws_narativ.row_dimensions[i].height = 18
        elif line.startswith("BaPo:") or line.startswith("Klient:") or line.startswith("Účet"):
            cell.font = Font(name="Arial", bold=True, size=10)
            cell.fill = PatternFill("solid", fgColor=COLOR_ROW_ALT)
            ws_narativ.row_dimensions[i].height = 16
        elif line.startswith("  "):
            cell.font = Font(name="Courier New", size=9)
            ws_narativ.row_dimensions[i].height = 14
        else:
            cell.font = Font(name="Arial", size=9)
            ws_narativ.row_dimensions[i].height = 14

    # ── Druhy list: Codebook prehled ─────────────────────────────────
    ws2 = wb.create_sheet("Codebook (zkratky)")
    ws2["A1"] = "Kód Auditní Události"
    ws2["B1"] = "Popis"
    ws2["A1"].font = Font(name="Arial", bold=True, color=COLOR_HEADER_FG)
    ws2["B1"].font = Font(name="Arial", bold=True, color=COLOR_HEADER_FG)
    ws2["A1"].fill = PatternFill("solid", fgColor=COLOR_HEADER_BG)
    ws2["B1"].fill = PatternFill("solid", fgColor=COLOR_HEADER_BG)
    ws2.column_dimensions["A"].width = 28
    ws2.column_dimensions["B"].width = 60
    for i, (code, label) in enumerate(sorted(CODEBOOK.items()), start=2):
        ws2.cell(row=i, column=1, value=code).font = Font(name="Arial", size=9)
        ws2.cell(row=i, column=2, value=label).font = Font(name="Arial", size=9)
        bg = COLOR_ROW_ALT if i % 2 == 0 else COLOR_ROW_NORMAL
        ws2.cell(row=i, column=1).fill = PatternFill("solid", fgColor=bg)
        ws2.cell(row=i, column=2).fill = PatternFill("solid", fgColor=bg)

    # ── Uloz ─────────────────────────────────────────────────────────
    wb.save(output_path)
    print(f"  Report ulozen: {output_path}")
    print(f"  Zpracovano radku: {len(data)}")

# ─── MAIN ────────────────────────────────────────────────────────────────────
if __name__ == "__main__":
    if len(sys.argv) < 2:
        print(__doc__)
        sys.exit(0)

    input_csv = sys.argv[1]
    if not os.path.exists(input_csv):
        print(f"CHYBA: Soubor nenalezen: {input_csv}")
        sys.exit(1)

    if len(sys.argv) >= 3:
        output_xlsx = sys.argv[2]
    else:
        base = os.path.splitext(input_csv)[0]
        output_xlsx = base + "_REPORT.xlsx"

    print("KB Fraud Activity Log Viewer - Transformace reportu")
    print("=" * 55)
    build_report(input_csv, output_xlsx)
    print("Hotovo.")
