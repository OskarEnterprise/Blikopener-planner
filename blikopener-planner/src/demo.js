// Fictional example data for demo mode. No real people or organisations.
const iso = (offsetDays) => { const d = new Date(); d.setDate(d.getDate() + offsetDays); return d.toISOString().slice(0, 10); };
const be = (s) => s.split('-').reverse().join('/');

export function demoLeads() {
  return [
    {
      fields: {
        organisatie: 'Voorbeeldschool Zonnebloem', btw: 'BE0123.456.789', straat: 'Schoolstraat 1', postcode: '8500', stad: 'Kortrijk', land: 'België',
        voornaam: 'An', achternaam: 'Voorbeeld', email: 'an.voorbeeld@example.org', telefoon: '', oorsprong: 'Rechtstreeks: Email', datumContact: iso(-12),
        vanWie: 'An Voorbeeld, an.voorbeeld@example.org, Voorbeeldschool Zonnebloem', contactHogeschool: 'Collega Howest', blikopenerLead: 'ja', intake: 'ja',
        vraag: 'Workshop prototypen voor 2 klassen 5de middelbaar STEM (± 40 leerlingen), op campus The Enterprise.', doelgroep: 'Gesubsidieerd onderwijs',
        termijn: '3 maanden', verwachting: 'Ontwikkeling nieuw product, proces of dienst', thema: 'onderwijs en leren',
      },
      plan: { status: 'Bevestigd', soort: 'Workshop', gevraagdeData: `${be(iso(9))} 08:30-12:00`, datum: iso(9), start: '08:30', eind: '12:00', locatie: 'The Enterprise, Kortrijk', samenvatting: 'Workshop prototypen, 2 klassen STEM.' },
    },
    {
      fields: {
        organisatie: 'Vzw Buurtwerk Demo', stad: 'Gent', land: 'België', voornaam: 'Bram', achternaam: 'Test', email: 'bram@example.org',
        oorsprong: 'Rechtstreeks: Telefonisch', datumContact: iso(-5), contactHogeschool: 'Collega Howest', blikopenerLead: 'ja',
        vraag: 'Samen nadenken over een makerspace-traject voor jongeren in de buurt.', doelgroep: 'Social profit', termijn: '6 maanden', thema: 'maatschappij en welzijn',
      },
      plan: { status: 'Datum voorgesteld', soort: 'Samenwerking', gevraagdeData: `${be(iso(16))}; ${be(iso(23))}`, samenvatting: 'Verkennend gesprek makerspace-traject.' },
    },
    {
      fields: {
        organisatie: 'Atheneum Fictief', stad: 'Brugge', land: 'België', voornaam: 'Chris', achternaam: 'Proef', email: 'chris.proef@example.org',
        oorsprong: 'Rechtstreeks: Email', datumContact: iso(-30), contactHogeschool: 'Collega Howest', blikopenerLead: 'ja', intake: 'ja', advies: 'ja',
        vraag: 'Workshop onderzoeksposter ontwerpen voor 6de middelbaar.', doelgroep: 'Gesubsidieerd onderwijs', termijn: '3 maanden', thema: 'onderwijs en leren',
      },
      plan: { status: 'Afgerond', soort: 'Workshop', datum: iso(-3), start: '13:00', eind: '15:30', locatie: 'Op school', samenvatting: 'Workshop onderzoeksposter.' },
    },
  ];
}

export function demoMails() {
  return [
    {
      id: 'demo-mail-1', subject: 'FW: Vraag workshop Biotopia', from: 'Collega Howest <collega@howest.be>', received: new Date().toISOString(),
      body: `Hoi team, kunnen jullie dit opnemen? Ik ken de school goed.

Met vriendelijke groeten,
Collega Howest
Projectcoördinator | The Enterprise – Howest
+32 56 00 00 00

---------- Doorgestuurd bericht ----------
Van: Dirk Demo <dirk.demo@example.org>
Datum: ${new Date().toLocaleDateString('nl-BE')}
Onderwerp: Vraag workshop Biotopia

Beste,

Wij zijn het Demo Lyceum (Kerkstraat 10, 8800 Roeselare, BTW BE0987.654.321).
Graag zouden we met 3 klassen van het 2de middelbaar STEM (ongeveer 60 leerlingen) een workshop Biotopia volgen.
Past dinsdag 16 maart of donderdag 18 maart in de voormiddag (8u30 tot 12u)? Bij voorkeur bij jullie op de campus.

Met vriendelijke groeten,
Dirk Demo
Leerkracht wetenschappen
0470 12 34 56`,
    },
    {
      id: 'demo-mail-2', subject: 'Samenwerking rond circulair ontwerp', from: 'Eva Voorbeeld <eva@example.com>', received: new Date(Date.now() - 86400000).toISOString(),
      body: `Hallo,

Ik werk bij Voorbeeld BV, een KMO in Waregem die meubels maakt. We willen onze medewerkers opleiden rond circulair ontwerpen
en zoeken een partner om dit de komende 6 maanden uit te werken. Kunnen we een eerste gesprek inplannen, bv. in de week van 8 februari?

Groeten,
Eva Voorbeeld
Voorbeeld BV – Industrielaan 5, 8790 Waregem`,
    },
  ];
}
