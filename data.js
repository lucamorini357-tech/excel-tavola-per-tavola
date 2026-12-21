/* Dati del corso: fogli, esercizi, quiz. Studio, progetti e cifre sono di esempio. */
(function (G) {
const REG = [
  ['Villa Lago','Lia','Concept','Gen',12],['Villa Lago','Marco','Definitivo','Gen',20],['Scuola Parma','Lia','Rilievo','Gen',8],['Scuola Parma','Giulia','Concept','Gen',15],
  ['Casa Corte','Lia','Esecutivo','Feb',22],['Villa Lago','Giulia','Esecutivo','Feb',18],['Casa Corte','Marco','Rilievo','Feb',6],['Scuola Parma','Lia','Definitivo','Feb',14],
  ['Uffici Nord','Marco','Concept','Feb',10],['Uffici Nord','Lia','Concept','Mar',9],['Villa Lago','Lia','Esecutivo','Mar',16],['Casa Corte','Giulia','Esecutivo','Mar',25],
  ['Scuola Parma','Marco','Definitivo','Mar',11],['Villa Lago','Marco','Direzione lavori','Mar',7],['Uffici Nord','Giulia','Definitivo','Mar',19],['Casa Corte','Lia','Direzione lavori','Mar',5]
];
const TAR = { Lia: 35, Marco: 55, Giulia: 45 };

const T = [];

/* ================= TAVOLA 0 ================= */
T[0] = {
  sheet: {
    name: 'Computo Villa Lago',
    rows: [['Materiale','U.m.','Quantità','Prezzo €','Importo €','Con IVA €','Incidenza'],['Calcestruzzo C25/30','m³',18,115],['Acciaio B450C','kg',1450,1.1],['Laterizio forato 20 cm','m²',220,24],['Isolante EPS 12 cm','m²',300,18],['Intonaco civile','m²',410,16.5],['Parquet rovere','m²',95,68]],
    extra: { D8: 'Totale', D10: 'Aliquota IVA', E10: 0.22, D11: 'Sconto fornitore', E11: 0.05, D13: 'Totale finale', D14: 'Costo medio al m²' },
    pct: ['G', 'E10', 'E11'], cols: 7
  },
  ex: [
    { id: 'e0a', d: 1, title: 'Gli importi del computo', q: 'In E2 scrivi la formula dell\'importo: quantità per prezzo unitario. Usa gli indirizzi delle celle, non i numeri. La formula verrà copiata fino a E7, come con il quadratino di riempimento.', target: 'E2', copy: 'E3:E7', sol: '=C2*D2', hint: 'Importo = Quantità × Prezzo. La quantità di questa riga è in C2, il prezzo in D2. Il segno per moltiplicare è *.' },
    { id: 'e0b', d: 1, title: 'Il totale, a mano', q: 'In E8 calcola il totale degli importi sommando le sei celle una per una con il segno +. Nella Tavola 1 vedrai il modo veloce.', target: 'E8', sol: '=E2+E3+E4+E5+E6+E7', hint: 'Scrivi = e poi gli indirizzi da E2 a E7 separati da +.' },
    { id: 'e0c', d: 2, title: 'Importo con IVA', q: 'L\'aliquota IVA è in E10. In F2 calcola l\'importo IVA compresa. La formula verrà copiata fino a F7: il riferimento all\'aliquota non deve muoversi.', target: 'F2', copy: 'F3:F7', sol: '=E2*(1+$E$10)', hint: 'Importo con IVA = importo × (1 + aliquota). E2 deve scendere riga per riga, E10 no: bloccalo con $E$10 (tasto F4).', why: 'Nelle righe sotto la tua formula punta a E11, E12… invece che all\'aliquota. Hai bloccato E10 con il $?' },
    { id: 'e0d', d: 2, title: 'Incidenza di ogni voce', q: 'In G2 calcola quanto pesa la prima voce sul totale (importo diviso totale in E8). Copiata fino a G7, la somma delle incidenze deve fare 100%. Stavolta nessun aiuto su cosa bloccare.', target: 'G2', copy: 'G3:G7', sol: '=E2/$E$8', hint: 'Incidenza = E2 / E8. Chiediti quale dei due indirizzi deve restare fermo quando copi.', why: 'Copiando, la tua formula divide per E9, E10… Il totale deve restare fermo.' },
    { id: 'e0l', type: 'lab', d: 2, title: 'Laboratorio F4: la tabella delle superfici', q: 'In B2 c\'è la formula =A2*B1, copiata fino a E5. Le larghezze dei locali sono in colonna A, le lunghezze in riga 1: ogni cella deve dare la superficie. Clicca sui due riferimenti per «premere F4» e trova la combinazione che rende giusta tutta la tabella.' },
    { id: 'e0e', d: 3, title: 'Sfida: il totale finale', q: 'Il capo chiede il totale finale in E13: al totale del computo togli lo sconto del fornitore (E11) e poi aggiungi l\'IVA (E10). Tutto in una sola formula.', target: 'E13', sol: '=E8*(1-E11)*(1+E10)', hint: 'Togliere il 5% vuol dire moltiplicare per (1 − sconto). Aggiungere l\'IVA vuol dire moltiplicare per (1 + aliquota). Attenzione alle parentesi.' },
    { id: 'e0f', d: 3, title: 'Sfida: costo medio al m²', q: 'In E14 calcola il costo medio al m² delle finiture: somma gli importi delle sole righe misurate in m² e dividi per la somma delle loro quantità.', target: 'E14', sol: '=(E4+E5+E6+E7)/(C4+C5+C6+C7)', hint: 'Le righe in m² sono la 4, 5, 6 e 7. Servono due parentesi: (somma degli importi) / (somma delle quantità).' }
  ],
  quiz: [
    { q: 'Cosa mostra la barra della formula?', o: ['Il risultato della cella','La formula scritta nella cella','La somma delle celle selezionate','Il nome del foglio'], a: 1, w: 'La cella mostra il risultato, la barra della formula mostra cosa c\'è scritto davvero.' },
    { q: 'Scrivi 16.5 in una cella dell\'Excel italiano. Cosa succede?', o: ['Diventa sedici e mezzo','Viene letto come testo o come data','Excel dà errore #VALORE!','Viene arrotondato a 17'], a: 1, w: 'In italiano il separatore decimale è la virgola: 16,5. Con il punto Excel non riconosce il numero.' },
    { q: 'La formula =B4*$C$1 viene copiata una riga più in basso. Diventa…', o: ['=B5*$C$2','=B4*$C$1','=B5*$C$1','=C5*$C$1'], a: 2, w: 'B4 è relativo e scende a B5; $C$1 è bloccato e resta uguale.' },
    { q: 'Quale tasto mette i $ su un riferimento mentre scrivi la formula?', o: ['F2','F4','Ctrl + 1','Alt + ='], a: 1, w: 'F4 cicla tra relativo, assoluto e i due misti. F2 serve a modificare la cella.' },
    { q: 'Quanto fa =(10+2)*3^2 ?', o: ['108','1296','28','324'], a: 0, w: 'Prima la parentesi (12), poi la potenza (9), poi la moltiplicazione: 12 × 9 = 108.' }
  ]
};

/* ================= TAVOLA 1 ================= */
T[1] = {
  sheet: {
    name: 'Foglio ore · Gennaio',
    rows: [['Progetto','Persona','Fase','Ore'],['Villa Lago','Lia','Concept',12],['Villa Lago','Marco','Definitivo',20],['Scuola Parma','Lia','Rilievo',8],['Scuola Parma','Giulia','Concept',15],['Casa Corte','Lia','Esecutivo',22],['Villa Lago','Giulia','Esecutivo',18],['Casa Corte','Marco','Rilievo',6],['Scuola Parma','Lia','Definitivo',14],['Uffici Nord','Marco','Concept','da stimare'],['Uffici Nord','Lia','',9]],
    extra: { F1: 'Riepilogo', G1: 'Valore', F2: 'Totale ore', F3: 'Media ore', F4: 'Registrazione più lunga', F5: 'Registrazione più corta', F6: 'Righe con le ore', F7: 'Registrazioni', F8: 'Fasi mancanti', F9: 'Ore Villa Lago', F10: 'Media «a mano»', F11: 'Media arrotondata', F12: 'Quota ore di Lia' },
    pct: ['G12'], cols: 7
  },
  ex: [
    { id: 'e1a', d: 1, title: 'Totale ore del mese', q: 'In G2 calcola il totale delle ore (colonna D, righe da 2 a 11) con la funzione SOMMA.', target: 'G2', sol: '=SOMMA(D2:D11)', must: ['SOMMA('], hint: '=SOMMA( poi l\'intervallo dalla prima all\'ultima cella delle ore, separate da due punti, poi chiudi la parentesi.' },
    { id: 'e1b', d: 1, title: 'Ore medie per registrazione', q: 'In G3 calcola la media delle ore in colonna D.', target: 'G3', sol: '=MEDIA(D2:D11)', must: ['MEDIA('], hint: 'Stessa struttura di SOMMA: =MEDIA(D2:D11). «da stimare» viene ignorato.' },
    { id: 'e1c', d: 1, title: 'La registrazione più lunga', q: 'In G4 trova il numero di ore più alto.', target: 'G4', sol: '=MAX(D2:D11)', must: ['MAX('], hint: '=MAX( intervallo delle ore ).' },
    { id: 'e1d', d: 1, title: 'La registrazione più corta', q: 'In G5 trova il numero di ore più basso.', target: 'G5', sol: '=MIN(D2:D11)', must: ['MIN('], hint: '=MIN( intervallo delle ore ).' },
    { id: 'e1e', d: 2, title: 'Righe con le ore inserite', q: 'In G6 conta quante celle della colonna D contengono un numero.', target: 'G6', sol: '=CONTA.NUMERI(D2:D11)', must: ['CONTA.NUMERI('], hint: 'Ti serve la funzione che conta solo i numeri.' },
    { id: 'e1f', d: 2, title: 'Quante registrazioni in tutto', q: 'In G7 conta quante righe ha il foglio ore. Scegli tu la colonna e la funzione giusta.', target: 'G7', sol: '=CONTA.VALORI(A2:A11)', must: ['CONTA.VALORI('], hint: 'Conta una colonna sempre compilata, come quella dei progetti. Sono testi: CONTA.NUMERI darebbe 0.' },
    { id: 'e1g', d: 2, title: 'Fasi mancanti', q: 'In G8 conta quante righe hanno la fase non compilata.', target: 'G8', sol: '=CONTA.VUOTE(C2:C11)', must: ['CONTA.VUOTE('], hint: 'C\'è una funzione che conta proprio le celle vuote. La fase è in colonna C.' },
    { id: 'e1h', d: 2, title: 'Solo la Villa Lago', q: 'In G9 somma soltanto le ore della Villa Lago (righe 2, 3 e 7) con una sola SOMMA a più argomenti.', target: 'G9', sol: '=SOMMA(D2:D3;D7)', must: ['SOMMA('], hint: 'Il primo argomento è l\'intervallo D2:D3, il secondo la cella D7. Separali con il punto e virgola.' },
    { id: 'e1i', d: 3, title: 'Sfida: la media senza MEDIA', q: 'In G10 ricava la media delle ore senza usare MEDIA: dividi il totale per il numero giusto di celle.', target: 'G10', sol: '=SOMMA(D2:D11)/CONTA.NUMERI(D2:D11)', must: ['SOMMA('], not: ['MEDIA('], hint: 'Totale ore diviso il conteggio dei numeri. Prova anche con CONTA.VALORI e guarda cosa cambia.' },
    { id: 'e1j', d: 3, title: 'Sfida: una funzione dentro l\'altra', q: 'In G11 calcola la media delle ore arrotondata a un decimale, in una sola formula. Ti serve la funzione ARROTONDA(numero; decimali).', target: 'G11', sol: '=ARROTONDA(MEDIA(D2:D11);1)', must: ['ARROTONDA(', 'MEDIA('], hint: 'Il «numero» di ARROTONDA è la tua MEDIA: =ARROTONDA(MEDIA(…);1).' },
    { id: 'e1k', d: 3, title: 'Sfida: la quota di Lia', q: 'In G12 calcola che percentuale del totale ore (G2) ha fatto Lia. Le sue righe sono la 2, 4, 6, 9 e 11.', target: 'G12', sol: '=SOMMA(D2;D4;D6;D9;D11)/G2', must: ['SOMMA('], hint: 'Somma le cinque celle di Lia con i punti e virgola, poi dividi per il totale in G2. Nella Tavola 2 lo farai in un colpo con SOMMA.SE.' }
  ],
  quiz: [
    { q: 'In D2:D5 ci sono 10, vuota, 0, 20. Quanto fa =MEDIA(D2:D5)?', o: ['7,5','10','15','#DIV/0!'], a: 1, w: 'La cella vuota è ignorata, lo zero no: (10 + 0 + 20) / 3 = 10.' },
    { q: 'In A2:A6 ci sono 3 nomi di progetto e 2 celle vuote. Quanto fa =CONTA.NUMERI(A2:A6)?', o: ['3','5','2','0'], a: 3, w: 'I nomi sono testo: CONTA.NUMERI conta solo i numeri. Per contarli serve CONTA.VALORI.' },
    { q: 'Hai scritto =SUM(D2:D11). Che cosa compare?', o: ['Il totale','#NOME?','#VALORE!','#RIF!'], a: 1, w: 'Nell\'Excel italiano la funzione si chiama SOMMA: un nome sconosciuto dà #NOME?.' },
    { q: 'Qual è il modo corretto di sommare D2:D4 e la cella F9?', o: ['=SOMMA(D2:D4,F9)','=SOMMA(D2:D4;F9)','=SOMMA(D2-D4;F9)','=SOMMA(D2:D4+F9)'], a: 1, w: 'Più argomenti si separano con il punto e virgola.' },
    { q: 'Una cella mostra #####. Che cosa fai?', o: ['Correggo la formula','Allargo la colonna','Elimino la riga','Cambio il formato in testo'], a: 1, w: 'Non è un errore: il numero non ci sta. Doppio clic sul bordo destro dell\'intestazione della colonna.' }
  ]
};

/* ================= TAVOLA 2 ================= */
T[2] = {
  sheet: {
    name: 'Registro ore · primo trimestre',
    rows: [['Progetto','Persona','Fase','Mese','Ore'], ...REG],
    extra: { G1: 'Domanda', H1: 'Risposta', G2: 'Registrazioni di Lia', G3: 'Ore Villa Lago', G4: 'Registrazioni sopra 15 ore', G5: 'Ore di Lia su Villa Lago', G6: 'Esecutivo a marzo', G7: 'Media ore di Giulia', G8: 'Ore delle fasi «D…»', G9: 'Ore di Marco senza DL', G10: 'Lia, Feb–Mar, sopra 10 h', G12: 'Progetto da analizzare', H12: 'Scuola Parma', G13: 'Ore del progetto scelto', G15: 'Persona', H15: 'Ore', G16: 'Marco', G17: 'Lia', G18: 'Giulia' },
    hdr: ['G15:H15'], cols: 8
  },
  ex: [
    { id: 'e2a', d: 1, title: 'Quante volte compare Lia', q: 'In H2 conta quante registrazioni ha fatto Lia, con CONTA.SE.', target: 'H2', sol: '=CONTA.SE(B2:B17;"Lia")', must: ['CONTA.SE('], hint: '=CONTA.SE(dove cercare; cosa cercare). Il testo del criterio va tra virgolette: "Lia".' },
    { id: 'e2b', d: 1, title: 'Ore della Villa Lago', q: 'In H3 somma le ore del progetto Villa Lago con SOMMA.SE.', target: 'H3', sol: '=SOMMA.SE(A2:A17;"Villa Lago";E2:E17)', must: ['SOMMA.SE('], hint: '=SOMMA.SE(intervallo del criterio; criterio; intervallo da sommare). Il criterio guarda la colonna A, la somma la colonna E.' },
    { id: 'e2c', d: 1, title: 'Registrazioni lunghe', q: 'In H4 conta le registrazioni con più di 15 ore.', target: 'H4', sol: '=CONTA.SE(E2:E17;">15")', must: ['CONTA.SE('], hint: 'Anche il confronto va tra virgolette: ">15".' },
    { id: 'e2d', d: 2, title: 'Due condizioni insieme', q: 'In H5 somma le ore di Lia sul progetto Villa Lago.', target: 'H5', sol: '=SOMMA.PIÙ.SE(E2:E17;A2:A17;"Villa Lago";B2:B17;"Lia")', must: ['SOMMA.PIÙ.SE('], hint: 'Con SOMMA.PIÙ.SE l\'intervallo da sommare va per primo, poi le coppie intervallo;criterio.' },
    { id: 'e2e', d: 2, title: 'Esecutivo a marzo', q: 'In H6 conta le registrazioni di marzo («Mar») in fase Esecutivo.', target: 'H6', sol: '=CONTA.PIÙ.SE(D2:D17;"Mar";C2:C17;"Esecutivo")', must: ['CONTA.PIÙ.SE('], hint: 'CONTA.PIÙ.SE vuole solo coppie intervallo;criterio.' },
    { id: 'e2f', d: 2, title: 'La media di Giulia', q: 'In H7 calcola la media ore delle registrazioni di Giulia.', target: 'H7', sol: '=MEDIA.SE(B2:B17;"Giulia";E2:E17)', must: ['MEDIA.SE('], hint: 'MEDIA.SE ha la stessa struttura di SOMMA.SE.' },
    { id: 'e2g', d: 2, title: 'Il carattere jolly', q: 'In H8 somma le ore di tutte le fasi che iniziano con la lettera D (Definitivo e Direzione lavori) con un solo criterio.', target: 'H8', sol: '=SOMMA.SE(C2:C17;"D*";E2:E17)', must: ['SOMMA.SE(', '*'], hint: 'L\'asterisco * sostituisce qualsiasi testo: "D*" vuol dire «inizia con D».' },
    { id: 'e2i', d: 3, title: 'Sfida: tutto tranne…', q: 'In H9 somma le ore di Marco escludendo la Direzione lavori.', target: 'H9', sol: '=SOMMA.PIÙ.SE(E2:E17;B2:B17;"Marco";C2:C17;"<>Direzione lavori")', must: ['SOMMA.PIÙ.SE('], hint: '"<>" vuol dire «diverso da»: "<>Direzione lavori".' },
    { id: 'e2j', d: 3, title: 'Sfida: tre condizioni', q: 'In H10 somma le ore di Lia fuori da gennaio, contando solo le registrazioni sopra le 10 ore.', target: 'H10', sol: '=SOMMA.PIÙ.SE(E2:E17;B2:B17;"Lia";D2:D17;"<>Gen";E2:E17;">10")', must: ['SOMMA.PIÙ.SE('], hint: 'Tre coppie: persona = Lia, mese diverso da Gen, ore > 10. La colonna delle ore può essere sia da sommare sia un criterio.' },
    { id: 'e2h', d: 3, title: 'Sfida: il criterio in una cella', q: 'Il capo scrive in H12 il progetto che vuole analizzare. In H13 somma le ore di quel progetto, senza scriverne il nome nella formula: se lui cambia H12, il risultato deve aggiornarsi.', target: 'H13', sol: '=SOMMA.SE(A2:A17;H12;E2:E17)', must: ['SOMMA.SE(', 'H12'], not: ['"SCUOLA'], hint: 'Al posto di "Scuola Parma" metti l\'indirizzo H12, senza virgolette.' },
    { id: 'e2k', d: 3, title: 'Sfida: il riepilogo per persona', q: 'In H16 scrivi una SOMMA.SE che prende il nome da G16. Verrà copiata in H17 e H18: decidi tu cosa bloccare con il $.', target: 'H16', copy: 'H17:H18', sol: '=SOMMA.SE($B$2:$B$17;G16;$E$2:$E$17)', must: ['SOMMA.SE('], hint: 'Gli intervalli dei dati devono restare fermi ($B$2:$B$17 e $E$2:$E$17), il criterio G16 deve scendere.', why: 'Copiando, gli intervalli scivolano in basso e perdono delle righe. Blocca gli intervalli dei dati con F4.' }
  ],
  quiz: [
    { q: 'Qual è l\'ordine degli argomenti di SOMMA.SE?', o: ['Somma; intervallo; criterio','Intervallo; criterio; somma','Criterio; intervallo; somma','Intervallo; somma; criterio'], a: 1, w: 'SOMMA.SE(intervallo; criterio; [int_somma]). In SOMMA.PIÙ.SE invece l\'intervallo da sommare va per primo.' },
    { q: 'Come scrivi il criterio «maggiore o uguale a 20»?', o: ['>=20','">=20"','"=>20"','>="20"'], a: 1, w: 'Operatore e valore stanno insieme tra virgolette: ">=20".' },
    { q: 'Il limite è nella cella H1. Come scrivi «maggiore di H1» come criterio?', o: ['">H1"','">"&H1','>H1','"&>H1"'], a: 1, w: 'L\'operatore va tra virgolette e si unisce alla cella con &: ">"&H1. Con ">H1" Excel cercherebbe il testo «H1».' },
    { q: 'Cosa trova il criterio "*Parma*"?', o: ['Solo «Parma»','Testi che iniziano con Parma','Testi che contengono Parma','Testi che finiscono con Parma'], a: 2, w: 'L\'asterisco prima e dopo vuol dire «qualsiasi testo prima e dopo»: quindi «contiene».' },
    { q: 'Ti serve contare le righe con progetto Villa Lago E persona Lia. Quale funzione?', o: ['CONTA.SE','CONTA.PIÙ.SE','SOMMA.PIÙ.SE','CONTA.VALORI'], a: 1, w: 'Più condizioni da rispettare insieme: CONTA.PIÙ.SE.' }
  ]
};

/* ================= TAVOLA 3 ================= */
T[3] = {
  sheet: {
    name: 'Budget commesse',
    rows: [['Commessa','Budget €','Speso €','Avanzamento','Stato','Residuo €','% speso','Semaforo','Controllo','Semaforo 2'],['Villa Lago',48000,51200,0.85],['Scuola Parma',120000,96500,0.7],['Casa Corte',35000,35000,1],['Uffici Nord',64000,22400,0.3],['Biblioteca Est',90000,98100,0.95],['Asilo Sud','',4200,0.1],['Loft Navigli',28000,12900,0.4],['Cantina Colli',56000,61800,0.9]],
    extra: { L1: 'Domanda', M1: 'Risposta', L2: 'Commesse sforate', L3: 'Speso sulle sforate', L4: 'Avanz. medio in budget > 50%', L5: 'Situazione dello studio' },
    pct: ['D', 'G', 'M4'], cols: 13
  },
  ex: [
    { id: 'e3a', d: 1, title: 'Sforato o in budget', q: 'In E2 scrivi «Sforato» se lo speso supera il budget, altrimenti «In budget». La formula verrà copiata fino a E9.', target: 'E2', copy: 'E3:E9', sol: '=SE(C2>B2;"Sforato";"In budget")', must: ['SE('], hint: '=SE(condizione; valore se vero; valore se falso). La condizione è C2>B2; i testi vanno tra virgolette.' },
    { id: 'e3b', d: 1, title: 'Il residuo', q: 'In F2 calcola il budget residuo (budget meno speso), ma se la commessa è sforata scrivi 0.', target: 'F2', copy: 'F3:F9', sol: '=SE(C2>B2;0;B2-C2)', must: ['SE('], hint: 'Stessa condizione di prima: se vero 0, se falso B2-C2. I numeri e i calcoli non vanno tra virgolette.' },
    { id: 'e3c', d: 2, title: 'Percentuale spesa, senza errori', q: 'In G2 calcola speso diviso budget. L\'Asilo Sud non ha ancora un budget: lì deve comparire «n.d.» invece di un errore.', target: 'G2', copy: 'G3:G9', sol: '=SE.ERRORE(C2/B2;"n.d.")', must: ['SE.ERRORE('], hint: '=SE.ERRORE(calcolo; cosa mostrare se il calcolo dà errore).' },
    { id: 'e3d', d: 2, title: 'Il semaforo', q: 'In H2: «Rosso» se lo speso supera il budget di oltre il 10%, «Giallo» se lo supera di meno, «Verde» altrimenti. Serve un SE dentro un altro SE.', target: 'H2', copy: 'H3:H9', sol: '=SE(C2>B2*1,1;"Rosso";SE(C2>B2;"Giallo";"Verde"))', must: ['SE('], hint: 'Parti dal caso più grave: SE(C2>B2*1,1;"Rosso"; …). Al posto dei puntini metti un secondo SE per giallo e verde.' },
    { id: 'e3e', d: 2, title: 'Due condizioni con E', q: 'In I2 scrivi «Da verificare» se l\'avanzamento è sotto il 50% E lo speso supera il 40% del budget; altrimenti lascia la cella vuota ("").', target: 'I2', copy: 'I3:I9', sol: '=SE(E(D2<0,5;C2>B2*0,4);"Da verificare";"")', must: ['SE(', 'E('], hint: 'La condizione è E(D2<0,5; C2>B2*0,4). Per la cella vuota usa due virgolette senza niente in mezzo: "".' },
    { id: 'e3f', d: 3, title: 'Sfida: il semaforo con PIÙ.SE', q: 'In J2 riscrivi il semaforo della colonna H con PIÙ.SE, senza SE nidificati.', target: 'J2', copy: 'J3:J9', sol: '=PIÙ.SE(C2>B2*1,1;"Rosso";C2>B2;"Giallo";VERO;"Verde")', must: ['PIÙ.SE('], hint: 'PIÙ.SE(cond1; valore1; cond2; valore2; …). Per il «tutti gli altri casi» usa VERO come ultima condizione.' },
    { id: 'e3g', d: 2, title: 'Quante sforate', q: 'In M2 conta le commesse sforate usando la colonna Stato.', target: 'M2', sol: '=CONTA.SE(E2:E9;"Sforato")', must: ['CONTA.SE('], hint: 'Riprendi CONTA.SE dalla Tavola 2.' },
    { id: 'e3h', d: 3, title: 'Sfida: speso sulle sforate', q: 'In M3 somma lo speso delle sole commesse sforate.', target: 'M3', sol: '=SOMMA.SE(E2:E9;"Sforato";C2:C9)', must: ['SOMMA.SE('], hint: 'Criterio sulla colonna E, somma sulla colonna C.' },
    { id: 'e3i', d: 3, title: 'Sfida: media con due criteri', q: 'In M4 calcola l\'avanzamento medio delle commesse «In budget» con avanzamento sopra il 50%.', target: 'M4', sol: '=MEDIA.PIÙ.SE(D2:D9;E2:E9;"In budget";D2:D9;">0,5")', must: ['MEDIA.PIÙ.SE('], hint: 'MEDIA.PIÙ.SE(intervallo della media; criteri…). Il 50% si scrive ">0,5" oppure ">50%".' },
    { id: 'e3j', d: 3, title: 'Sfida: il verdetto', q: 'In M5 scrivi «Studio sopra budget» se lo speso totale supera il budget totale, altrimenti «Studio nel budget».', target: 'M5', sol: '=SE(SOMMA(C2:C9)>SOMMA(B2:B9);"Studio sopra budget";"Studio nel budget")', must: ['SE(', 'SOMMA('], hint: 'La condizione confronta due SOMMA: SOMMA(C2:C9)>SOMMA(B2:B9).' }
  ],
  quiz: [
    { q: 'Cosa restituisce =SE(B2>100;"Alto") se B2 vale 50?', o: ['""','FALSO','#N/D','0'], a: 1, w: 'Se manca il terzo argomento e la condizione è falsa, SE restituisce FALSO.' },
    { q: 'Quale formula è scritta bene?', o: ['=SE(A2="Sì";1;0)','=SE(A2=Sì;1;0)','=SE(A2="Sì",1,0)','=SE("A2"="Sì";1;0)'], a: 0, w: 'Il testo va tra virgolette, l\'indirizzo no, e gli argomenti si separano con ;.' },
    { q: 'E(A2>10;A2<20) è VERO quando A2 vale…', o: ['10','15','20','25'], a: 1, w: 'E vuole tutte le condizioni vere: solo 15 è maggiore di 10 e minore di 20.' },
    { q: 'Perché in PIÙ.SE si mette VERO come ultima condizione?', o: ['È obbligatorio','Fa da «altrimenti» per tutti gli altri casi','Evita #DIV/0!','Rende la formula più veloce'], a: 1, w: 'VERO è sempre vero: se nessuna condizione prima è soddisfatta, vince l\'ultima coppia.' },
    { q: 'Cosa fa =SE.ERRORE(A2/B2;0) se B2 è vuota?', o: ['Dà #DIV/0!','Restituisce 0','Restituisce A2','Restituisce FALSO'], a: 1, w: 'La divisione darebbe #DIV/0!, quindi SE.ERRORE mostra il valore alternativo: 0.' }
  ]
};

/* ================= TAVOLA 4 ================= */
T[4] = {
  sheet: {
    name: 'Listino e ordine',
    rows: [['Codice','Materiale','Fornitore','U.m.','Prezzo €'],['CLS25','Calcestruzzo C25/30','Betonval','m³',115],['ACC450','Acciaio B450C','Ferrosud','kg',1.1],['LAT20','Laterizio forato 20 cm','Fornaci Po','m²',24],['EPS12','Isolante EPS 12 cm','Termoplus','m²',18],['INT01','Intonaco civile','Edilcolor','m²',16.5],['PAR14','Parquet rovere 14 mm','Legnoarte','m²',68],['GRS60','Gres 60x60','Ceramica Emilia','m²',39],['SER40','Serramento PVC','Finestra Nord','n',640],[],['Codice','Quantità','Materiale','Prezzo €','Importo €','Fornitore'],['PAR14',95],['CLS25',18],['GRS60',140],['EPS12',300],['LGN99',12],['SER40',14]],
    extra: { H1: 'Da €', I1: 'Sconto', H2: 0, I2: 0, H3: 5000, I3: 0.03, H4: 10000, I4: 0.05, H5: 20000, I5: 0.08, H7: 'Domanda', I7: 'Risposta', H8: 'Totale ordine', H9: 'Sconto applicabile', H10: 'Totale netto in una formula', H12: 'Materiale cercato', I12: 'Gres 60x60', H13: 'Codice con CERCA.X', H14: 'Codice con INDICE/CONFRONTA', H15: 'Materiale più caro' },
    pct: ['I2', 'I3', 'I4', 'I5', 'I9'], hdr: ['A11:F11', 'H7:I7'], cols: 9
  },
  ex: [
    { id: 'e4a', d: 1, title: 'Il nome del materiale', q: 'In C12 usa CERCA.VERT per trovare nel listino (A2:E9) il materiale del codice in A12. Verrà copiata fino a C17. Il codice LGN99 non esiste: lì vedrai #N/D, ed è giusto così.', target: 'C12', copy: 'C13:C17', sol: '=CERCA.VERT(A12;$A$2:$E$9;2;FALSO)', must: ['CERCA.VERT('], miss: [['FALSO', 'Manca FALSO come quarto argomento: senza, CERCA.VERT usa la corrispondenza approssimata e sui codici sbaglia in silenzio.']], hint: '=CERCA.VERT(cosa cerco; dove; numero colonna; FALSO). Il listino va bloccato con $, il materiale è la colonna 2, FALSO vuol dire corrispondenza esatta.', why: 'Copiando, il listino scivola verso il basso. Bloccalo: $A$2:$E$9.' },
    { id: 'e4b', d: 1, title: 'Il prezzo', q: 'In D12 trova il prezzo unitario dello stesso codice. Copiata fino a D17.', target: 'D12', copy: 'D13:D17', sol: '=CERCA.VERT(A12;$A$2:$E$9;5;FALSO)', must: ['CERCA.VERT('], miss: [['FALSO', 'Manca FALSO come quarto argomento: senza, CERCA.VERT usa la corrispondenza approssimata e sui codici sbaglia in silenzio.']], hint: 'Come prima, cambia solo il numero di colonna: il prezzo è la quinta colonna del listino.' },
    { id: 'e4c', d: 2, title: 'Importo senza errori', q: 'In E12 calcola quantità per prezzo. Dove il codice non esiste deve comparire 0, non un errore.', target: 'E12', copy: 'E13:E17', sol: '=SE.ERRORE(B12*D12;0)', must: ['SE.ERRORE('], hint: 'Avvolgi il calcolo B12*D12 in SE.ERRORE(…;0).' },
    { id: 'e4e', d: 2, title: 'Totale ordine', q: 'In I8 somma gli importi dell\'ordine.', target: 'I8', sol: '=SOMMA(E12:E17)', must: ['SOMMA('], hint: 'Una semplice SOMMA della colonna Importo.' },
    { id: 'e4f', d: 2, title: 'Lo sconto a scaglioni', q: 'Nella tabella H1:I5 ci sono gli sconti per scaglione di spesa. In I9 trova lo sconto che spetta al totale in I8. Qui serve la corrispondenza approssimata.', target: 'I9', sol: '=CERCA.VERT(I8;H2:I5;2;VERO)', must: ['CERCA.VERT('], hint: 'Con VERO come quarto argomento CERCA.VERT prende lo scaglione più alto che non supera il valore. La prima colonna deve essere in ordine crescente.' },
    { id: 'e4d', d: 2, title: 'Il fornitore con CERCA.X', q: 'In F12 trova il fornitore con CERCA.X. Se il codice non esiste scrivi «Codice non trovato», usando il quarto argomento di CERCA.X.', target: 'F12', copy: 'F13:F17', sol: '=CERCA.X(A12;$A$2:$A$9;$C$2:$C$9;"Codice non trovato")', must: ['CERCA.X('], hint: '=CERCA.X(cosa cerco; colonna dove cerco; colonna da restituire; "se non trovato"). Blocca le colonne con $.' },
    { id: 'e4g', d: 3, title: 'Sfida: cercare verso sinistra', q: 'Il capo conosce solo il nome del materiale (I12). In I13 trova il suo codice. Con CERCA.VERT non si può: il codice sta a sinistra.', target: 'I13', sol: '=CERCA.X(I12;B2:B9;A2:A9)', must: ['CERCA.X('], hint: 'Con CERCA.X la colonna dove cerchi e quella da restituire sono indipendenti: cerchi in B, restituisci A.' },
    { id: 'e4h', d: 3, title: 'Sfida: INDICE e CONFRONTA', q: 'In I14 ottieni lo stesso codice con la coppia classica INDICE + CONFRONTA (la troverai in tanti file vecchi).', target: 'I14', sol: '=INDICE(A2:A9;CONFRONTA(I12;B2:B9;0))', must: ['INDICE(', 'CONFRONTA('], hint: 'CONFRONTA(I12;B2:B9;0) dice in che riga è il materiale; INDICE(A2:A9; quella riga) restituisce il codice.' },
    { id: 'e4i', d: 3, title: 'Sfida: totale netto in una formula', q: 'In I10 calcola il totale scontato senza usare le celle di appoggio I8 e I9: somma, cerca lo scaglione e applica lo sconto in una sola formula.', target: 'I10', sol: '=SOMMA(E12:E17)*(1-CERCA.X(SOMMA(E12:E17);H2:H5;I2:I5;;-1))', must: ['SOMMA('], not: ['I8', 'I9'], hint: 'CERCA.X con quinto argomento -1 trova la corrispondenza esatta o il valore più piccolo successivo. In alternativa CERCA.VERT(…;VERO).' },
    { id: 'e4j', d: 3, title: 'Sfida: il materiale più caro', q: 'In I15 trova il nome del materiale con il prezzo unitario più alto.', target: 'I15', sol: '=CERCA.X(MAX(E2:E9);E2:E9;B2:B9)', must: ['MAX('], hint: 'Prima trova il prezzo più alto con MAX, poi cerca quel valore nella colonna dei prezzi e restituisci il materiale.' }
  ],
  quiz: [
    { q: 'In CERCA.VERT, cosa indica il terzo argomento?', o: ['La riga','Il numero di colonna della tabella da restituire','La colonna del foglio (A, B, C…)','Il tipo di corrispondenza'], a: 1, w: 'È la posizione della colonna dentro la tabella selezionata, contando da 1, non la lettera del foglio.' },
    { q: 'Hai dimenticato FALSO in CERCA.VERT su codici non ordinati. Cosa rischi?', o: ['Un errore #NOME?','Risultati sbagliati senza nessun avviso','Niente, FALSO è predefinito','Un #RIF!'], a: 1, w: 'Il valore predefinito è VERO (approssimata): su dati non ordinati restituisce valori sbagliati in silenzio. È l\'errore più insidioso.' },
    { q: 'Qual è il vantaggio principale di CERCA.X?', o: ['È più corta da scrivere','Cerca anche a sinistra ed è esatta per impostazione','Funziona solo con i numeri','Non ha bisogno di $'], a: 1, w: 'CERCA.X sceglie liberamente la colonna di ricerca e quella di risultato, è esatta di default e ha l\'argomento «se non trovato».' },
    { q: 'Cosa significa #N/D in una ricerca?', o: ['Il valore cercato non c\'è','Divisione per zero','Nome della funzione errato','Colonna troppo stretta'], a: 0, w: '#N/D = non disponibile: il valore cercato non è presente.' },
    { q: 'Cosa restituisce CONFRONTA("PAR14";A2:A9;0) se PAR14 è in A7?', o: ['7','6','PAR14','Il prezzo'], a: 1, w: 'CONFRONTA restituisce la posizione dentro l\'intervallo: A7 è il sesto elemento di A2:A9.' }
  ]
};

/* ================= TAVOLA 5 ================= */
T[5] = {
  sheet: {
    name: 'Consegne',
    rows: [['Progetto','Fase','Consegna','Giorni alla consegna','Ore stimate','Ore spese','Stato','','','Fasi'],['Villa Lago','Esecutivo','15/01/2027',8,120,96,'In corso','','','Rilievo'],['Scuola Parma','Definitivo','02/02/2027',26,200,214,'In corso','','','Concept'],['Casa Corte','Direzione lavori','20/12/2026',-3,60,58,'Consegnato','','','Definitivo'],['Uffici Nord','Concept','11/01/2027',4,80,35,'In corso','','','Esecutivo'],['Biblioteca Est','Esecutivo','28/02/2027',52,150,162,'In corso','','','Direzione lavori'],['Asilo Sud','Rilievo','18/12/2026',1,24,30,'In ritardo'],['Loft Navigli','Definitivo','05/03/2027',57,90,40,'Da iniziare'],['Cantina Colli','Concept','22/01/2027',15,40,41,'In corso']],
    extra: {}, cols: 10
  },
  ex: [
    { id: 'e5a', type: 'cf', d: 1, title: 'Consegne vicine', q: 'Regola su D2:D9: evidenzia le consegne entro 7 giorni (scadute comprese). Scrivi la formula pensando alla prima cella, D2.', range: 'D2:D9', sol: '=D2<=7', hint: 'Una formula di formattazione condizionale deve dare VERO o FALSO: =D2<=7.' },
    { id: 'e5b', type: 'cf', d: 2, title: 'Righe fuori budget', q: 'Regola su tutta la tabella A2:G9: colora l\'intera riga quando le ore spese superano le stimate. La formula è scritta per la cella A2.', range: 'A2:G9', sol: '=$F2>$E2', hint: 'Per colorare tutta la riga, la colonna deve restare ferma mentre la riga scende: $F2 e $E2.', why: 'Nelle altre colonne la tua formula guarda le colonne sbagliate. Blocca le lettere con il $ davanti.' },
    { id: 'e5c', type: 'cf', d: 2, title: 'Righe in allarme', q: 'Sempre su A2:G9: colora la riga se lo stato è «In ritardo» oppure se la consegna è già passata (giorni negativi).', range: 'A2:G9', sol: '=O($G2="In ritardo";$D2<0)', hint: 'Usa O(…;…) con due condizioni, e ricordati i $ davanti alle colonne.' },
    { id: 'e5d', type: 'cf', d: 3, title: 'Sfida: sforamento oltre il 10%', q: 'Su F2:F9: evidenzia le ore spese che superano di oltre il 10% le ore stimate.', range: 'F2:F9', sol: '=F2>E2*1,1', hint: 'Oltre il 10% vuol dire maggiore di stimate × 1,1.' },
    { id: 'e5e', type: 'cf', d: 3, title: 'Sfida: la commessa più pesante', q: 'Su A2:G9: colora solo la riga con più ore spese in assoluto.', range: 'A2:G9', sol: '=$F2=MAX($F$2:$F$9)', must: ['MAX('], hint: 'La riga è quella in cui F è uguale al MAX della colonna. Il MAX va bloccato tutto ($F$2:$F$9), la cella confrontata solo nella colonna ($F2).' },
    { id: 'e5f', type: 'dv', d: 1, title: 'Menu a tendina delle fasi', q: 'Imposta la convalida sulla colonna Fase (B2:B9) perché si possa scegliere solo una fase dall\'elenco in J2:J6.', want: { allow: 'Elenco', source: ['$J$2:$J$6', 'J2:J6', '=$J$2:$J$6', '=J2:J6', 'Rilievo;Concept;Definitivo;Esecutivo;Direzione lavori'] }, test: { col: 'B', options: ['Rilievo', 'Concept', 'Definitivo', 'Esecutivo', 'Direzione lavori'] }, hint: 'Consenti: Elenco. Origine: seleziona J2:J6 (Excel scrive =$J$2:$J$6).' },
    { id: 'e5g', type: 'dv', d: 2, title: 'Solo ore sensate', q: 'Sulle ore stimate (E2:E9) consenti solo numeri interi tra 1 e 500, e scrivi un messaggio di errore chiaro.', want: { allow: 'Numero intero', op: 'tra', min: 1, max: 500, msg: true }, hint: 'Consenti: Numero intero. Dati: tra. Minimo 1, massimo 500. Poi la scheda «Messaggio di errore».' },
    { id: 'e5h', type: 'dv', d: 3, title: 'Sfida: niente progetti doppi', q: 'Sulla colonna Progetto (A2:A9) impedisci di scrivere due volte lo stesso nome. Serve la convalida Personalizzata con una formula scritta per A2.', want: { allow: 'Personalizzato', formula: '=CONTA.SE($A$2:$A$9;A2)=1' }, hint: 'La formula deve essere VERA quando il nome compare una sola volta: =CONTA.SE($A$2:$A$9;A2)=1.' }
  ],
  quiz: [
    { q: 'Nella cella c\'è 0,85 con formato Percentuale. Cosa vedi?', o: ['0,85%','85%','8,5%','0,85'], a: 1, w: 'Il formato moltiplica per 100 solo la visualizzazione: il valore resta 0,85.' },
    { q: 'Cambiare il formato di una cella cambia il valore usato nei calcoli?', o: ['Sì, sempre','No, cambia solo come appare','Solo per le date','Solo per i decimali'], a: 1, w: 'Il formato è un vestito: 12,3456 mostrato con due decimali vale ancora 12,3456 nei calcoli.' },
    { q: 'Una regola su A2:G9 con formula =$F2>$E2. Cosa colora?', o: ['Solo la colonna F','Le righe intere dove F supera E','Solo la cella A2','Niente, manca il $ sulla riga'], a: 1, w: 'Il $ blocca le colonne, la riga scende: ogni cella della riga guarda F ed E della sua riga.' },
    { q: 'Con il codice formato 0 "m²", il numero 120 appare come…', o: ['120','120 m²','0 m²','"120 m²"'], a: 1, w: 'Il testo tra virgolette nel formato si aggiunge alla visualizzazione, ma la cella resta un numero.' },
    { q: 'Dove trovi la convalida dati?', o: ['Home > Stili','Dati > Strumenti dati > Convalida dati','Inserisci > Tabella','Formule > Gestione nomi'], a: 1, w: 'Scheda Dati, gruppo Strumenti dati, Convalida dati.' }
  ]
};

/* ================= TAVOLA 6 ================= */
const REG6 = REG.map(r => [...r, TAR[r[1]]]);
T[6] = {
  sheet: {
    name: 'Tabella Registro',
    rows: [['Progetto','Persona','Fase','Mese','Ore','Tariffa','Costo'], ...REG6],
    extra: { I1: 'Domanda', J1: 'Risposta', I2: 'Totale ore', I3: 'Righe del registro', I4: 'Costo Villa Lago', I5: 'Costo di Giulia a marzo', I6: 'Costo medio orario' },
    tables: [{ name: 'Registro', r0: 1, r1: 17, c0: 0, cols: ['Progetto','Persona','Fase','Mese','Ore','Tariffa','Costo'] }], cols: 10
  },
  ex: [
    { id: 'e6a', d: 1, title: 'La colonna calcolata', q: 'Il registro è una tabella chiamata «Registro». In G2 calcola il costo (ore per tariffa) usando i riferimenti strutturati [@Ore] e [@Tariffa]. In una tabella vera Excel la copierebbe da solo in tutta la colonna.', target: 'G2', copy: 'G3:G17', sol: '=[@Ore]*[@Tariffa]', must: ['[@'], hint: 'Dentro una tabella [@Ore] vuol dire «la cella Ore di questa riga». Scrivi =[@Ore]*[@Tariffa].' },
    { id: 'e6b', d: 1, title: 'Totale con il nome della colonna', q: 'In J2 somma tutte le ore usando il nome della tabella invece degli indirizzi.', target: 'J2', sol: '=SOMMA(Registro[Ore])', must: ['REGISTRO['], hint: 'Una colonna intera di una tabella si scrive Tabella[Colonna]: Registro[Ore].' },
    { id: 'e6c', d: 1, title: 'Quante righe', q: 'In J3 conta le righe del registro con la funzione RIGHE e il nome della tabella.', target: 'J3', sol: '=RIGHE(Registro)', must: ['RIGHE('], hint: '=RIGHE(Registro) conta le righe di dati, senza intestazione.' },
    { id: 'e6d', d: 2, title: 'SOMMA.SE con la tabella', q: 'In J4 calcola il costo totale della Villa Lago con SOMMA.SE e i riferimenti strutturati.', target: 'J4', sol: '=SOMMA.SE(Registro[Progetto];"Villa Lago";Registro[Costo])', must: ['SOMMA.SE(', 'REGISTRO['], hint: 'Stessa SOMMA.SE della Tavola 2, ma con Registro[Progetto] e Registro[Costo] al posto degli intervalli.' },
    { id: 'e6e', d: 2, title: 'Due criteri sulla tabella', q: 'In J5 calcola il costo delle ore di Giulia nel mese di marzo.', target: 'J5', sol: '=SOMMA.PIÙ.SE(Registro[Costo];Registro[Persona];"Giulia";Registro[Mese];"Mar")', must: ['SOMMA.PIÙ.SE(', 'REGISTRO['], hint: 'Prima la colonna da sommare, poi le coppie colonna;criterio.' },
    { id: 'e6f', d: 3, title: 'Sfida: costo medio orario', q: 'In J6 calcola il costo medio di un\'ora dello studio, pesato sulle ore effettive (non la media delle tariffe).', target: 'J6', sol: '=SOMMA(Registro[Costo])/SOMMA(Registro[Ore])', must: ['REGISTRO['], not: ['MEDIA('], hint: 'Costo totale diviso ore totali. La media delle tariffe darebbe un risultato diverso: perché?' },
    { id: 'e6g', type: 'flt', d: 1, title: 'Filtrare e ordinare', q: 'Usa i filtri della tabella qui sotto: mostra solo Casa Corte e ordina le ore dalla più grande. Chi ha la registrazione più lunga?', answer: 'Giulia', hint: 'Clicca sulla freccia di Progetto e lascia solo Casa Corte, poi sulla freccia di Ore e scegli «Dal più grande al più piccolo».' },
    { id: 'e6h', type: 'flt', d: 2, title: 'La riga totali', q: 'Filtra le fasi Esecutivo e Direzione lavori. Quante ore in tutto? Leggile nella riga totali, che somma solo le righe visibili.', answer: 93, hint: 'Nel filtro di Fase lascia spuntate solo Esecutivo e Direzione lavori.' },
    { id: 'e6i', type: 'flt', d: 3, title: 'Sfida: filtri combinati', q: 'Quanto costano le ore di Marco fuori dalla Villa Lago? Combina i filtri su due colonne e leggi il totale del costo.', answer: 1485, hint: 'Filtro Persona = Marco, poi nel filtro Progetto togli la spunta a Villa Lago. Leggi il totale della colonna Costo.' }
  ],
  quiz: [
    { q: 'Qual è la scorciatoia per trasformare un intervallo in tabella?', o: ['Ctrl + T','Ctrl + 1','Alt + =','Ctrl + Shift + L'], a: 0, w: 'Ctrl + T crea la tabella. Ctrl + Shift + L attiva solo i filtri.' },
    { q: 'Aggiungi una riga in fondo a una tabella. Cosa succede alle formule che usano Registro[Ore]?', o: ['Vanno aggiornate a mano','Includono la riga nuova da sole','Danno errore','Si cancellano'], a: 1, w: 'È il vantaggio principale delle tabelle: si allargano da sole e le formule le seguono.' },
    { q: 'Cosa vuol dire [@Ore]?', o: ['Tutta la colonna Ore','La cella Ore della stessa riga','Il totale delle ore','L\'ultima riga'], a: 1, w: 'La @ vuol dire «questa riga».' },
    { q: 'La riga totali di una tabella usa SUBTOTALE. Perché non SOMMA?', o: ['È più veloce','Conta solo le righe visibili dopo un filtro','Ignora il testo','Arrotonda'], a: 1, w: 'SUBTOTALE (con codice 109) ignora le righe nascoste dal filtro, così il totale segue quello che vedi.' },
    { q: 'Il pulsante per i «filtri dati» (slicer) si trova in…', o: ['Progettazione tabella > Inserisci filtro dati','Home > Ordina e filtra','Formule > Inserisci funzione','Visualizza > Blocca riquadri'], a: 0, w: 'Con la tabella selezionata: scheda Progettazione tabella, Inserisci filtro dati.' }
  ]
};

/* ================= TAVOLA 7 ================= */
const PIV = REG.map(r => ({ Progetto: r[0], Persona: r[1], Fase: r[2], Mese: r[3], Ore: r[4], Costo: r[4] * TAR[r[1]] }));
T[7] = {
  ex: [
    { id: 'e7a', type: 'pv', d: 1, title: 'Ore per progetto', q: 'Costruisci la pivot che mostra le ore totali di ogni progetto.', want: { rows: 'Progetto', cols: '', val: 'Ore', agg: 'Somma' }, ask: { q: 'Quale progetto ha più ore?', a: 'Villa Lago' }, hint: 'Progetto in Righe, Ore in Valori con Somma.' },
    { id: 'e7b', type: 'pv', d: 1, title: 'Quante registrazioni a testa', q: 'Mostra quante registrazioni ha fatto ogni persona.', want: { rows: 'Persona', cols: '', val: '*', agg: 'Conteggio' }, ask: { q: 'Quante registrazioni ha Lia?', a: 7 }, hint: 'Persona in Righe; in Valori un campo qualsiasi, con «Conteggio» invece di Somma.' },
    { id: 'e7c', type: 'pv', d: 2, title: 'Progetti per mese', q: 'Crea una tabella incrociata: progetti nelle righe, mesi nelle colonne, ore nei valori.', want: { rows: 'Progetto', cols: 'Mese', val: 'Ore', agg: 'Somma' }, ask: { q: 'Quante ore ha avuto Casa Corte a marzo?', a: 30 }, hint: 'Progetto in Righe, Mese in Colonne, Ore in Valori.' },
    { id: 'e7d', type: 'pv', d: 2, title: 'Costo medio per fase', q: 'Mostra il costo medio di una registrazione in ogni fase.', want: { rows: 'Fase', cols: '', val: 'Costo', agg: 'Media' }, ask: { q: 'Quale fase ha il costo medio più alto?', a: 'Esecutivo' }, hint: 'Fase in Righe, Costo in Valori con «Media».' },
    { id: 'e7e', type: 'pv', d: 3, title: 'Sfida: solo una commessa', q: 'Il capo vuole le ore per persona, ma solo sulla Villa Lago.', want: { rows: 'Persona', cols: '', val: 'Ore', agg: 'Somma', filter: 'Progetto', fval: 'Villa Lago' }, ask: { q: 'Quante ore ha fatto Marco sulla Villa Lago?', a: 27 }, hint: 'Progetto va nell\'area Filtri, con valore Villa Lago.' },
    { id: 'e7f', type: 'pv', d: 3, title: 'Sfida: in percentuale', q: 'Mostra quanto pesa ogni progetto sul totale delle ore, in percentuale.', want: { rows: 'Progetto', cols: '', val: 'Ore', agg: 'Somma', pct: true }, ask: { q: 'Che percentuale pesa la Scuola Parma? (numero intero, senza %)', a: 22 }, hint: 'Come la prima pivot, poi spunta «Mostra valori come % del totale complessivo».' }
  ],
  quiz: [
    { q: 'Hai cambiato dei dati nel registro. La pivot si aggiorna da sola?', o: ['Sì, sempre','No, bisogna fare Aggiorna (Alt + F5)','Solo se è in un altro foglio','Solo con le tabelle'], a: 1, w: 'La pivot lavora su una copia dei dati: tasto destro > Aggiorna, oppure Alt + F5.' },
    { q: 'Perché conviene fare la pivot partendo da una tabella (Ctrl + T)?', o: ['È più colorata','Le righe nuove entrano nella pivot all\'aggiornamento','Non serve aggiornarla','Calcola più in fretta'], a: 1, w: 'Con un intervallo fisso le righe aggiunte resterebbero fuori.' },
    { q: 'Quale area usi per mostrare un solo progetto alla volta?', o: ['Righe','Colonne','Valori','Filtri'], a: 3, w: 'L\'area Filtri filtra tutta la pivot. In alternativa: i filtri dati (slicer).' },
    { q: 'Un campo numerico trascinato in Valori mostra «Conteggio». Perché?', o: ['È un bug','Nella colonna ci sono celle vuote o testo','La pivot non accetta numeri','Manca il formato'], a: 1, w: 'Se la colonna ha celle vuote o testi Excel sceglie Conteggio. Cambialo in Impostazioni campo valore.' },
    { q: 'Che cosa fa «Mostra valori come > % del totale complessivo»?', o: ['Cambia i dati di origine','Mostra ogni valore come quota del totale','Arrotonda i numeri','Ordina la pivot'], a: 1, w: 'I valori restano gli stessi, cambia solo come vengono presentati.' }
  ]
};
T[7].data = PIV;

/* ================= TAVOLA 8 ================= */
T[8] = {
  ex: [
    { id: 'e8a', type: 'ch', d: 1, title: 'Andamento nel tempo', q: 'Il capo chiede: «Come sono andate le ore dello studio mese per mese, da gennaio a giugno?» Scegli il grafico.', data: { labels: ['Gen','Feb','Mar','Apr','Mag','Giu'], series: [{ name: 'Ore', values: [210,236,217,251,268,240] }] }, ok: ['linee'], why: 'Per una sequenza nel tempo la linea mostra subito la tendenza: sali, scendi, picchi.' },
    { id: 'e8b', type: 'ch', d: 1, title: 'Confronto tra progetti', q: '«Quale progetto ci ha assorbito più ore nel trimestre?» Scegli il grafico.', data: { labels: ['Villa Lago','Casa Corte','Scuola Parma','Uffici Nord'], series: [{ name: 'Ore', values: [73,58,48,38] }] }, ok: ['barre','colonne'], why: 'Per confrontare categorie servono barre o colonne, meglio ordinate dalla più grande. Le barre orizzontali leggono bene anche nomi lunghi.' },
    { id: 'e8c', type: 'ch', d: 2, title: 'Budget contro speso', q: '«Per ogni commessa voglio vedere budget e speso uno accanto all\'altro.»', data: { labels: ['Villa Lago','Scuola Parma','Casa Corte','Uffici Nord','Biblioteca Est'], series: [{ name: 'Budget', values: [48,120,35,64,90] }, { name: 'Speso', values: [51.2,96.5,35,22.4,98.1] }] }, unit: 'k€', ok: ['colonne','barre'], why: 'Due serie sulle stesse categorie: istogramma (o barre) raggruppato, con la legenda per distinguere budget e speso.' },
    { id: 'e8d', type: 'ch', d: 2, title: 'Le parti di un tutto', q: '«Come si divide il tempo di Lia tra le fasi?» Sono 5 fasi che fanno il 100%.', data: { labels: ['Esecutivo','Concept','Definitivo','Rilievo','Direzione lavori'], series: [{ name: 'Ore di Lia', values: [38,21,14,8,5] }] }, ok: ['torta','barre'], why: 'Parti di un intero con poche categorie: la torta va bene fino a 5 fette. Le barre ordinate restano più precise per confrontare le fette.' },
    { id: 'e8e', type: 'ch', d: 3, title: 'Sfida: una relazione tra due misure', q: '«C\'è un legame tra superficie del progetto e costo di costruzione?» Hai 10 progetti, ognuno con m² e costo.', data: { points: [[120,210],[180,290],[95,175],[260,430],[310,470],[150,240],[220,395],[75,150],[400,610],[340,560]] }, xl: 'Superficie m²', yl: 'Costo k€', ok: ['dispersione'], why: 'Due misure numeriche per ogni elemento: il grafico a dispersione mostra se crescono insieme.' },
    { id: 'e8f', type: 'chfix', d: 3, title: 'Sfida: rendilo da tavola', q: 'Questo grafico è uscito «di default». Accendi e spegni gli interventi finché non è pulito e leggibile come una tavola di progetto.' }
  ],
  quiz: [
    { q: 'Quale grafico per l\'andamento mensile delle ore in un anno?', o: ['Torta','Linee','Dispersione','Anello'], a: 1, w: 'Tempo sull\'asse orizzontale, linea che mostra la tendenza.' },
    { q: 'Hai 12 voci di costo da confrontare. La torta è una buona idea?', o: ['Sì','No, meglio barre ordinate','Sì, se è 3D','Solo con la legenda'], a: 1, w: 'Con tante fette la torta è illeggibile. Barre ordinate dalla più lunga.' },
    { q: 'Come aggiungi una serie al grafico dopo averlo creato?', o: ['Lo rifai da capo','Tasto destro > Seleziona dati > Aggiungi','Ctrl + T','Doppio clic sul titolo'], a: 1, w: 'Seleziona dati permette di aggiungere, togliere e riordinare le serie e cambiare le etichette.' },
    { q: 'Quale titolo funziona meglio?', o: ['«Grafico 1»','«Ore per progetto»','«La Villa Lago assorbe un terzo delle ore»','«Dati Q1»'], a: 2, w: 'Il titolo migliore dice il messaggio, non solo l\'argomento.' },
    { q: 'Vuoi che il grafico si aggiorni aggiungendo righe ai dati. Cosa fai?', o: ['Lo ricrei ogni volta','Lo costruisci da una tabella (Ctrl + T)','Lo copi come immagine','Usi la torta'], a: 1, w: 'Un grafico basato su una tabella si allarga da solo con le righe nuove.' }
  ]
};

/* ================= TAVOLA 9 ================= */
T[9] = {
  sheet: {
    name: 'Commesse 2027',
    rows: [['Progetto','Persona','Mese','Ore','Tariffa €/h','Costo €','','Persona','Tariffa €/h'], ...REG.map((r, i) => { const row = [r[0], r[1], r[3], r[4]]; return row; })],
    extra: { H2: 'Lia', I2: 35, H3: 'Marco', I3: 55, H4: 'Giulia', I4: 45, H7: 'Commessa', I7: 'Onorario €', J7: 'Costo €', K7: 'Margine €', L7: 'Margine %', M7: 'Esito', H8: 'Villa Lago', I8: 4200, H9: 'Scuola Parma', I9: 2300, H10: 'Casa Corte', I10: 2200, H11: 'Uffici Nord', I11: 2600, H13: 'Commessa più redditizia', H15: 'Commessa scelta', I15: 'Scuola Parma', H16: 'Esito commessa scelta', H17: 'Ore di Lia sulla scelta' },
    pct: ['L'], hdr: ['H7:M7'], cols: 13
  },
  ex: [
    { id: 'e9a', d: 2, title: 'La tariffa di ogni riga', q: 'In E2 trova con CERCA.X la tariffa della persona (tabella H2:I4). Verrà copiata fino a E17.', target: 'E2', copy: 'E3:E17', sol: '=CERCA.X(B2;$H$2:$H$4;$I$2:$I$4)', must: ['CERCA.X('], hint: 'Cerchi B2 nella colonna dei nomi H2:H4 e restituisci I2:I4. Bloccale con $.' },
    { id: 'e9b', d: 2, title: 'Il costo di ogni riga', q: 'In F2 calcola il costo: ore per tariffa. Copiata fino a F17.', target: 'F2', copy: 'F3:F17', sol: '=D2*E2', hint: 'Una moltiplicazione, come nella Tavola 0.' },
    { id: 'e9c', d: 2, title: 'Il costo di ogni commessa', q: 'In J8 somma il costo della commessa scritta in H8. Copiata fino a J11.', target: 'J8', copy: 'J9:J11', sol: '=SOMMA.SE($A$2:$A$17;H8;$F$2:$F$17)', must: ['SOMMA.SE('], hint: 'Come il riepilogo della Tavola 2: intervalli bloccati, criterio H8 libero.', why: 'Copiando, gli intervalli dei dati scivolano. Bloccali.' },
    { id: 'e9d', d: 2, title: 'Il margine in euro', q: 'In K8 calcola il margine: onorario meno costo. Copiata fino a K11.', target: 'K8', copy: 'K9:K11', sol: '=I8-J8', hint: 'Una sottrazione.' },
    { id: 'e9e', d: 2, title: 'Il margine in percentuale', q: 'In L8 calcola il margine sull\'onorario, protetto dagli errori (se manca l\'onorario mostra 0). Copiata fino a L11.', target: 'L8', copy: 'L9:L11', sol: '=SE.ERRORE(K8/I8;0)', must: ['SE.ERRORE('], hint: 'Margine diviso onorario, dentro SE.ERRORE.' },
    { id: 'e9f', d: 3, title: 'Sfida: l\'esito', q: 'In M8: «In perdita» se il margine % è negativo, «Margine basso» se è sotto il 20%, altrimenti «Ok». Copiata fino a M11.', target: 'M8', copy: 'M9:M11', sol: '=PIÙ.SE(L8<0;"In perdita";L8<0,2;"Margine basso";VERO;"Ok")', hint: 'PIÙ.SE o due SE nidificati. Parti dal caso peggiore.' },
    { id: 'e9g', d: 3, title: 'Sfida: la più redditizia', q: 'In I13 trova il nome della commessa con il margine in euro più alto.', target: 'I13', sol: '=CERCA.X(MAX(K8:K11);K8:K11;H8:H11)', must: ['MAX('], hint: 'Come il materiale più caro della Tavola 4.' },
    { id: 'e9h', d: 3, title: 'Sfida: la scheda commessa', q: 'In I15 c\'è la commessa scelta (in Excel diventerà un menu a tendina). In I16 mostra il suo esito.', target: 'I16', sol: '=CERCA.X(I15;H8:H11;M8:M11)', must: ['I15'], hint: 'Cerca I15 tra le commesse e restituisci la colonna Esito.' },
    { id: 'e9i', d: 3, title: 'Sfida: le ore di Lia sulla commessa scelta', q: 'In I17 somma le ore di Lia sulla commessa scritta in I15.', target: 'I17', sol: '=SOMMA.PIÙ.SE(D2:D17;B2:B17;"Lia";A2:A17;I15)', must: ['SOMMA.PIÙ.SE(', 'I15'], hint: 'Due criteri: persona = "Lia" e progetto = I15.' },
    { id: 'e9z', type: 'todo', d: 3, title: 'La dashboard in Excel', q: 'Ora costruisci la dashboard in Excel, nel file della Tavola 9 (lo scarichi in cima agli esercizi). Spunta i passi man mano.', steps: ['Trasforma il registro (A1:F17) in tabella con Ctrl + T e chiamala «Commesse»','Crea una pivot su un nuovo foglio: Progetto in righe, Mese in colonne, Costo in valori','Dalla pivot crea un grafico pivot a colonne raggruppate, con un titolo che dica il messaggio','Aggiungi un filtro dati (slicer) su Persona e collegalo alla pivot','In I15 metti una convalida a Elenco che pesca da H8:H11','Formattazione condizionale su M8:M11: rosso «In perdita», giallo «Margine basso», verde «Ok»','Formatta: euro senza decimali in I:K, percentuale con un decimale in L','Metti pivot, grafico, slicer e scheda commessa in un unico foglio «Dashboard», ordinati come una tavola'] }
  ],
  quiz: [
    { q: 'In E2 c\'è =CERCA.X(B2;$H$2:$H$4;$I$2:$I$4). Cosa succede se aggiungi una quarta persona in H5:I5?', o: ['Viene trovata','Non viene trovata, l\'intervallo finisce in riga 4','Errore #RIF!','Excel la aggiunge da solo'], a: 1, w: 'L\'intervallo è fisso. Con una tabella (Tariffe[Persona]) si allargherebbe da solo: un buon motivo per usarle.' },
    { q: 'Quale combinazione mostra un messaggio se il codice non esiste?', o: ['SE.ERRORE(CERCA.VERT(…);"Non trovato")','SE(CERCA.VERT(…);"Non trovato")','CONTA.SE(…;"Non trovato")','SOMMA.SE(…;"Non trovato")'], a: 0, w: 'SE.ERRORE intercetta il #N/D. Con CERCA.X puoi usare direttamente il quarto argomento.' },
    { q: 'Margine 250 € su onorario 2.300 €. Che esito con le regole della commessa?', o: ['In perdita','Margine basso','Ok','#N/D'], a: 1, w: '250 / 2.300 ≈ 10,9%: positivo ma sotto il 20%.' },
    { q: 'Una dashboard dovrebbe…', o: ['Mostrare tutti i dati possibili','Rispondere a poche domande chiave a colpo d\'occhio','Usare tanti colori diversi','Avere grafici 3D'], a: 1, w: 'Poche domande, risposte chiare, colori usati solo per evidenziare.' },
    { q: 'Ultima: qual è la scorciatoia della Somma automatica?', o: ['Ctrl + S','Alt + =','F4','Ctrl + T'], a: 1, w: 'Alt + =. Ctrl + S salva, F4 blocca, Ctrl + T crea la tabella. Corso completato!' }
  ]
};


/* ================= TAVOLA 10 ================= */
const REG10 = REG.concat([['Biblioteca Est','Giulia','Concept','Gen',14],['Uffici Nord','Lia','Rilievo','Gen',4],['Casa Corte','Marco','Definitivo','Gen',8],['Biblioteca Est','Marco','Rilievo','Feb',9],['Villa Lago','Giulia','Direzione lavori','Mar',6],['Scuola Parma','Giulia','Esecutivo','Mar',17],['Uffici Nord','Marco','Esecutivo','Mar',13],['Biblioteca Est','Lia','Definitivo','Mar',21]]);
T[10] = {
  sheet: {
    name: 'Riepilogo',
    rows: [['Riepilogo del trimestre'],['Onorario Villa Lago'],['Ore totali registrate'],[],['Commessa','Ore','Ore a marzo','Budget ore','Controllo ore','Costo €','Esito'],['Villa Lago'],['Scuola Parma'],['Casa Corte'],['Uffici Nord'],['Biblioteca Est'],[],['Ore di Giulia per il Comune di Parma'],['Registrazioni di Marco sopra le 10 ore']],
    hdr: ['A2:A3', 'A5:G5', 'A12:A13'], cols: 7,
    others: [
      { name: 'Registro', rows: [['Progetto','Persona','Fase','Mese','Ore']].concat(REG10), cols: 5 },
      { name: 'Tariffe', rows: [['Persona','Tariffa €/h','Ruolo'],['Lia',35,'Architetto junior'],['Marco',55,'Architetto senior'],['Giulia',45,'Architetto']], cols: 3 },
      { name: 'Commesse', rows: [['Commessa','Cliente','Onorario €','Budget ore'],['Villa Lago','Famiglia Rossi',4200,80],['Scuola Parma','Comune di Parma',2300,90],['Casa Corte','Corte srl',3200,60],['Uffici Nord','Nord Immobiliare',2600,60],['Biblioteca Est','Comune di Parma',3000,40]], cols: 4 }
    ]
  },
  ex: [
    { id: 'e10a', d: 1, title: 'Il primo collegamento', q: 'In B2 del foglio Riepilogo porta l\'onorario della Villa Lago, che sta nel foglio Commesse. Scrivi =, poi clicca la linguetta «Commesse» sotto la griglia e clicca la cella giusta.', target: 'B2', sol: '=Commesse!C2', must: ['COMMESSE!'], hint: 'Un riferimento a un altro foglio si scrive NomeFoglio!Cella. L\'onorario della Villa Lago è in Commesse, colonna C, riga 2: =Commesse!C2.' },
    { id: 'e10b', d: 1, title: 'Una colonna intera', q: 'In B3 calcola il totale delle ore del foglio Registro sommando l\'intera colonna E. Dopo SOMMA( vai sul foglio Registro e clicca l\'intestazione della colonna E.', target: 'B3', sol: '=SOMMA(Registro!E:E)', must: ['REGISTRO!E:E'], hint: 'Una colonna intera si scrive E:E. Su un altro foglio: Registro!E:E. SOMMA ignora l\'intestazione «Ore» perché è un testo.' },
    { id: 'e10c', d: 1, title: 'Collegamenti che scendono', q: 'In D6 porta il budget ore della Villa Lago dal foglio Commesse. La formula verrà copiata fino a D10: le commesse sono nello stesso ordine nei due fogli, quindi il riferimento deve scendere riga per riga.', target: 'D6', copy: 'D7:D10', sol: '=Commesse!D2', must: ['COMMESSE!'], hint: 'Il budget della Villa Lago è in Commesse!D2. Lascialo relativo, senza $: copiando, diventa D3, D4… come serve.', why: 'Copiando, la tua formula non scende sulle commesse giuste. Il riferimento all\'altro foglio deve restare relativo.' },
    { id: 'e10d', d: 2, title: 'Ore per commessa', q: 'In B6 calcola le ore della commessa scritta in A6, prendendole dal foglio Registro. Usa colonne intere del Registro. La formula verrà copiata fino a B10.', target: 'B6', copy: 'B7:B10', sol: '=SOMMA.SE(Registro!A:A;A6;Registro!E:E)', must: ['SOMMA.SE(', 'REGISTRO!'], hint: 'SOMMA.SE(dove cercare; cosa cercare; cosa sommare). Dove cercare: Registro!A:A. Cosa cercare: A6, qui nel Riepilogo. Cosa sommare: Registro!E:E.', why: 'Copiando, la tua formula non prende più la commessa della sua riga. Il criterio deve essere A6, relativo.' },
    { id: 'e10e', d: 2, title: 'Solo marzo', q: 'In C6 calcola le ore di marzo della commessa in A6. Due condizioni, dati sul foglio Registro. Copiata fino a C10.', target: 'C6', copy: 'C7:C10', sol: '=SOMMA.PIÙ.SE(Registro!E:E;Registro!A:A;A6;Registro!D:D;"Mar")', must: ['SOMMA.PIÙ.SE(', 'REGISTRO!'], hint: 'In SOMMA.PIÙ.SE l\'intervallo da sommare va per primo: Registro!E:E. Poi le coppie: Registro!A:A;A6 e Registro!D:D;"Mar".' },
    { id: 'e10f', d: 2, title: 'Il controllo delle ore', q: 'In E6 scrivi «Sforato» se le ore superano il budget, «Al limite» se superano il 90% del budget, altrimenti «Nei limiti». Copiata fino a E10.', target: 'E6', copy: 'E7:E10', sol: '=SE(B6>D6;"Sforato";SE(B6>D6*0,9;"Al limite";"Nei limiti"))', hint: 'Due SE uno dentro l\'altro, dal caso più grave: =SE(B6>D6;"Sforato";SE(B6>D6*0,9;"Al limite";"Nei limiti")). Va bene anche PIÙ.SE.' },
    { id: 'e10g', d: 2, title: 'Le registrazioni lunghe', q: 'In B13 conta quante registrazioni di Marco, nel foglio Registro, superano le 10 ore.', target: 'B13', sol: '=CONTA.PIÙ.SE(Registro!B:B;"Marco";Registro!E:E;">10")', must: ['REGISTRO!'], hint: 'CONTA.PIÙ.SE con due coppie: la persona in Registro!B:B e le ore in Registro!E:E con il criterio ">10".' },
    { id: 'e10h', d: 3, title: 'Sfida: il costo vero', q: 'In F6 calcola il costo della commessa: le ore di ogni persona per la sua tariffa. Le ore sono nel Registro, le tariffe nel foglio Tariffe. Una formula sola, copiata fino a F10: niente numeri scritti a mano.', target: 'F6', copy: 'F7:F10', sol: '=SOMMA.PIÙ.SE(Registro!E:E;Registro!A:A;A6;Registro!B:B;Tariffe!$A$2)*Tariffe!$B$2+SOMMA.PIÙ.SE(Registro!E:E;Registro!A:A;A6;Registro!B:B;Tariffe!$A$3)*Tariffe!$B$3+SOMMA.PIÙ.SE(Registro!E:E;Registro!A:A;A6;Registro!B:B;Tariffe!$A$4)*Tariffe!$B$4', must: ['SOMMA.PIÙ.SE(', 'TARIFFE!'], hint: 'Le persone sono tre. Per ognuna: SOMMA.PIÙ.SE delle ore con commessa = A6 e persona = Tariffe!$A$2, per la tariffa Tariffe!$B$2. Poi sommi i tre pezzi. Blocca con $ le celle del foglio Tariffe.', why: 'Copiando, le celle del foglio Tariffe scivolano sulle righe sotto. Bloccale con il $.' },
    { id: 'e10i', d: 3, title: 'Sfida: l\'esito della commessa', q: 'In G6 scrivi «In perdita» se il costo supera l\'onorario (foglio Commesse), «Margine basso» se il margine è sotto il 15% dell\'onorario, altrimenti «Ok». Copiata fino a G10.', target: 'G6', copy: 'G7:G10', sol: '=SE(F6>Commesse!C2;"In perdita";SE((Commesse!C2-F6)/Commesse!C2<0,15;"Margine basso";"Ok"))', must: ['COMMESSE!'], hint: 'Margine = onorario − costo, cioè Commesse!C2-F6. In percentuale va diviso per l\'onorario. Prima il caso peggiore: =SE(F6>Commesse!C2;"In perdita";SE(…<0,15;"Margine basso";"Ok")).' },
    { id: 'e10j', d: 3, title: 'Sfida: le ore per un cliente', q: 'In B12: quante ore ha fatto Giulia sulle commesse del cliente «Comune di Parma»? Quali commesse siano lo scopri nel foglio Commesse; le ore stanno nel Registro.', target: 'B12', sol: '=SOMMA.PIÙ.SE(Registro!E:E;Registro!B:B;"Giulia";Registro!A:A;Commesse!A3)+SOMMA.PIÙ.SE(Registro!E:E;Registro!B:B;"Giulia";Registro!A:A;Commesse!A6)', must: ['SOMMA.PIÙ.SE('], hint: 'Nel foglio Commesse il Comune di Parma ha due commesse: Scuola Parma e Biblioteca Est. Fai due SOMMA.PIÙ.SE (persona e commessa) e sommale.' }
  ],
  quiz: [
    { q: 'Come si scrive il riferimento alla cella C2 del foglio «Commesse»?', o: ['=Commesse.C2','=Commesse!C2','=C2!Commesse','=[Commesse]C2'], a: 1, w: 'Prima il nome del foglio, poi il punto esclamativo, poi la cella.' },
    { q: 'Il foglio si chiama «Ore marzo», con uno spazio. Come lo scrivi in una formula?', o: ['=Ore marzo!B2','="Ore marzo"!B2','=\'Ore marzo\'!B2','=(Ore marzo)!B2'], a: 2, w: 'Se il nome del foglio ha spazi va tra apici singoli. Se lo clicchi, Excel li mette da solo.' },
    { q: 'Cosa vuol dire Registro!E:E?', o: ['La cella E1 del Registro','Tutta la colonna E del foglio Registro','Le colonne da A a E','Un errore di battitura'], a: 1, w: 'E:E è la colonna intera: se aggiungi righe al registro la formula le comprende senza doverla cambiare.' },
    { q: 'Copi in basso =Commesse!D2. Cosa diventa nella riga sotto?', o: ['=Commesse!D2','=Commesse!D3','=Commesse!E2','=Commesse2!D2'], a: 1, w: 'Un riferimento a un altro foglio si comporta come gli altri: senza $ scende di riga. Con $D$2 resterebbe fermo.' },
    { q: 'Rinomini il foglio «Commesse» in «Contratti». Le formule che lo usavano?', o: ['Danno #RIF!','Si aggiornano da sole con il nuovo nome','Smettono di calcolare','Vanno riscritte a mano'], a: 1, w: 'Excel aggiorna i riferimenti quando rinomini un foglio. Se invece lo elimini, le formule danno #RIF!.' }
  ]
};

G.COURSE = { T, REG, TAR, PIV };
})(typeof window !== 'undefined' ? window : globalThis);
