Akteherkenning v29.273 - LM_FULL_DEED_EXACT_FALLBACK

Gebaseerd op v29.269.
- Eerst altijd de volledige akte met compacte prompt.
- Alleen bij LM Studio context-overflow: fallback naar de ingestelde chunkgrootte (bijv. 1000 tekens).
- Een fallback-request bevat uitsluitend de compacte instructie plus die ene chunk; nooit de volledige akte of eerdere chunks.
- Geen automatische verkleining onder de ingestelde chunkgrootte.
- Type, samenvatting, datum, personen en locaties worden per chunk verzameld; geen extra slotrequest met 6000 tekens.
- Single database-writer, retries/backoff en timingmetingen uit v29.268/v29.269 blijven behouden.

LM Studio-opmerking: Context Length 8192 in combinatie met Max Concurrent 12 kan de effectieve context per gelijktijdige sequence sterk beperken. Bij contextfouten ondanks 1000 tekens: verhoog Context Length of verlaag Max Concurrent in LM Studio.


v29.273: diagnostische uitsplitsing LM-requests: hoofdanalyse, JSON-reparatie en extra/herhaal. Geen wijziging aan analyse-inhoud of database-writer.


v29.273
- Automatische vrije lokale webpoort vanaf 8766.
- Meerdere Akteherkenning-sessies kunnen gelijktijdig draaien voor afzonderlijke projectdatabases.
- LM Studio-analyse uit v29.272 is inhoudelijk ongewijzigd.
