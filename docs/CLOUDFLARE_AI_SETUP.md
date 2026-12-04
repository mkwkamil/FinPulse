# Konfiguracja Asystenta AI (Edytor modelu) na Cloudflare Pages

Aplikacja FinPulse używa **Cloudflare Pages Functions** (`functions/api/ai.ts` oraz `functions/api/ai-quota.ts`), dzięki czemu:
- Twój klucz `GEMINI_API_KEY` nigdy nie trafia do przeglądarki użytkownika,
- miesięczny limit (**50 poleceń edycji / mies.**) jest twardo egzekwowany w **Cloudflare KV**,
- przed nieuprawnionym dostępem chroni **Cloudflare Access** (darmowe logowanie kodem e-mail do 50 użytkowników).

---

## Krok 1 — Utwórz magazyn limitów (Cloudflare KV)
1. W panelu Cloudflare wejdź w **Storage & databases → Workers KV → Create**.
2. Nazwa np.: `finpulse-ai-quota`.
3. Wejdź w **Workers & Pages → finpulse → Settings → Bindings → Add → KV namespace**:
   - **Variable name:** `AI_QUOTA` *(dokładnie taka nazwa, z podkreślnikiem)*
   - **KV namespace:** `finpulse-ai-quota` → **Save**.

---

## Krok 2 — Dodaj klucz Gemini API i nazwę modelu
1. Wygeneruj klucz w [Google AI Studio](https://aistudio.google.com/apikey) (na darmowym projekcie bez podpiętego Prepay działa za 0 zł).
2. W **finpulse → Settings → Variables and secrets → Add**:
   - **Secret** `GEMINI_API_KEY` = Twój klucz z AI Studio
   - **Text** `GEMINI_MODEL` = `gemini-3.5-flash-lite`
3. Wejdź w **Deployments → ... → Retry deployment** (lub zrób `git push`).

---

## Krok 3 — Włącz Cloudflare Access (opcjonalnie)
1. W menu Cloudflare wejdź w **Zero Trust → Access → Applications → Add an application → Self-hosted**.
2. Podaj domenę `finpulse-5me.pages.dev` i w regule **Allow** wpisz dozwolone adresy e-mail (logowanie jednorazowym kodem PIN na e-mail).
