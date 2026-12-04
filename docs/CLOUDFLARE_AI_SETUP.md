# Konfiguracja Smart Import (AI) na Cloudflare Pages

Aplikacja FinPulse używa **Cloudflare Pages Functions** (`functions/api/ai.ts` oraz `functions/api/ai-quota.ts`), dzięki czemu:
- Twój klucz `GEMINI_API_KEY` nigdy nie trafia do przeglądarki użytkownika,
- miesięczne limity (**5 importów** i **50 poleceń edycji / mies.**) są twardo egzekwowane w **Cloudflare KV**,
- przed nieuprawnionym dostępem chroni **Cloudflare Access** (darmowe logowanie kodem e-mail do 50 użytkowników).

---

## Krok 1 — Utwórz magazyn limitów (Cloudflare KV)
1. W panelu Cloudflare wejdź w **Storage & Databases → Workers KV → Create instance**.
2. Nazwa np.: `finpulse-ai-quota` → **Add**.
3. Wejdź w swój projekt **Workers & Pages → finpulse → Settings → Bindings → Add → KV namespace**:
   - **Variable name:** `AI_QUOTA` *(dokładnie taka nazwa, wielkimi literami)*
   - **KV namespace:** wybierz `finpulse-ai-quota`
   - Zapisz dla **Production** (i opcjonalnie Preview).

---

## Krok 2 — Dodaj klucz Gemini API i nazwę modelu
1. Wygeneruj klucz w [Google AI Studio](https://aistudio.google.com/apikey) (podpięty pod projekt z odebranymi kredytami Google AI Pro, aby zachować brak trenowania na danych).
2. W projekcie Cloudflare **finpulse → Settings → Variables and Secrets → Add**:
   - **Secret** `GEMINI_API_KEY` = Twój klucz `AIza...` *(wybierz typ **Secret**)*
   - **Variable** `GEMINI_MODEL` = `gemini-2.5-pro` *(możesz w każdej chwili zmienić bez zmiany kodu)*
3. Po dodaniu zmienne i binding KV wymagają ponownego wdrożenia (**Deployments → Retry deployment** lub `git push`).

---

## Krok 3 — Włącz Cloudflare Access (ochrona przed osobami z zewnątrz)
1. W głównym menu Cloudflare wejdź w **Zero Trust → Access → Applications → Add an application → Self-hosted**.
2. Podaj nazwę np. `FinPulse` i domenę `finpulse-5me.pages.dev` *(możesz objąć całą aplikację albo samą ścieżkę `finpulse-5me.pages.dev/api/*`)*.
3. Dodaj regułę (**Policy**):
   - **Action:** `Allow`
   - **Include → Emails:** wpisz adresy e-mail swoje oraz osoby z działu finansów (np. `cfo@firma.pl`).
4. Jako metodę logowania wybierz **One-time PIN** (jednorazowy kod na e-mail — zero konfiguracji zewnętrznego dostawcy).

---

## Jak działają limity i tryb bez AI?
- Jeśli `AI_QUOTA` nie jest podpięty, serwer **blokuje wywołania z kluczem właściciela (`503`)**, żeby nikt przypadkiem nie uruchomił API bez licznika.
- Gdy wyczerpie się miesięczny limit `5 importów` lub `50 edycji`, użytkownik nadal ma **3 darmowe opcje**:
  1. Dodać dział / koszt w zakładce **Edytuj model / AI** zwykłym formularzem (0 AI),
  2. Użyć w **Smart Import** przycisku **„Dopasuj lokalnie (0 AI)”** lub zapisanego mapowania,
  3. Wpisać własny klucz Google AI Studio (**BYOK**) w polu opcjonalnym.
