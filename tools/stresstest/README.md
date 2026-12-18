# ASPPY stresstest

Een kleine webapp om te zien vanaf welk punt ASPPY het moeilijk krijgt.

```
python tools/stresstest/stresstest.py
```

of dubbelklik `start_stresstest.bat`. De browser opent http://127.0.0.1:8190.

1. **Testserver**: start een aparte ASPPY-instantie (standaard op poort 8197) met de pagina's uit `www/`. Een poort die al in gebruik is, wordt geweigerd, dus live services worden nooit belast. Je kunt de listen-wachtrij (`request_queue_size`) kiezen: ASPPY gebruikt 128, 5 was de oude standaard.
2. **Test**: kies een pagina, de stappen (aantal gelijktijdige verbindingen) en hoe lang elke stap duurt.
3. **Resultaat**: live doorvoer, fouten en CPU, en per stap req/s, p50/p95/p99, fouten, CPU, geheugen en handles. De app duidt het knikpunt aan en legt uit wat er misloopt (GIL-plafond, volle wachtrij, timeouts, HTTP 500 met de foutmelding, een machine die zelf druk is).

Testpagina's in `www/`:

| Pagina | Wat ze meet | Parameter |
|---|---|---|
| `light.asp` | ruwe overhead per request | |
| `cpu.asp` | rekenwerk in VBScript (GIL) | `n` lusdoorgangen, 20000 is ongeveer 200 ms |
| `io.asp` | wachten op een trage backend via ServerXMLHTTP | `ms` wachttijd |
| `lock.asp` | Session en Application.Lock | |
| `session.asp` | geheugen per sessie (zet cookies uit) | `kb` |

Alleen de standaardbibliotheek. De CPU- en geheugenmetingen werken alleen op Windows.
