# Jarvis

A free voice-and-text assistant that runs in Chrome on Android.

Live: https://frameneststudio7-ux.github.io/jarvis/

- Voice in through the browser's speech recognition, voice out through speech synthesis.
- Text chat too, so it works without microphone permission.
- Pick your model: Groq, OpenRouter (free models) or Google Gemini. "Refresh model list" asks the provider which models your key can use.
- Your API key is saved in this browser only (localStorage) and sent only to the provider you pick.
- Live weather from Open-Meteo (free, no key), using your location or a city you save.
- Saved facts ("memories"), chat history, new chat, install to home screen.

## Use it

1. Open the page.
2. Settings -> pick a provider -> paste a free API key -> Save key.
3. Tap the mic on Home, or type in Chat.

No build step. The whole app is `index.html`.
