# Ícones

Fontes em SVG do capacete (logo). Os PNG de `app/icons/` saíram destes arquivos com o `rsvg-convert`:

```
rsvg-convert -w 192 -h 192 icone.svg           -o ../../app/icons/icon-192.png
rsvg-convert -w 512 -h 512 icone.svg           -o ../../app/icons/icon-512.png
rsvg-convert -w 192 -h 192 icone-maskable.svg  -o ../../app/icons/icon-maskable-192.png
rsvg-convert -w 512 -h 512 icone-maskable.svg  -o ../../app/icons/icon-maskable-512.png
rsvg-convert -w 180 -h 180 icone-apple.svg     -o ../../app/icons/apple-touch-icon.png
rsvg-convert -w 32  -h 32  icone.svg           -o ../../app/icons/favicon-32.png
cp icone.svg ../../app/icons/favicon.svg
```

- `icone.svg`: cantos arredondados, para "any" e favicon.
- `icone-maskable.svg`: fundo cheio e capacete dentro da área segura (Android recorta em círculo ou gota).
- `icone-apple.svg`: fundo cheio (o iPhone arredonda sozinho).

Trocou um ícone? Rode `npm run sw` para o app perceber a versão nova.
