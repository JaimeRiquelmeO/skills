# Skills

Skills reutilizables para Claude Code. Cada carpeta es una skill con su `SKILL.md`.

| Skill | Para qué sirve |
| --- | --- |
| [presentaciones-anti-genericas](presentaciones-anti-genericas/SKILL.md) | Crear o rediseñar presentaciones PPTX editables (con notas y PDF) que no se vean genéricas ni «hechas por IA», con verificación sobre el render. |

## Instalación

Enlazar la carpeta de la skill dentro de `~/.claude/skills/`. En Windows, sin copiar archivos:

```
mklink /J "%USERPROFILE%\.claude\skills\presentaciones-anti-genericas" "D:\GitHub\Skills\presentaciones-anti-genericas"
```

En Linux o macOS: `ln -s "$PWD/presentaciones-anti-genericas" ~/.claude/skills/`.
