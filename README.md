# Olimpo UI Demo

Demo standalone para Olimpo: carga de plantillas Excel, simulacion de poblado, revision de excepciones y descarga del XLSX final.

## Que incluye

- UI React + Vite para el flujo `Antes -> Poblado -> Revision -> Exportacion`
- Simulador local de poblado y revision, sin backend productivo
- Generador de fixtures XLSX falsos de Olimpo para demos y handoff

## Requisitos

- Node.js 18+
- pnpm

## Correr localmente

```bash
pnpm install
pnpm dev
```

Luego abre:

```bash
http://localhost:5178/
```

## Validaciones

```bash
pnpm type-check
pnpm build
```

## Fixtures XLSX

Para generar archivos demo:

```bash
pnpm generate:fixtures
```

Eso crea:

```bash
fixtures/olimpo-dmx-demo/
```

con 5 historicos y 1 plantilla vacia.

## Alcance del repo

Este repo esta pensado para handoff y demo visual:

- si: frontend, layout, copy, polish, experiencia demo
- si: simulacion local del workflow
- no: backend real, persistencia, auth, integraciones productivas
