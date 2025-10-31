# Email UI/UX Style Guide

Base visual e diretrizes para formatação de e-mails gerados pelas automações. Este guia consolida tipografia, cores, espaçamentos, componentes e padrões de compatibilidade com clientes de e-mail. Replique estes padrões para manter identidade visual consistente entre as aplicações.

## Objetivos
- Clareza e legibilidade em ambientes de e-mail.
- Aparência consistente (marca/identidade) entre automações.
- Compatibilidade ampla (Outlook, Gmail, Apple Mail, dispositivos móveis).

## Tipografia
- Fontes: `Segoe UI`, `Helvetica Neue`, `Arial`, `sans-serif` (nesta ordem de fallback).
- Peso e tamanhos recomendados:
  - Eyebrow/Overline: 12px, bold (700), letter-spacing 0.14em, uppercase.
  - Títulos (H1 do resumo): 30px, bold (700), letter-spacing 0.01em, cor principal.
  - Contagem/Resumo: 18px, medium (500); destaque numérico 32px, bold (700).
  - Texto de apoio (excerpt): 15px, cor secundária, largura máxima 540px.
  - Chips/Badges: 13px, bold/semibold (600–700) conforme contexto.
  - Conteúdo em cards: 14px (corpo), 15px (títulos de assunto), line-height 1.7–1.75.

## Cores (Design Tokens)
- Primárias (Brand):
  - `#0b3d91` (Azul primário – títulos, contagens, CTA)
  - `#0b1f52` (Azul Navy – títulos secundários e números)
- Texto:
  - `#1f273b` (Texto principal)
  - `#334155` (Texto secundário/descrições)
  - `#2f3b52` (Texto de conteúdo em cards)
- Bordas e superfícies:
  - `#ffffff` (Fundo padrão)
  - `#fff7ec` (Fundo alternado “odd” em cards)
  - `#dbe3f0` (Bordas de cartões/containers)
  - `rgba(15, 31, 82, 0.1)` (Borda/realce sutil em blocos de assunto)
- Acentos (paleta para borda lateral dos cards e índice):
  - `#0B6A9B`, `#8957E5`, `#C75000`, `#0B8B6A`
- Chips/Badges:
  - Padrão: bg `rgba(15, 31, 82, 0.1)`, texto `#0b1f52`
  - Variante “odd”: bg `rgba(197, 116, 0, 0.12)`, texto `#7a3a00`
- Pills (tags de resumo):
  - `#eef2ff` (fundo), texto `#0b3d91`

## Espaçamentos e Medidas
- Container/Resumo (summary-card): padding 36px; border-top 6px; border-radius 24px.
- Cards:
  - Container: border-left 8px (accent), border-radius 22px, box-shadow suave.
  - Header/top: padding 28px 32px 18px; gap 20px.
  - Body: padding 18px 32px 32px; gap 18px.
- Itens internos:
  - Índice (#01): padding 6px 14px; letter-spacing 0.08em; border-radius 999px.
  - Identificação (ato/número): gap 10px; `ato` uppercase com espaçamento 0.12em.
  - Chips: padding 6px 14px; border-radius 999px; gap 6px.
  - Assunto bloco: padding 20px 22px; border-radius 16px; título com margem inferior 10px.
  - Pills (resumo): padding 7px 16px; gap 12px entre pills.
  - CTA: padding 10px 22px; border-radius 999px.

## Sombras e Bordas
- Cards: `box-shadow: 0 22px 40px rgba(15, 23, 42, 0.12)`; `border: 1px solid #dbe3f0`.
- Summary-card: `box-shadow: 0 18px 32px rgba(15, 35, 95, 0.12)`; `border-top: 6px solid #0b3d91`.
- Blocos de assunto: `border: 1px solid rgba(15, 31, 82, 0.1)`.

## Layout
- Largura máxima: 880px para o corpo do e-mail (tabela externa), 100% fluido até esse limite.
- Cards empilhados verticalmente com espaçamento de 24–26px entre eles.
- Alternância visual: aplicar variação “odd” (fundo levemente quente, chips em tom âmbar) para cartões ímpares.
- Borda lateral esquerda do card usa a paleta de acentos de forma cíclica.

## Componentes

### Summary Header
- Eyebrow (12px uppercase), título 30px bold, contagem 18px (número 32px), excerpt 15px.
- Pills opcionais (p. ex. “Atualizado em …”, “Fonte oficial …”).
- CTA opcional (“Acessar portal oficial”), com cor principal e sombra leve.

### Pills (Resumo)
- Visual: fundo `#eef2ff`, texto `#0b3d91`, radius 999px, 13px bold (600), padding 7×16.

### CTA Button
- Visual: bg `#0b3d91`, texto `#ffffff`, bold (700), padding 10×22, radius 999px, sombra `0 16px 30px rgba(11, 61, 145, 0.22)`.

### Card de Solução
- Container: fundo `#ffffff` (ou `#fff7ec` em “odd”), borda 1px `#dbe3f0`, radius 22px, borda esquerda 8px com cor de acento; sombra suave.
- Header: chip de índice, identificação (Ato, Nº), “meta-chips” (Órgão, Data).
- Corpo: uma ou mais seções de assunto.

#### Índice
- Chip com fundo da cor de acento, texto branco, 13px bold (700), letter-spacing 0.08em.

#### Identificação
- `Ato`: 15px uppercase, letter-spacing 0.12em, cor `#5a6d90`, bold (700).
- `Número`: 22px bold, cor `#0b1f52`.

#### Meta Chips (Órgão/Data)
- Padrão: bg `rgba(15, 31, 82, 0.1)`, cor `#0b1f52`.
- Variante odd: bg `rgba(197, 116, 0, 0.12)`, cor `#7a3a00`.

#### Bloco de Assunto
- Título: 15px bold, cor `#0b1f52`, ícone 📋 (17px) antes do texto.
- Corpo: 14px, cor `#2f3b52`, `line-height: 1.75`.
- Fundo: branco translúcido (`rgba(255,255,255,0.9~0.92)`) com borda sutil.

## Acessibilidade
- Contraste: garantir WCAG AA entre texto e fundos (ex.: `#0b1f52` sobre `#fff`/`#fff7ec`).
- Tamanho mínimo de fonte: 13–14px para textos de leitura; 12px apenas para eyebrow/chips.
- Uso de uppercase: somente em eyebrow e “Ato”; evitar no corpo do texto.
- Ícones com texto: não depender apenas do ícone para transmitir informação.

## Compatibilidade com E-mail
- Estilos inline: priorizar inline CSS para elementos dentro do corpo (muitos clientes removem `<style>`).
- Layout com `<table>`: para cartões e estruturas principais, usar tabelas e células (`td`) para renderização consistente.
- Largura fluida: tabelas com `width="100%"` e `max-width` no container externo.
- Evitar dependências de CSS avançado: nada de media queries complexas; preferir layout estático responsivo.
- Imagens/ícones: preferir emoji nativo (📋) ou imagens embutidas com alt-text.

## Tokens (Resumo Operacional)
- Fonte base: `Segoe UI`, fallback `Helvetica Neue`, `Arial`, `sans-serif`.
- Cores-chave: `#0b3d91`, `#0b1f52`, `#1f273b`, `#334155`, `#2f3b52`, `#dbe3f0`, `#fff7ec`, `#eef2ff`.
- Acentos de card: `#0B6A9B`, `#8957E5`, `#C75000`, `#0B8B6A` (cíclico).
- Radii: 24px (summary), 22px (cards), 16px (assuntos), 999px (chips/pills/CTA).
- Sombras: `0 18px 32px rgba(15, 35, 95, 0.12)` (summary), `0 22px 40px rgba(15, 23, 42, 0.12)` (cards).
- Tamanhos principais: 30/22/18/15/14/13/12px conforme seção Tipografia.
- Espaçamentos principais: 36px (summary), 28/32/18px (card-top), 18/32/32px (card-body), 20/22px (assunto), 6/14px (chips/índice), 7/16px (pills), 10/22px (CTA).

## Padrões de Conteúdo
- Títulos curtos e informativos; evitar linhas longas no assunto do e-mail.
- Datas e órgãos em chips para leitura rápida.
- Alternância visual entre cards para criar ritmo e facilitar varredura.

## Boas Práticas de Implementação
- Encapsular a lógica que gera a contagem exibida no resumo com a mesma regra usada para montar os cards (pós-filtro IRPJ).
- Centralizar tokens (cores/medidas) na implementação para fácil manutenção.
- Salvar uma cópia do HTML enviado em arquivo (ex.: `ultimo_email_enviado.html`) para inspeção manual.

## Referência de Implementação
- Layout e estilos baseados em:
  - `src/automacao_web_email.py` (renderização web e e-mail com estilos inline)
  - Padrões de paleta, espaçamentos e tipografia replicados nos templates de resumo e cards

---

Este guia serve como base de identidade visual para todas as automações que disparam e-mails. Para novas automações, siga estes tokens e componentes para garantir consistência visual e compatibilidade entre clientes de e-mail.

