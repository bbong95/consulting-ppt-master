# Motion score / semantic animation
DesignBookmark Motion is a web-component reference, not a PowerPoint animation engine. Original local SVG/CSS tracks use purposeful sequential entry, reveal, line wipe, column reveal and ring fade. No external libraries required for the bundled demo. Treat richer techniques as conditional, not claims of implementation.

| Scene | Meaning | HTML track | Office equivalent |
|---|---|---|---|
| Opening statement | establish focal point | staggered typographic rise and orbit reveal | optional Fade; native entrance only if host supports |
| Quantitative comparison | reveal evidence in context | progressive mark reveal, preserve final scale | final static chart, optional verified Wipe |
| Timeline / trend | time progression | left-to-right line wipe, data labels | static chart, optionally staged native reveal |
| Composition | whole and parts | segmented ring reveal, tile sequence | static editable shapes or native chart |
| Architecture | layers and boundaries | sequential layer emphasis | static native vector; Morph only when verified |
| Decision / summary | consolidate message | brief reveal and hold | static frame, optional Fade |

For additional motion design: use motion-html-presenter/motion-graphics-director and animation-principles-director if available; use threejs-engineer for actual 3D meaning and native fallback. Motion never hides qualifiers or invents numerical intermediate states. Honor reduced-motion, pause, keyboard navigation, no external requests in offline mode, no indefinite motion by default. Browser and PowerPoint are separate runtimes. DesignBookmark-derived ideas (text reveal, progressive panel change, focus, scrubber) are adapted, not copied assets; inspect per-component license before any reuse. The included demo has actual SVG/CSS animation and navigation but not JS or WebGL embedded in PPTX; Office Fade XML exists, playback in actual PowerPoint unverified.
