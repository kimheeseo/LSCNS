# 400GbE Leaf–Spine Optical Cable Resilience

STEP 1 · v0.1.1 · 2026-11-29

This lab models a two-spine, four-leaf fabric with four server endpoints and eight 400 Gb/s uplinks. Cases A and B use the same four 24-fiber OS2 trunks. Case C uses eight 12-fiber OS2 cables. The static visualizer displays cable, tray, and panel dependencies and surviving two-hop paths.

- [한국어 설치·실행 매뉴얼](README_KO.md)
- [STEP 1 검증 보고서](validation_report/STEP1.md)
- [광케이블 설계 및 극성](optical_cabling/DESIGN_KO.md)
- [선행연구 및 기술 근거](references/STEP1.md)
- [GNS3 native project](gns3/MPO-400G-SRLG-Lab.gns3)
- [GitHub Pages visualizer](https://kimheeseo.github.io/LSCNS/2027_OSK_Winter/)

The GNS3 lab is designed for FRRouting Docker and VPCS. The 400 Gb/s rate is a nominal input to the analytical model. Current verification covers static topology, cable mapping, known theoretical values, and API requests against a local mock. Live GNS3 and physical measurements are tracked in the validation report.
