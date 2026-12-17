# PD e Guia por conta

Botão de favoritos para o SharePoint RP Pag. Acha as PDs sem Comprovante em `Por Processo Judicial`, junta a Guia de cada uma, lê o Domicílio Bancário de Origem dentro da PD e copia o par para `RP/<ano>/<mês>/<data>/<pasta da conta>`.

- `index.html`: página de instalação e tutorial (já contém o botão)
- `pd-guia.js`: código do botão

A pasta de cada conta é achada pelo domicílio lido na PD. Se a data for organizada por secretaria, usa a pasta da conta dentro da secretaria.

Aba "Achar PDs na pasta errada": grava PD + Guia na pasta certa, confere e manda as da pasta errada para a Lixeira. Nunca substitui arquivo. Pasta nova só é criada quando a pessoa clica em "Criar".

Feito por Matheus André dos Santos Mendonça – ID 51612119
