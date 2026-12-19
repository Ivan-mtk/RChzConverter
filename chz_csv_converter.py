# -*- coding: utf-8 -*-
"""ЧЗ CSV Converter — графический конвертер актов приемки WB (xlsx)
в CSV для загрузки КИ в УПД (Честный Знак, ЭДО Лайт).

Формат (docs.crpt.ru, шаблон «Загрузка КИ в УПД из CSV»):
  одна строка CSV на каждый артикул продавца из акта (колонка E):
  1: № позиции | 2: наименование (артикул продавца) | 3: цена | 4: количество
  5: ОКЕИ (796 = штуки) | 6: НДС | 7: тип КИ («КИЗ») | 8+: КИЗ (каждый в поле)
Коды со спецсимволами " , ' < > & — в двойных кавычках, внутренние " удваиваются.
Кодировка UTF-8 с BOM, разделитель запятая, CRLF.

Возможности: выбор одного/нескольких файлов, папка целиком, drag&drop,
массовая конвертация, лог ошибок в error.log, «О программе» с инструкцией.
"""
import base64
import io
import json
import re
import sys
import tempfile
import threading
import traceback
from datetime import datetime
from pathlib import Path

# Логотип Репрайсера (logo.png из проекта радар-селлер) — иконка окна.
_LOGO_B64 = (
    b"iVBORw0KGgoAAAANSUhEUgAAAEAAAABACAYAAACqaXHeAAAhTUlEQVR4nM17CZhdVZXuv4dzzh1r"
    b"upWqSlUq8wAJAUIwCIIBRBSl7QapIMapv34+FPQ9p7affg9ims9GsVFpFRRtbYFnawrQBpFBpjAE"
    b"AiSEAKlA5lRqSGq+t+5whr33+9Y+91aKoeHR4us+9d2vqu5wztlrr/Wvf/1rXeDPeBhj+Lp16+Tq"
    b"1aslAPYWPsq6uroEfZbO8RY/+5YO9naf0BjD1qxZw7u7uzX9W7uK0Yau1QKgY3B4vH70yFizH4Vk"
    b"GDjc6MbG3HBLS3PecdAHYFBKqZVSU+clgyxdutSsX7+ezvtfzwDGGH7mmWfyjRs3RtX/6dzLHnzw"
    b"sZNe3tlzRt/gwNK+/oPtwyPDMybGJtJRoBBG9FYNKSWE5Mhm68pNjY3D7bM6B9raZu1asHDBxvPO"
    b"fd8zrosXGWOBvVAXxIauDVizZs1R6/xnGsAYw+iwK4n/n3/XXff95VPPbD73hRe2nzZwqK9u7+5d"
    b"GJsYQRCZmk8YwNOAByCofpRVXV3DERypdBLz5s1Bx6xZ5WOOPfaplSevuv+Si7tudxxnR2QNBwov"
    b"/Kkewf6UD1OMrl+/PhJCYHi4tOLmX/38048/+mjX9ue2Ne/btxeVSoUcXCHVCK+hnSXqFjCvfga0"
    b"W8c4awVDHcB8GFSglQ8R+UZOjqFQ2GeKpd1G5fsBP88dIVn77HYct2z55Kp3vuuOCz500Y3veMfy"
    b"jb7vg/Dl4YcfVowx8//NAOvWrePr16+nP7UxZt7119/4t3+8/961T21+oq6/fwCAUMxbiuaOZVx2"
    b"nMDC3HJ4yVYEcCEYg1EazDAwTpdXMOQYBuBCAEpbg0S6BFbuh3PkWTPa+5ypDD9nEA2JXFMjTjhp"
    b"ZbD6zLNv/fxlX76mqcl7bto96T+7ATZs2CAo/ijmb7/9d5+57dbbrnjwofvbBgcHAV4fJdpWiGzb"
    b"aubNWA2dy0IJgchPUmjEV9OazAZwAxs4r7gVBmUMOI+jgUt6GPBKHlHxRei+p83krk0qKG7ndXX1"
    b"/NR3nZE//wMfvPZzn/vMdxhj5ZpH/tkM0NXVJbq7u2nxHVdcse4Hv//9nRds2/YsuXmUnbVKeAs/"
    b"zHTTqXC8OijDoHhod5trES+PsgEZorrYVxqADmNfjyGFwTANzRSE4ZAigmME2Fgv/EN3Y3jfRqWK"
    b"O8SCefNxzvs++MhXvvyVyxYtmvNi7R7fdgN0VU/8wgt7Tr/m21f/4o7f37pwfGw8curn8+YlF3I5"
    b"8wOoJDvhE1ibAJx+mEseDoYINkLpahYHa4ucFramZqH4ffS60Nx+RPEyAjhgWsNlGq5woPIvY2L3"
    b"BlN8+bfKdZQ886z3Hrn0c//j8q6/PP9WrbWoIqt5WwywcuVKZ8uWLWH37f+25mc3/vTnD/zx7nSk"
    b"TJTqOE8ml38EsukkmMhFZBQMD8ERQjMJwzURAIB2rpoARGwa+zctjzEOinoFY3ebQoTsQK9x7diH"
    b"kgWEnCGK+QRklATBhRRj0L1/xNjWXyk9uVOsXHmyvmTtx7701a986TqtNZGoNwVH9maLJ5Sl3P6L"
    b"X9zU9cMfXXfTlme2JISsV7mFXcJZdAmK6U5A+bB4RjHMGbT1YFNdJu02twbQkYJQFfBIQWsFKAMT"
    b"GTDXQehyGEnmSYCyCn0ghg06h646D0O8uQbMGIQyRJoBqcO7cHjHT3W5/4+YO28+X9O19ovXfvcf"
    b"vq8iRW9W/2EDdFXd/l9uvvmif7r2uzdt3fZsUrgzdPOyT3JnwUeRlwzC3oxz1NkYt7sUL5pDogLl"
    b"5+FXfASVElR5CEJXECmDtCfR1pjAob4xhDIFJQEmcnCSWTiehJfKQHqpeNHGsT6tWGRDyMIkC8AV"
    b"h+dIlCu7Udp2vSnvvRdzOxeyj33yE1+6+ur13zv99NPtBr5lA3R1bRDd3WvU7bffcfo1//ite57c"
    b"tCklZafJnvAJnlz8IagwDUU7IkPr4mQAOhk3DuIAzKPiH0EwPgidzyNSEYzRYFyBCQ1VCrB46Vxc"
    b"eO583HDd3fB5DpEowxgPhkKGwiXpIZFrQSrbCcEaETGJkMLKHhoJAlgD+FCIHIOkfxDlZ28wY/vu"
    b"0fMXLuKf/ptPX/y1r321+42AUb4Bu9Olkum88MLzf7n5iSfT3M2o7AlrhbN4DUohg0MfJrdWHBGP"
    b"gY32hRkfUWkQ5fx+lMtDoLB2wgQc8gx6vzUPpcEI0gFSKY5IAJoT2rtgZEyEUIzSp4/84G6URoeQ"
    b"Sc+AWzcbItkEY0J7LU3XYwqca3Bl4DuLkD7hS6zMymzv7o34Tfevb/zFLRt2/fXH1mz793iCfF23"
    b"YIxTOvr4xz913caND843zFV1x14kEos+iJJikIbDsBiUCOwiZuAggKlMoDh6CDq/38a3yzyAhTA8"
    b"9kACN2kkmKbAVGBhBSZgUHChGOBoF5pHMLwCrRNgxoUwCrpSQKE8AVEYQbJhHpJ1rVCuh4CRRxFK"
    b"xMUmDx0UkwtQf8LnuSmO6+3btjb88mc33GiMeQ9jrHg0Dx09+Gtdv0swxtSVV37z0gceeOCCctmP"
    b"Uh1nC2/pJSgzD66pvCJuDGE4VzD+KAp92xGM7rdcJzIModIIVIhQVaqPAKH27d9GBTbPM0FQ6UOp"
    b"EkJTQgAfEfkXuboo2ixCKZFxCeZPwD/Sg8Lwbhjjw3AiTpRDqh4oQkCHSLoLMXPJ5dx4HdGWrZvf"
    b"cfHFa68QQuiuri7+hh5gqq7f09Mzd+3aj105MHDIeMnjRGLJWpT5bGhTgmSvNKOknS8cwMTAQaig"
    b"CE9WsDh9GHNVP2Akytbjq+FHC4EA4xqVcBKLnF4sK+dxVsPTqBgPWiUxFDXjcNCEUe0AgkOwhCVH"
    b"lGWYZYgBSvn9MKaIVNsShLIuZpeM2TDiUPAjhdTMU1C/9CNifMv39JanNn/+qqu+ddvXv/63m6ub"
    b"rl/XAN/4xjcY1eHfvOqa/9XTs6uVsXqVPeYDQs9YBl0BuOMgNBqcUV7ncHgZfuEAJvt3wYQBmHBR"
    b"zybwuWUDONd5AVFkEFJKQzUECCip6COGZyII/iKSux7G0uOF9RjDUxiNkhgY4dg03oI/HJmNfcEc"
    b"CJeMSEsj7IjDqDLRD6UqSLevgHKz1mHiTGygmIsJpuHNP5ul+p4w+w9sStx1151XGGM+VOUFU3so"
    b"a4uvgcQtt2w48aq/v/Jj5fKkzrS8myfnnY28EpDCB9PkrpT4AIcWURxCfmAPWKQguUREBS4L0MaH"
    b"Mdv0ItRU6FQzuKkZIKa5cfgA2gdaBcWxhlYCAhJuLsD72hrxF50juLFnDPdMLELFqQdjZEi6hzjN"
    b"+oURmMGdyHSsALewTOfklodowyFkO3KL/oofGnpevbSr57zLLvv8eQDump4VZM0AO3bsoN3Hv/7r"
    b"zZfu792X5k42Si98r1RuBxjV8TympfRwjIHxhzF2eD9MqGyFF29xTFYizREQSBpmkZrg3wafTZW1"
    b"MLTWsDtKhrMZBAJKewggkMQYVmfHMeuEQbTsKuOWoaXwZbIKjnE4Ce4iKAyhPLgHdc0LEAo6n2Um"
    b"9icySfDW05DuPAujB+/gT2558vPGmPsI414BguvWrSMJS3V3d8/t2bmjyy/7SM1cIbz2E1GhhYv4"
    b"ti0/ZxyOijA51gvlj1teXi1dqgWPgXQEPMexv116uBKOK+3v+H96XsKRAq4U9jc9pDAQogiPleEq"
    b"wJQizJK9+PKyrfirlp2IKkGND9pkypmGA4No9ABKhRHaGsu8Le0mpsgUyok2yHkXCC3qTe/evWd/"
    b"7gtfOLmKAXbt1gPWr19vt7D7N7ddMNDfnwP3lNt+joi8OQBRVxFZsmN0wu5TWNyLoDAAyYmuRlO5"
    b"hBuDwAjsmMyihS9AoAL4TghmfZLZ9BdTnLgYUhGxuhDCTcNRBu1uhDYxASUKQBRA8wSUNmhnI/js"
    b"gv3YPt6Abf6x8HgIRAkwur6gtQQIJnbDTdWDuRkwo+x1BHEDaGSbFyJsO16N9W9ynn5i88WMsSeq"
    b"kh1qIUDChly+/Pj3VyoVI7PHwMstR6Q8Wm7VpWLRSgdFFEYPWsMQ6NlV2XKGdkRhQjXiH58M8eOg"
    b"CaxazlrsdxJggm4rRnQiReQJueYkeo/k4WgPOV3A0twY1i7ux0pnl0V3h3bTD3G8sx9r2tvx0q6F"
    b"0HTXvATNaf85uBRQlQn4hX6kcvNBy9fM0iRwBJBuA+paPsCLvc+hb2Dg7DvvvLPx/PPPH6MlyRr4"
    b"XXXVt5eMT4y/kyyTzK3iMtsBrUOASlrjgBH6C4PJ8igCv2xDgVyxBmbWijBIchenvvscZJs5lJ5E"
    b"grnwQ+ChJ3pxZMwH3BhP4AeYN2cu3nfecjx+/R1QJk3VEp4YKeHZ7Vl8e1mIU9P7IIMKDBNI6BLe"
    b"lRvGnN4R7A2aYDwfihkIHYst9BMU+5BtaIVxc/B5GQ5xCMNRVB68xhWcO81mcmL8uJ/88y9XAHiQ"
    b"eAHpaZxy/+OPP3LS8NBwHWl4Xu44EfAGaF2GgRsjuQlgVAVBYdi6GOGC1TbspWM809og4XFc8aX3"
    b"YNWxjQig4YLj8GQRl/y3mzA0WIaToEqPIdAMkmlkHR9cBdCyAY5LO+ZiW34BfrInxLIVeTSxfqsg"
    b"FVkKM9J5zE0fwh6/GcwkwSBtVVhlr1D+KILSCJjXjFDQ4gPIKIWABfCaUqhvmavH+x8RBw/ufTdj"
    b"7MHu7m5GMrbhjKNQzJ8Z+IFxvDbIxhnVFFZN3jb9aohCEXzyiDWALfOri6cQsdBEqK81TEiYAagw"
    b"shworAAB0dqoAbLiIsyX4IkIrVmGjGSYUUceFiAoFABFgNiCZ4fqsXPIBZcuySngKkJbdBgL3DwU"
    b"T8JRKXhRrDPQg9MmKReThSMwughGFaRO2ignRcq4jWANx8MYhfGRkXfZkhtxNOlIRay9vf1YbTRL"
    b"Z2eyZEMrfB3BCIpeBWNrewm/kEdULkE4cWqjnYydoMYtrNAFTs9TRrLKTuwemnFEehSLOuqx6pQT"
    b"sHRJO46Z344FMz20tn4YLx0soeeFXmzadAiHJ0KMucBgkADnDrQJ4SCEayRc5UIT25Mx0tfC0CZY"
    b"I6ErRYAYqagDt3ULVYy0Gw6SMxYyxj3kJ/Jzf/e7hxrPP/+MMTKAeeCBJ1srFb/NMvv6DhY5jdXk"
    b"XOW99LwS8P1SXOfbi9LrVtOBplVStVcNiBpfoFK1dnNRWMGZ5yzEJRcci907h3Bb93akMrtx0fvn"
    b"40f/fD9aFizDaasW4JSTF+OOu3uwf/sO1GcjKB3GtQADJlkKw5xoYdHWAYYUo2m1DV0zjCrQEdUr"
    b"mXjhVf2JNEqZzTHmpuBXym03/uJHcwFYA+COO26dxcBb7Unq2uHz1LQdjlOm0gqBKVbTztFSKL5w"
    b"vPRYuZlqflTLXmOlMSGoLjb48a8ex7PP9QKBwtJlS5A3GntGDqOnL8Sjj/bgfWctwuwWgXlNBaxI"
    b"F6B9yv1kZoNBnsQexWxadiNKyzHvqB0h07bAqvhlJLIamsC26pzWA516xjMtGsUDmd69+2cBeNYa"
    b"YNu2p+uCyE/RHctkO1MsA+i8LXnjPVXQpgLDJy2KG8rpVeCrsg6bIchYtl6Ztifxs6T1VfDwH3qB"
    b"ZBYi2QCFCsY0w/ODIQLRCCQaoVWEux/ahBPrD+O7Kw6jtZKHjhhCzyqG2F9qRW9pFrjwoOCB21K4"
    b"VpsaQBJaUExXLK+wgk2VpdJ+SpGGm+wwUX4PxovD9VM8oK9vaEYQhhYUhHBEpKvUdZprkSKrSgYo"
    b"RNDMj8VOFiN6HCrM1jzFZAhdq/6MtHmaGOqC9gwmlii4lAVCBeNkICoHsO/Xz+BkIWHkMLJuHosb"
    b"RvCp2f1Y4fQiLBfBhYSEhp/IYfNLTejtbwQI23ipSuamUWtjKzYgSRolmb3mrbEbEC8RgqEShWCO"
    b"yFH/wRpgfHxcRmHtpmNzWXy3LRtAOA78cgHzO9I4edECK4KS69nKbhr4KQ1kEiU05SxCgVNlBoVs"
    b"hmPd312AMCCL082lURjYB797PbKHtkIlXUCU0OhMoEkopEMNXdG0GwhYBE+4eGi0E1vc5bjwwjPg"
    b"8YIlw5EF26rcZwxS2sPopMZTBwo2awgy7FGmZ0FZEpnTQFCqyCkDVCpFo3U0BRj0sO3KaV5AJCed"
    b"EpgzpxksKlprTlU4ltrSiRWSVZ4fP0dUVyApM1jUkXnF2SqbfgCMPAgvI1DiKQjHB8GL9g18bhBJ"
    b"Cc01EtLBc1EnvrWzE6XZ83HiMYATkECaslIcQESJOImBowWccQHWNwFSBoyJ7yM+LDm2KZGOKAqP"
    b"lsPCheHlKj219ZuGP61tQwsTqSye3zmO57f+YYr+xmXZtDhRETIJhg+e8Q7Mbq2H0RKSeAFCBEQN"
    b"yMaUWstF5A89A2FK4DwNoYvQKgTNQjhMIiCFiWkEsg1P+Z34zgsd2FQ6BqxnAFu27o3DjbzPonxV"
    b"jbV7Qc+n4LQvQZ3jwUQxDWe1tDwtbQqIowZIOJmhiigj0prTUAKpt69E+jg8HNeD4HWwRrQhMC0F"
    b"EQQohaxLcXYUQRjhCVFW1yPrxodXj8bTzsbk2JPgpfFY0CQJP5JQlPJMiKJI465DbfjJoROwxZ8N"
    b"KUMIw+DWNR29M2asO9eyNRG6wCQsebLRO82FCQwN4ZjyLbZXKqVharNbA8zsnFkoTI5WwjDyisUi"
    b"PNL1p5vA9utIyTGIiCFWDUPV2HQDKBVBUbOj9jlqggoHxVKI39z9APYO5q1LU8Xu+DmowdMR9e1G"
    b"Z73E+bn9SKMEZt2WweUMbn09Tlz6XuzZdBCjRypICKK+VGDFMU9xXWXCU4TMcAMn4U2veO2rVLtE"
    b"UYhiKc9IR3ATbn7KA849+52H9ry0c8jAdEalfpPmZRZpJ/a0uN8D8hjtODBBAM6oCnvzo4q9mCyF"
    b"+OFNm/DsM0NAOlHV8CTgHot0YhlyfRNInpjCeU1bIfyyRfKGcgEXzTiAcrARv5xoABxpFzylZtm4"
    b"t1xs6ojnTahCSNmGauy3tfKbg2nfRMXDwhGy0pRr6h/oHYh1jmuu+eHhMIgGbEeusNd4mLACZMzA"
    b"GAQhqHTgZOuthelTsbT1Jkf1XikNJlPN4JlZaMg1IZVrhkzWYfHiDvz3T52NQbTg+3uPx7N8ETgJ"
    b"JRF1gATMxCEsGbgLy8UAjMkgIlpsf6qqZvX+4p2KW3JcODbfU20QP129T5LXi4NANE4hNrj4uBUH"
    b"UEuknNt2zS6642By0JRGB8F5DUEJ3qlY8eClmsCIJVoBMr44e9VNxDdVWz8jtEFEhEUl4BmgODGO"
    b"IIygIoWk56I1l4HLk9g82o7re2ZjhNVXKbSCqxRWNQzh8jnPo9kfgg5jPZBgleL/NR5nFLwEkR1h"
    b"/6YhjGqwwuM+9OjLRpPQAn7w9ptvHrJrX43V9l1NTS0bLZCVBqEKQ3EOpRi213FhlAPXa4DrZWMP"
    b"tK531AtqlOTVMw+2SLOgOYm1H12Oc9+7BIZwIvBRKfuUj6GKBagwhQf7ZuG3I3MRORI8MuCGwyv5"
    b"uLClFx/t3AkRFuLKcyr2Y65iq3ULygzpTGPMSu2tV+ODcXBVghrpoaoIqWx2M+fWzFxuxEYr50xM"
    b"FJ9mDGXoyWQwvN0kO89gEXOnSt74PGk42U74lVFoGn4g3lAtR1/h869CAssRjMKTz+/DX3/0PTht"
    b"RRHPbX8BGTeLJc2NOGNVGzoWzUIutxwbfhdipSjgHck+VHQIVztIqDFcvngLeosMv82fApYMwQPq"
    b"GpHb0wACAaMGT3ZA1LUh0jEFJsOTmsdFAv7EDuQHt8XKOZcPx4MasBBiOc/fXP2RHinE02Q7/8hm"
    b"HZHLSRfcEEWuVX8SIjUDSKSt7BxL1LVi6NXBXwPQ2IukTOCFZ/ux7qpuPLpxB5pbmrHyXZ3oWJLD"
    b"6eeugsgksXnbIWwe6sB1h07AYdEMaQSUjFDREWbxPnxy0SHM44NgIaE65fiY+xN/oOack26DEskq"
    b"CaKMH9+XYAHCkR6tKke4dOSuzvaWZ6o3qmuaIP/hF37oe453PwfeHeb3ojzyHESmc2o9tsgwGk4i"
    b"iVT9bBSHDoLrChxdrbps5VgthKdcpuoR2kDRYFTKRZkJ3PPIAWDji1h+chO6PrQS/3Dd3agE5J0S"
    b"yNbjd2OdOOnIMC7vnERQGYOgYYuA46zMAXxmZg7X7F+JcpKGMej0SRjlwfEakc7kbEhQKBDtJfC2"
    b"gB31o9z3uKGmqxTexueff/5IrUPEp/wUQEOm4VZwPgld4nrfA0YGQwi59wp3pkU6mTaIVA48ijNE"
    b"ba9rO0/piuQxIlTEqYgbWAcyBq4wqMs4cNwkpK6Dqz3wyIVwM0gks5DKIGAZ/GRvB/5QmIco6dnJ"
    b"E6k06orj+PjMvTgntw8lS5oInOm8HlLpdjgyVcWduFq1eoAASqMvwx96hqDYuKnUhum+ymuuYIwR"
    b"AyMDOznndxKO+4efVuHoNhia8rKLoayqY/BxsqhrorI0A63igsOSJWsL8hJhS1XpUvdWgHkObFKB"
    b"AAVUhYeIuKqmNTocu4t0CQppwRzsVfNxw8tz0RfVwU1IGNeglNDIJQ/gsuUvYGlqELqShCalp64V"
    b"onEmaDhnOiwblYQOiwj3P6SMP8K4EJtOW7XqkSuvnAp9vKI3SMiYTqdvKJVLHw7DURntvR91uVUo"
    b"83qAsIBys10sg+tlUNc6F+OH90LrPITVv6grLPDU9sMol4oIAt+OyR2ZpPZ2xbqmZW/VXbKxWo0Y"
    b"i+40FmPngBiYSODp8QX4+R6GT7TvgqPLKDohQkRW5npPG7Anz+A0zER2ZicqUsbp2G5U7KkuZbL+"
    b"5zDR+yCYIIaYuP7ee+/177nHrvs1BrCzf8Vi8VHuOL8FoovLBx5RmRknicT8C+GHVvyybk51Vcgk"
    b"ZH0rUlqheOSF2AM4x3jA8cWr74KLMpidC4ibAOWAQzqk76kqrY41w9qjJnvVtpAbhUnZgJ/3Lcd9"
    b"hzogjbJjdxVpbJgUnBR0UwO8lgVQktpl8XDV1GbS7FB4EKO7btXaHxLc5Y+f0nzy7RsPbKTdV284"
    b"IJFwGr5ZisY/oPREZrTn1ybXvJzx7DG2mJjyHe7ANx7cpnbUm3GMDQ1Y0YSE1KIxKAYeGKM+P+0F"
    b"h7ATYwqcJkCqOuNrs8cUesbZRQuUdQI7WX3VYKMwYQpSMyiPI9uyEKGbtXKdHdKqNmIpTB0RYHzf"
    b"bRgfeMxwLlWCiaseOfgIze5a6Hw1BmA6FpRKQ88zrq9lnLEgvzsq7bwFrhmkuW6rw9fwnnT9CB50"
    b"bjlSbcsgRR1MFIGJENJV8ATgUl+RqkCCIKsgSTJHVWGgxhW1yqv8zm5hjVJxCMo6JoTkFXCnYpuh"
    b"CSaRaJyN+o7TIJPN8ZBWNfysSAJh+4V+/1MY7bktAisJxvnNxUrlvosuuqg2Pzh18On/1Ixw5ZVX"
    b"8lUnn3wNM+wxMOXke+9X4Uv/hqSYhOLT1aJ4d6kfn2poQ2PnEqTrZ8JE0spejgrBqXqkRmc8/fgq"
    b"vni0mqv9P/0gQUWwCrgO7IidRh0yrQuRbZ9re4C2ZUcMsPp+ChGaNzbFlzDx/M80yn2Scb7ba6z/"
    b"GoVYd3f3a/izfB0D0JcSaFKk7Bjn0pBHG42ebB7tuUXPSLVwb86HUIlilTbm/rGCFFIDIplDamY9"
    b"nMIoymOH4JdHoI1fzR5xapq+eNIJZFVbOLrqo3YgdhcI4hkZeJk2pBs6IDONVrGPN+DoZsb0WIAH"
    b"ezD54g0mGttimOAVVzqXloeHB20Kep2ZQf46BpgKhZCFOxwpL2VcKBWNmSNbf2wq+x+zU5pRPNsJ"
    b"Xr0JGpYKmIMyq4NoXIT6uSvhtR8HWdcBLkjFFPGctJXe4pWS4n1kNEZsqx/bqTPqLtHOOuCJBvCm"
    b"BcjMOhHp9uVAth0VeDZ92jkAEkTIA4yCI1wkKkOY3PIDTB54KGKSC8b4V8MwfNDErv+6Y3Ls3zHA"
    b"lIdwTqoj+58a5vtkFpbqQPbEz7LE/HPgh0RcYuCLF1ETIWImRu4pQh+6nIcfTMAvjwFBGVophCqE"
    b"IwQy6TTGRseoVWxFC+IWTiqNhJeASNQBiZw9pyVWZCZx1IM0pwlBjYRhSJUHkd/6PTPR+5AyjKij"
    b"vhbQX6GNfKNpUYY3P+zUmGHmCwC+RyK/cBtZ84pPcmfeh1HGDGgVVGf/qyVwTYs/+kw1/Wmw0AdT"
    b"UTz1GYUgCU5ISaK9nQQTTtK20bX9TgEVW0epNf2pq9ch9yd8oNGdaKIHxS3/YioDm4laSK3VtYzp"
    b"rxCWrV+/vta1+Q8bgA7JGIsMM18E2LXUBeUsoRoWni8Sx6yFnznGNkVt13ham4wOkq1j0HRtK0to"
    b"ZeeLbAeFx1qCVXoMDTeRjB7nB+ovchqMru1dtQ9pQdgqnBJJPQjVdz9Gtv0fHU3uY0w4DEp9xyD8"
    b"anUO6E0nxtkbvfiq91Ebnaav1xiwG5hmTQYsdBqOlekln2CZjlWoeE2o2LY3NSqpTohH5WkizJBX"
    b"UvlsxeRYyZ2uKsUbTWVt3GLjdlSeQVlj0gRZZLGBhqE8WQDGX8LEnntR3ndfhOCIZMKtMGP+Tuvg"
    b"n6ozD2+482/VAK8IBynlijAMfwywVXQNyepUqvMMkTrm/dBNJ0EhZ8doCT1oV0MrGpB3UAlLnQkR"
    b"M79pl58adrTgGs/7xd8goa4RDWOSQRmSkwcRHvgDJnfdof1in5VBwNguweVlWvv3X3TR/9vO/ynf"
    b"GRIWE0xjHTD2vzkTlzOIlDK+EglKg6fwROs7Wap1BUJ3IXwhEfEyTBQ3TokG27h+VQUZf+2Murg0"
    b"+xt/j8DYCiqEFw6CTR5AsX8b/EOPqXBkJ3WYhGZSKUQ3wSS/zlh58M0A7+0yAB3VCzFIKU5Vkfga"
    b"Y+YvNH0FzoofdUo2Hc9EywqenbEYTqYVgdeCMNFid59KaFLbapIjHbbRSXhAApwqwi3mofwB5Md3"
    b"QB3pMXp0qw7ye7nli1xQ+n1UcHN1oHB3fIbXz/N/zq/NsdWrV4tHNm6MqIYTQp6vmP4sM+y9UBQB"
    b"VjnVzKs33JsJp34eE+lOZrwWRuJqKklTXjz+ghSNzAQBSqUJqNJhg8lBRBN9Oir2kREYjE9JvdaE"
    b"f8ww/AR6xW8Y2xoSva0yvLf1G6Vv5aiOEFbVYeBUANeBMfo6m3ntw1Nc5iLHbY4crzlyEjMiJ9Ec"
    b"CqcpBEvFtWwVE/nUg73MGPspIM5dunSp+6pr/5c5BKHv1ChsPRohxNlg7Bvg7D7i5BCiwBk3DqO2"
    b"hf3m4JRh6G+a42WMl8D4Ps7Ywwzi2xDivBTQRhewPb54vs8S6Lfjphn+fB5h47H2NThjDDX15giI"
    b"dg7TYMBz2tYitstM7jvCGMsrxfqA6CADSLc7SqpigPtPdXW8xaO2U3YWcVqIxC9Oa6pMf63297rY"
    b"kJQG3upX79/S8X8BUAufN4vyaXMAAAAASUVORK5CYII="
)

import openpyxl

OKEI = "796"       # единица измерения, штуки
KIZ_TYPE = "КИЗ"   # тип КИ (колонка 7)
SPECIALS = set('",\'<>&')

APP_NAME = "ЧЗ CSV Converter"
VERSION = "1.1.0"

# Лицензия и дисклеймер (показываются в «О программе»)
LICENSE = (
    "Лицензия: MIT. Программа бесплатна: свободное использование, изменение\n"
    "и распространение при сохранении лицензии. Исходный код:\n"
    "https://github.com/Ivan-mtk/RChzConverter"
)
DISCLAIMER = (
    "Отказ от ответственности: программа предоставляется «как есть», без "
    "каких-либо гарантий. Автор не несёт ответственности за любые прямые или "
    "косвенные убытки, потерю данных, ошибки в документах и последствия "
    "использования сгенерированных файлов. Перед подачей в «Честный знак» "
    "проверяйте результат самостоятельно."
)
CONTACT = "Telegram: https://t.me/Osvostrastenz"  # обратная связь; пусто = не показывать

# Ссылка на файл с версией для проверки обновлений (JSON: {"version": "1.2.0", "url": "..."}).
# Пусто = проверка отключена.
UPDATE_URL = "https://raw.githubusercontent.com/Ivan-mtk/RChzConverter/main/version.json"


# ---------------------------------------------------------------- лог ошибок
def log_dir() -> Path:
    """Каталог для error.log: рядом с exe (или скриптом), при неудаче — %TEMP%."""
    if getattr(sys, "frozen", False):
        base = Path(sys.executable).parent
    else:
        base = Path(__file__).resolve().parent
    probe = base / ".chz_write_test"
    try:
        probe.write_text("ok")
        probe.unlink()
        return base
    except OSError:
        return Path(tempfile.gettempdir())


def log_error(exc: BaseException) -> Path:
    """Пишет traceback в error.log. Возвращает путь к файлу."""
    path = log_dir() / "error.log"
    try:
        with open(path, "a", encoding="utf-8") as f:
            f.write(f"\n===== {datetime.now():%Y-%m-%d %H:%M:%S} "
                    f"{APP_NAME} {VERSION} =====\n")
            f.write(traceback.format_exc() or repr(exc))
            f.write("\n")
    except OSError:
        path = Path(tempfile.gettempdir()) / "chz_converter_error.log"
        with open(path, "a", encoding="utf-8") as f:
            f.write(f"\n===== {datetime.now():%Y-%m-%d %H:%M:%S} =====\n")
            f.write(traceback.format_exc() or repr(exc))
            f.write("\n")
    return path


# ---------------------------------------------------------------- обновления
def check_update(current: str = VERSION) -> dict | None:
    """Проверяет UPDATE_URL (JSON {version, url}).

    Возвращает данные новой версии или None (нет обновления/выключено/сбой).
    Сетевые ошибки не считаются ошибкой — программа работает и без интернета.
    """
    if not UPDATE_URL:
        return None
    try:
        from urllib.request import Request, urlopen
        # User-Agent строго латиницей: urllib не кодирует не-ASCII заголовки
        req = Request(UPDATE_URL, headers={"User-Agent": f"ChzCsvConverter/{current}"})
        with urlopen(req, timeout=5) as resp:
            # utf-8-sig: GitHub может отдать JSON с BOM — json.loads его не ест
            data = json.loads(resp.read().decode("utf-8-sig"))
        new = str(data.get("version", "")).strip()
        if not new or new == current:
            return None
        # простое сравнение версий "1.2.3"
        def key(v: str) -> tuple[int, ...]:
            return tuple(int(x) for x in re.findall(r"\d+", v))
        if key(new) > key(current):
            return data
    except Exception:
        return None
    return None


# ---------------------------------------------------------------- конвертация
class NotActError(ValueError):
    """Файл не похож на акт приемки WB."""


def read_kiz(xlsx_path: Path) -> tuple[list[list], int, int, list[list]]:
    """Возвращает (позиции, заявленное «Итого»/сумма, сумма по строкам, пропущено).

    Позиция = [наименование (артикул продавца), список КИЗ, количество].
    Одна позиция на каждый уникальный артикул продавца (колонка E акта),
    порядок — по первому появлению в акте.

    Пропущено = список [наименование, количество] для строк, где товар
    указан, но КИЗ пуст (например, «Неопознанный товар») — такие строки
    не попадают в CSV: кода-то нет. Частый случай — акт, в котором
    приняты не все товары.
    """
    # read_only не используется: часть актов WB отдаёт битую dimension-информацию
    try:
        wb = openpyxl.load_workbook(str(xlsx_path), data_only=True)
    except NotActError:
        raise
    except Exception as e:
        raise NotActError(
            f"не удалось открыть «{xlsx_path.name}» как файл Excel (.xlsx).\n"
            f"Возможно, это не тот файл или он повреждён.\n"
            f"({type(e).__name__}: {e})"
        ) from e
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    wb.close()

    # --- дружелюбная проверка, что это действительно акт приемки WB ---
    flat = [str(c) for r in rows[:15] for c in r if c is not None]
    looks_like_act = any("Акт приемки" in c or "КИЗ" in c for c in flat)
    if not looks_like_act:
        raise NotActError(
            f"«{xlsx_path.name}» не похож на акт приемки WB:\n"
            f"не найдены строки «Акт приемки товара» и колонка «КИЗ».\n\n"
            f"Нужен файл акта (.xlsx), который WB выдаёт вместе с "
            f"принятым товаром — например act-income-*.xlsx."
        )

    total = None
    for r in rows:
        if r and r[0] == "Итого":
            total = int(r[8])
            break

    positions: list[list] = []   # [наименование, [КИЗ], кол-во]
    index: dict[str, int] = {}
    counted = 0
    skipped: list[list] = []     # [наименование, кол-во] — строки без КИЗ
    for r in rows:
        if not (r and isinstance(r[0], (int, float))):
            continue
        # наименование — из «артикул продавца» (колонка E),
        # при пустом значении — из «Товар (наименование)» (колонка B)
        name = str(r[4]).strip() if r[4] is not None else ""
        if not name:
            name = str(r[1]).strip() if r[1] is not None else ""
        name = " ".join(name.split())  # переносы строк/двойные пробелы → один пробел
        qty = int(r[8]) if isinstance(r[8], (int, float)) else 1
        if not r[6]:
            # строка товара без КИЗ: включить в CSV нечего —
            # пропускаем и помним об этом (акт с непринятым/неопознанным товаром)
            skipped.append([name or "без названия", qty])
            continue
        counted += qty
        if name not in index:
            index[name] = len(positions)
            positions.append([name, [], 0])
        pos = positions[index[name]]
        pos[1].append(str(r[6]).strip())
        pos[2] += qty

    return (positions,
            (total if total is not None else counted),
            counted,
            skipped)


def esc(code: str) -> str:
    """Экранирование значения CSV (КИЗ, наименования) по правилу ЧЗ."""
    if any(c in SPECIALS for c in code):
        return '"' + code.replace('"', '""') + '"'
    return code


def validate(kiz: list[str], declared: int, counted: int,
             skipped_qty: int = 0) -> list[str]:
    """Список проблем (пустой список = всё ок).

    skipped_qty — суммарное кол-во пропущенных строк без КИЗ (непринятый
    товар): они законно не попадают в CSV, поэтому «Итого» сверяется с
    counted + skipped_qty, а не с counted.
    """
    problems = []
    if not kiz:
        problems.append("в акте не найдено ни одного КИЗ")
        return problems
    if declared != counted + skipped_qty:
        problems.append(
            f"«Итого» = {declared}, а сумма по строкам = {counted}"
            + (f" (+ {skipped_qty} пропущено без КИЗ)" if skipped_qty else ""))
    if len(kiz) != len(set(kiz)):
        dups = len(kiz) - len(set(kiz))
        problems.append(f"найдено дубликатов КИЗ: {dups}")
    bad = [k for k in kiz if len(k) != 24 or not re.fullmatch(r"01\d{14}[!-~]{8}", k)]
    if bad:
        problems.append(f"некорректных КИЗ: {len(bad)} (например {bad[0]!r})")
    return problems


def convert(xlsx_path: Path, out_path: Path) -> tuple[int, list[str]]:
    """Конвертация. Возвращает (кол-во кодов, предупреждения).

    Предупреждения — например, список строк, пропущенных без КИЗ
    (акт, в котором приняты не все товары). Фатальные проблемы → ValueError.
    """
    positions, declared, counted, skipped = read_kiz(xlsx_path)
    kiz = [k for _, ks, _ in positions for k in ks]
    skipped_qty = sum(q for _, q in skipped)
    problems = validate(kiz, declared, counted, skipped_qty)
    if problems:
        raise ValueError("\n".join(problems))

    # одна строка CSV на артикул: №, наименование, цена, кол-во, ОКЕИ, НДС, тип, КИЗ…
    lines = []
    for i, (name, ks, qty) in enumerate(positions, 1):
        parts = [str(i), esc(name), "", str(qty), OKEI, "", KIZ_TYPE] \
            + [esc(c) for c in ks]
        lines.append(",".join(parts))
    data = "\r\n".join(lines) + "\r\n"
    out_path.write_bytes(b"\xef\xbb\xbf" + data.encode("utf-8"))

    warnings = []
    if skipped:
        detail = "; ".join(f"{n} — {q} шт" for n, q in skipped)
        warnings.append(
            f"Пропущено строк без КИЗ (товар не принят/не опознан): "
            f"{len(skipped)}, {skipped_qty} шт.\n{detail}")
    return len(kiz), warnings


def collect_xlsx(paths: list[Path]) -> list[Path]:
    """Разворачивает список (файлы + папки) в отсортированный список .xlsx.

    Папки обходятся рекурсивно; скрытые/служебные файлы (начинаются с «~»
    или «$») пропускаются.
    """
    found: list[Path] = []
    for p in paths:
        if p.is_dir():
            found += [f for f in sorted(p.rglob("*.xlsx"))
                      if not f.name.startswith(("~", "$"))]
        elif p.is_file() and p.suffix.lower() in (".xlsx", ".xlsm"):
            found.append(p)
    # дедупликация с сохранением порядка
    seen, out = set(), []
    for f in found:
        key = str(f.resolve()).lower()
        if key not in seen:
            seen.add(key)
            out.append(f)
    return out


def convert_many(jobs: list[tuple[Path, Path]]) -> dict:
    """Массовая конвертация. jobs = [(вход, выход), ...].

    Возвращает {ok: [(вход, выход, n, предупреждения)], failed: [(вход, ошибка)]}.
    Один битый файл не останавливает остальные.
    """
    ok, failed = [], []
    for src, out in jobs:
        try:
            n, warns = convert(src, out)
            ok.append((src, out, n, warns))
        except Exception as e:
            failed.append((src, str(e) or type(e).__name__))
    return {"ok": ok, "failed": failed}


# ---------------------------------------------------------------- GUI
def out_name_for(src: Path) -> str:
    """Имя выходного CSV для файла акта (chz_upd_<номер>.csv)."""
    return Path(default_out(src)).name


def open_about(parent) -> None:
    """Окно «О программе»: назначение, инструкция, лицензия, дисклеймер."""
    import tkinter as tk
    from tkinter import messagebox, ttk

    win = tk.Toplevel(parent)
    win.title(f"О программе — {APP_NAME}")
    win.resizable(False, False)
    win.transient(parent)

    body = (
        f"{APP_NAME} v{VERSION}\n"
        f"{'=' * 62}\n\n"
        f"НАЗНАЧЕНИЕ\n"
        f"  Конвертация актов приемки Wildberries (.xlsx) в CSV для\n"
        f"  загрузки КИ в УПД (Честный Знак → ЭДО Лайт).\n\n"
        f"КАК ПОЛЬЗОВАТЬСЯ\n"
        f"  1. Добавьте файлы актов: кнопкой «Добавить файлы…»,\n"
        f"     «Добавить папку…» или перетащите их в окно программы.\n"
        f"  2. Укажите папку, куда сохранить CSV.\n"
        f"  3. Нажмите «Сконвертировать».\n"
        f"  4. Откройте ЛК ЧЗ → ЭДО Лайт → Создать УПД →\n"
        f"     блок «Товары» → «Загрузить из csv».\n"
        f"  5. После загрузки впишите в УПД цены и НДС\n"
        f"     (файл их не содержит и может затереть ранее введённые).\n\n"
        f"ФОРМАТ ФАЙЛА\n"
        f"  UTF-8 с BOM, разделитель — запятая. Одна строка = одна\n"
        f"  позиция (отдельная строка на каждый артикул продавца):\n"
        f"  <№>,<артикул продавца>,,<кол-во>,796,,КИЗ,<КИЗ_1>,…\n"
        f"  Лимит ЧЗ: не более 10 000 кодов и 10 МБ на файл.\n\n"
        f"{LICENSE}\n\n"
        f"ОТКАЗ ОТ ОТВЕТСТВЕННОСТИ\n"
        f"  {DISCLAIMER}\n\n"
        + (f"КОНТАКТ: {CONTACT}\n\n" if CONTACT else "")
        + f"ЛОГ ОШИБОК\n"
        f"  При сбое рядом с программой создаётся error.log —\n"
        f"  пришлите его, если что-то не работает.\n"
    )

    txt = tk.Text(win, width=74, height=32, wrap="word",
                  font=("Segoe UI", 10), padx=12, pady=10,
                  relief="flat", background="#f6f6f6")
    txt.insert("1.0", body)
    txt.configure(state="disabled")
    txt.pack(fill="both", expand=True)

    btns = ttk.Frame(win)
    btns.pack(fill="x", padx=12, pady=(0, 10))

    def do_check_update() -> None:
        if not UPDATE_URL:
            messagebox.showinfo(APP_NAME, "Проверка обновлений не настроена.")
            return
        ttk.Label(btns, text="Проверяю…").pack(side="left")
        def work() -> None:
            data = check_update()
            def done() -> None:
                for w in btns.winfo_children():
                    if isinstance(w, ttk.Label):
                        w.destroy()
                if data:
                    messagebox.showinfo(
                        APP_NAME,
                        f"Доступна новая версия {data.get('version')}!\n"
                        f"{data.get('url', '')}")
                else:
                    messagebox.showinfo(APP_NAME, "У вас последняя версия.")
            win.after(0, done)
        threading.Thread(target=work, daemon=True).start()

    ttk.Button(btns, text="Проверить обновления",
               command=do_check_update).pack(side="left")
    ttk.Button(btns, text="Закрыть",
               command=win.destroy).pack(side="right")


def build_gui() -> None:
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk

    root = tk.Tk()
    root.title(f"{APP_NAME} v{VERSION}")
    root.resizable(False, False)

    # иконка окна — логотип Репрайсера
    try:
        logo = tk.PhotoImage(data=base64.b64decode(_LOGO_B64))
        root.iconphoto(True, logo)
        root._logo = logo  # держим ссылку, иначе GC удалит
    except Exception:
        logo = None

    pad = {"padx": 10, "pady": 6}

    # --- шапка с логотипом Репрайсера ---
    head = ttk.Frame(root)
    head.pack(fill="x", padx=12, pady=(10, 0))
    if logo is not None:
        ttk.Label(head, image=logo).pack(side="left")
    ttk.Label(head, text=f"{APP_NAME} v{VERSION}",
              font=("Segoe UI", 13, "bold")).pack(side="left", padx=8, pady=4)
    ttk.Label(head, text="акт приемки WB → CSV для ЧЗ (ЭДО Лайт)",
              foreground="#666").pack(side="left", pady=4)
    ttk.Button(head, text="О программе",
               command=lambda: open_about(root)).pack(side="right", pady=4)

    frm = ttk.Frame(root)
    frm.pack(fill="both", expand=True, padx=10, pady=10)

    # --- список файлов ---
    files: list[Path] = []
    ttk.Label(frm, text="Файлы актов WB (.xlsx):").grid(
        row=0, column=0, columnspan=3, sticky="w", **pad)

    lst = tk.Listbox(frm, height=6, width=76, font=("Consolas", 9))
    lst.grid(row=1, column=0, columnspan=2, sticky="we", **pad)
    lscroll = ttk.Scrollbar(frm, command=lst.yview)
    lscroll.grid(row=1, column=2, sticky="ns", padx=(0, 10))
    lst.configure(yscrollcommand=lscroll.set)

    def refresh_files() -> None:
        lst.delete(0, "end")
        for f in files:
            lst.insert("end", str(f))
        btn_convert.configure(
            text=f"Сконвертировать ({len(files)})" if files
            else "Сконвертировать")
        if files and not out_var.get():
            out_var.set(str(files[0].parent))

    def add_paths(paths: list) -> None:
        """Добавляет файлы/папки (из диалога или drag&drop), без дублей."""
        added = collect_xlsx([Path(p) for p in paths])
        known = {str(f.resolve()).lower() for f in files}
        for f in added:
            if str(f.resolve()).lower() not in known:
                files.append(f)
                known.add(str(f.resolve()).lower())
        refresh_files()
        if not added and paths:
            log_set("Нет файлов .xlsx в выбранном источнике.", "#b00020")

    def browse_files() -> None:
        ps = filedialog.askopenfilenames(
            title="Выберите акты приемки WB",
            filetypes=[("Excel", "*.xlsx *.xlsm"), ("Все файлы", "*.*")],
        )
        if ps:
            add_paths(list(ps))

    def browse_dir() -> None:
        d = filedialog.askdirectory(title="Выберите папку с актами")
        if d:
            add_paths([d])

    def clear_files() -> None:
        files.clear()
        refresh_files()

    btns = ttk.Frame(frm)
    btns.grid(row=2, column=0, columnspan=3, sticky="we", padx=10)
    ttk.Button(btns, text="Добавить файлы…",
               command=browse_files).pack(side="left", padx=(0, 6))
    ttk.Button(btns, text="Добавить папку…",
               command=browse_dir).pack(side="left", padx=(0, 6))
    ttk.Button(btns, text="Очистить",
               command=clear_files).pack(side="left")
    ttk.Label(btns, text="или перетащите файлы/папки в окно",
              foreground="#888").pack(side="right")

    # --- выходная папка (или файл при одном акте) ---
    ttk.Label(frm, text="Сохранить CSV в:").grid(row=3, column=0,
                                                 sticky="w", **pad)
    out_var = tk.StringVar()
    ttk.Entry(frm, textvariable=out_var, width=58).grid(
        row=3, column=1, sticky="we", **pad)

    def browse_out() -> None:
        if len(files) == 1:
            p = filedialog.asksaveasfilename(
                title="Куда сохранить CSV",
                defaultextension=".csv",
                initialfile=out_name_for(files[0]),
                filetypes=[("CSV (UTF-8)", "*.csv")],
            )
        else:
            p = filedialog.askdirectory(title="Папка для CSV-файлов")
        if p:
            out_var.set(p)

    ttk.Button(frm, text="Обзор…", command=browse_out).grid(
        row=3, column=2, **pad)

    # --- журнал ---
    log = tk.Text(frm, height=12, width=76, state="disabled", wrap="word",
                  font=("Consolas", 10))
    scroll = ttk.Scrollbar(frm, command=log.yview)
    log.configure(yscrollcommand=scroll.set)

    def log_set(text: str, color: str = "#000") -> None:
        log.configure(state="normal")
        log.delete("1.0", "end")
        log.insert("end", text)
        log.configure(state="disabled", foreground=color)

    def log_append(text: str, color: str = "#000") -> None:
        log.configure(state="normal", foreground=color)
        log.insert("end", text)
        log.configure(state="disabled")

    def fail_msg(e: Exception, src: Path | None = None) -> None:
        """Пишет ошибку в error.log и показывает окно с путём к логу."""
        log_path = log_error(e)
        detail = f"Файл: {src}\n\n" if src else ""
        log_set(f"ОШИБКА:\n{detail}{e}\n\n"
                f"Подробности записаны в:\n{log_path}", "#b00020")
        messagebox.showerror(
            APP_NAME,
            f"Не удалось сконвертировать.\n\n{e}\n\n"
            f"Подробности — в файле:\n{log_path}")

    # --- конвертация ---
    def do_convert() -> None:
        if not files:
            messagebox.showerror(
                APP_NAME, "Добавьте хотя бы один файл акта .xlsx")
            return
        raw_out = out_var.get().strip()
        if not raw_out:
            messagebox.showerror(
                APP_NAME, "Укажите, куда сохранить CSV (папку или файл)")
            return
        out_path = Path(raw_out)

        # один акт + явно указанный .csv → сохраняем под этим именем;
        # иначе out_path — папка, в неё кладём файлы с авто-именами
        single_file = len(files) == 1 and out_path.suffix.lower() == ".csv"
        if single_file:
            jobs = [(files[0], out_path)]
        else:
            try:
                out_path.mkdir(parents=True, exist_ok=True)
            except OSError as e:
                fail_msg(e)
                return
            used: set[str] = set()
            jobs = []
            for f in files:
                name = out_name_for(f)
                key = name.lower()
                if key in used:  # два акта с одинаковым именем/номером
                    stem, dot, ext = name.partition(".")
                    n = 2
                    while f"{stem}_{n}.{ext}" .lower() in used:
                        n += 1
                    name = f"{stem}_{n}.{ext}"
                used.add(name.lower())
                jobs.append((f, out_path / name))

        if len(jobs) == 1:
            src, out = jobs[0]
            try:
                n, warns = convert(src, out)
            except Exception as e:
                fail_msg(e, src)
                return
            log_set(
                f"Готово ✔\n\n"
                f"Вход:  {src}\n"
                f"Выход: {out} ({out.stat().st_size} байт)\n\n"
                f"КИЗ перенесено: {n}\n"
                + ("".join(f"\n⚠ {w}\n" for w in warns) if warns else "")
                + f"\nКодировка: UTF-8 с BOM, разделитель: запятая\n"
                f"Формат: <№>,<артикул продавца>,,<кол-во>,796,,КИЗ,<коды…>\n"
                f"(одна строка на артикул)\n\n"
                f"Загрузка: ЛК ЧЗ → ЭДО Лайт → Создать УПД →\n"
                f"Товары → Загрузить из csv",
                "#8a6d00" if warns else "#0a6b2d",
            )
            result_lbl.configure(
                text=f"Создано: {out}" + (" (есть пропуски)" if warns else ""),
                foreground="#8a6d00" if warns else "#0a6b2d")
            return

        # --- массовая конвертация ---
        log_set(f"Конвертация {len(jobs)} файлов…\n")
        root.update_idletasks()
        res = convert_many(jobs)
        lines = []
        any_warn = False
        for src, out, n, warns in res["ok"]:
            lines.append(f"✔ {src.name} → {out.name}  ({n} КИЗ)")
            for w in warns:
                any_warn = True
                first = w.split("\n")[0]
                lines.append(f"   ⚠ {first}")
        for src, err in res["failed"]:
            log_error(ValueError(err))  # traceback уже потерян — пишем текст
            lines.append(f"✖ {src.name}: {err}")
        color = "#8a6d00" if (res["failed"] or any_warn) else "#0a6b2d"
        log_set("\n".join(lines) +
                f"\n\nИтого: {len(res['ok'])} из {len(jobs)} успешно."
                + (f"\nОшибки — в error.log ({log_dir()})."
                   if res["failed"] else ""),
                color)
        result_lbl.configure(
            text=f"Готово: {len(res['ok'])} из {len(jobs)}"
                 + (" (есть пропуски)" if any_warn else ""),
            foreground=color)
        if res["failed"]:
            messagebox.showwarning(
                APP_NAME,
                f"Сконвертировано {len(res['ok'])} из {len(jobs)}.\n"
                f"Ошибки по {len(res['failed'])} файл(ам) — "
                f"см. журнал и error.log.")

    btn_convert = ttk.Button(frm, text="Сконвертировать", command=do_convert)
    btn_convert.grid(row=4, column=1, sticky="we", **pad)

    log.grid(row=5, column=0, columnspan=2, sticky="nsw", padx=(10, 0),
             pady=(0, 10))
    scroll.grid(row=5, column=2, sticky="ns", padx=(0, 10), pady=(0, 10))
    result_lbl = ttk.Label(frm, text="", foreground="#555")
    result_lbl.grid(row=6, column=0, columnspan=3, sticky="w", padx=10,
                    pady=(0, 6))

    # --- drag & drop (windnd, опционально) ---
    def on_drop(raw_paths) -> None:
        paths = []
        for b in raw_paths:
            if isinstance(b, bytes):
                for enc in ("utf-8", "mbcs", "latin-1"):
                    try:
                        b = b.decode(enc)
                        break
                    except UnicodeDecodeError:
                        continue
            paths.append(str(b))
        add_paths(paths)

    try:
        import windnd
        windnd.hook_dropfiles(root.winfo_id(), on_drop)
    except Exception:
        pass  # без windnd работают кнопки выбора

    # --- фоновая проверка обновлений (тихо, при настроенном UPDATE_URL) ---
    if UPDATE_URL:
        def bg_update() -> None:
            data = check_update()
            if data:
                def show() -> None:
                    messagebox.showinfo(
                        APP_NAME,
                        f"Доступна новая версия {data.get('version')}!\n"
                        f"{data.get('url', '')}")
                root.after(0, show)
        threading.Thread(target=bg_update, daemon=True).start()

    log_set("Добавьте файлы актов и нажмите «Сконвертировать».\n"
            "Поддерживаются несколько файлов, целая папка и "
            "перетаскивание в окно.", "#555")
    root.mainloop()


def default_out(src: Path) -> str:
    m = re.search(r"(\d{5,})", src.stem)
    name = f"chz_upd_{m.group(1)}.csv" if m else src.with_suffix(".csv").name
    return str(src.with_name(name))


def main() -> None:
    # режим без GUI: python app.py <in.xlsx> [out.csv] | <папка>
    if len(sys.argv) > 1:
        # в windowed-.exe stdout может быть None — перенаправляем безопасно
        if sys.stdout is not None and hasattr(sys.stdout, "buffer"):
            sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8")
        try:
            src = Path(sys.argv[1])
            if len(sys.argv) > 2:
                jobs = [(src, Path(sys.argv[2]))] if src.is_file() else \
                    [(f, Path(sys.argv[2]) / out_name_for(f))
                     for f in collect_xlsx([src])]
            elif src.is_dir():
                jobs = [(f, f.with_name(out_name_for(f)))
                        for f in collect_xlsx([src])]
            else:
                jobs = [(src, Path(default_out(src)))]
            res = convert_many(jobs)
            for s, o, n, warns in res["ok"]:
                print(f"OK: {n} КИЗ -> {o}")
                for w in warns:
                    print(f"WARNING: {s.name}: {w.splitlines()[0]}",
                          file=sys.stderr)
            for s, err in res["failed"]:
                log_error(ValueError(err))
                print(f"FAIL: {s}: {err}", file=sys.stderr)
            sys.exit(1 if res["failed"] else 0)
        except Exception as e:
            log_error(e)
            print(f"ОШИБКА: {e}", file=sys.stderr)
            print(f"Подробности: {log_dir() / 'error.log'}", file=sys.stderr)
            sys.exit(1)
    build_gui()


if __name__ == "__main__":
    main()
