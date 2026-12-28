<?php

class Xml
{
    public function document(string $path, bool $cleanHtml = false): string
    {
        $path = rtrim($path, '/');
        $relations = $this->relations($path);
        $numbering = $this->loadNumbering($path);
        $listCounters = [];

        $xmlparser = xml_parser_create();
        $xmldata = file_get_contents($path . '/word/document.xml');
        xml_parse_into_struct($xmlparser, $xmldata, $values);
        if (PHP_VERSION_ID < 80000) {
            xml_parser_free($xmlparser);
        }

        $document = '';

        $inP = false;
        $inPpr = false;
        $inNumPr = false;
        $pNumId = '';
        $pIlvl = 0;
        $pStyles = [];
        $pContent = '';

        $inR = false;
        $rBold = false;
        $rItalic = false;
        $rUnderline = false;
        $rColor = '';
        $rText = '';

        $inTbl = false;
        $tblWidth = '100%';
        $tblContent = '';

        $inTc = false;
        $inTcBorders = false;
        $tcSpan = '';
        $tcBorders = [];
        $tcContent = '';

        $imgStyle = '';

        $pageW = 595.3;
        $pageH = 841.9;
        $marTop = 56.7;
        $marRight = 42.5;
        $marBottom = 56.7;
        $marLeft = 85.0;

        foreach ($values as $value) {
            $tag = $value['tag'];
            $type = $value['type'];
            $attrs = $value['attributes'] ?? [];

            // АБЗАЦЫ
            if ($tag === 'W:P') {
                if ($type === 'open') {
                    $inP = true;
                    $pNumId = '';
                    $pIlvl = 0;
                    $pStyles = [];
                    $pContent = '';
                } elseif ($type === 'close') {
                    $inP = false;

                    if ($pNumId !== '' && $pNumId !== '0' && isset($numbering[$pNumId])) {
                        $prefix = $this->nextListNumber($numbering[$pNumId], $pNumId, $pIlvl, $listCounters);
                        if ($prefix !== '') {
                            $pContent = $prefix . ' ' . $pContent;
                        }
                    }

                    $pContent = $this->cleanInlineTags($pContent);

                    $styleAttr = (!$cleanHtml && $pStyles)
                        ? ' style="' . implode('; ', $pStyles) . ';"'
                        : '';
                    $body = ($pContent !== '') ? $pContent : '&nbsp;';
                    $pHtml = '<p' . $styleAttr . '>' . $body . '</p>' . "\n";

                    if ($inTc) {
                        $tcContent .= $pHtml;
                    } else {
                        $document .= $pHtml;
                    }
                }
            }

            if ($inP && $tag === 'W:PPR') {
                $inPpr = ($type === 'open');
            }

            if ($inPpr) {
                if ($tag === 'W:NUMPR') {
                    $inNumPr = ($type === 'open');
                }
                if ($inNumPr) {
                    if ($tag === 'W:ILVL' && isset($attrs['W:VAL'])) {
                        $pIlvl = (int)$attrs['W:VAL'];
                    }
                    if ($tag === 'W:NUMID' && isset($attrs['W:VAL'])) {
                        $pNumId = $attrs['W:VAL'];
                    }
                }
                if (!$cleanHtml) {
                    if ($tag === 'W:JC' && isset($attrs['W:VAL'])) {
                        $align = ($attrs['W:VAL'] === 'both') ? 'justify' : $attrs['W:VAL'];
                        $pStyles[] = 'text-align: ' . $align;
                    }
                    if ($tag === 'W:SZ' && isset($attrs['W:VAL'])) {
                        $sz = round((float)$attrs['W:VAL'] / 2, 1);
                        $pStyles[] = 'font-size: ' . $sz . 'pt';
                    }
                }
            }

            // ТЕКСТ (RUN)
            if ($tag === 'W:R') {
                if ($type === 'open') {
                    $inR = true;
                    $rBold = $rItalic = $rUnderline = false;
                    $rColor = $rText = '';
                } elseif ($type === 'close') {
                    $inR = false;
                    if ($rText !== '') {
                        $formatted = $rText;

                        if (!$cleanHtml && $rColor !== '' && $rColor !== 'auto') {
                            $formatted = '<span style="color: #' . $rColor . ';">' . $formatted . '</span>';
                        }
                        if ($rUnderline) $formatted = '<u>' . $formatted . '</u>';
                        if ($rItalic)    $formatted = '<i>' . $formatted . '</i>';
                        if ($rBold)      $formatted = '<strong>' . $formatted . '</strong>';

                        if ($inP) {
                            $pContent .= $formatted;
                        } else {
                            $document .= $formatted;
                        }
                    }
                }
            }

            if ($inR && !$inPpr) {
                if ($tag === 'W:B' && ($type === 'open' || $type === 'complete')) {
                    $val = $attrs['W:VAL'] ?? 'true';
                    $rBold = ($val !== 'false' && $val !== '0');
                }
                if ($tag === 'W:I' && ($type === 'open' || $type === 'complete')) {
                    $val = $attrs['W:VAL'] ?? 'true';
                    $rItalic = ($val !== 'false' && $val !== '0');
                }
                if ($tag === 'W:U' && ($type === 'open' || $type === 'complete')) {
                    $val = $attrs['W:VAL'] ?? 'single';
                    $rUnderline = ($val !== 'none');
                }
                if ($tag === 'W:COLOR' && isset($attrs['W:VAL'])) {
                    $rColor = $attrs['W:VAL'];
                }
                if ($tag === 'W:T' && isset($value['value'])) {
                    $rText .= htmlspecialchars($value['value'], ENT_QUOTES | ENT_SUBSTITUTE, 'UTF-8');
                }
            }
            // КАРТИНКИ
            if (!$cleanHtml) {
                if ($tag === 'WP:EXTENT' && isset($attrs['CX'], $attrs['CY'])) {
                    $pw = round((float)$attrs['CX'] / 12700, 2);
                    $ph = round((float)$attrs['CY'] / 12700, 2);
                    $imgStyle .= 'width: ' . $pw . 'pt; height: ' . $ph . 'pt; ';
                }
                if ($tag === 'WP:ANCHOR' && $type === 'open' && isset($attrs['BEHINDDOC'])) {
                    if ($attrs['BEHINDDOC'] === '1') {
                        $imgStyle .= 'position: absolute; ';
                    }
                }
            }
            if (($tag === 'A:BLIP' || $tag === 'BLIP') && ($type === 'open' || $type === 'complete')) {
                $embedId = $attrs['R:EMBED'] ?? '';
                if ($embedId && isset($relations[$embedId])) {
                    $src = $path . '/word/' . $relations[$embedId];
                    $styleAttr = (!$cleanHtml && $imgStyle) ? ' style="' . trim($imgStyle) . '"' : '';
                    $imgHtml = '<img src="' . $src . '"' . $styleAttr . '>';

                    if ($inP) {
                        $pContent .= $imgHtml;
                    } else {
                        $document .= $imgHtml;
                    }
                }
                $imgStyle = '';
            }

            // ТАБЛИЦЫ
            if ($tag === 'W:TBL') {
                if ($type === 'open') {
                    $inTbl = true;
                    $tblWidth = '100%';
                    $tblContent = '';
                } elseif ($type === 'close') {
                    $inTbl = false;
                    $tblStyle = $cleanHtml ? '' : ' style="width: ' . $tblWidth . '; border-collapse: collapse;"';
                    $document .= '<table' . $tblStyle . '>' . "\n" . $tblContent . '</table>' . "\n";
                }
            }

            if ($inTbl) {
                if (!$cleanHtml) {
                    if ($tag === 'W:TBLW' && isset($attrs['W:W'])) {
                        $w = round((float)$attrs['W:W'] / 20, 2);
                        $tblWidth = ($w > 0) ? $w . 'pt' : '100%';
                    }
                    if ($tag === 'W:TBLGRID') {
                        $tblContent .= ($type === 'open') ? '<colgroup>' . "\n" : '</colgroup>' . "\n";
                    }
                    if ($tag === 'W:GRIDCOL' && isset($attrs['W:W'])) {
                        $w = round((float)$attrs['W:W'] / 20, 2);
                        $tblContent .= '<col style="width: ' . $w . 'pt;">' . "\n";
                    }
                }

                if ($tag === 'W:TR') {
                    $tblContent .= ($type === 'open') ? '<tr>' . "\n" : '</tr>' . "\n";
                }
                if (!$cleanHtml && $tag === 'W:TRHEIGHT' && isset($attrs['W:VAL'])) {
                    $h = round((float)$attrs['W:VAL'] / 20, 2);
                    $tblContent = preg_replace('/<tr>\n$/', '<tr style="height: ' . $h . 'pt;">' . "\n", $tblContent);
                }

                if ($tag === 'W:TC') {
                    if ($type === 'open') {
                        $inTc = true;
                        $tcSpan = '';
                        $tcBorders = [];
                        $tcContent = '';
                    } elseif ($type === 'close') {
                        $inTc = false;
                        $tdAttrs = $tcSpan ? ' colspan="' . $tcSpan . '"' : '';
                        if (!$cleanHtml && $tcBorders) {
                            $tdAttrs .= ' style="' . implode('; ', $tcBorders) . ';"';
                        }
                        $tblContent .= '<td' . $tdAttrs . '>' . $tcContent . '</td>' . "\n";
                    }
                }

                if ($inTc) {
                    if ($tag === 'W:GRIDSPAN' && isset($attrs['W:VAL'])) {
                        $tcSpan = $attrs['W:VAL'];
                    }
                    if (!$cleanHtml) {
                        if ($tag === 'W:TCBORDERS') {
                            $inTcBorders = ($type === 'open');
                        }
                        if ($inTcBorders && in_array($tag, ['W:TOP', 'W:RIGHT', 'W:BOTTOM', 'W:LEFT'], true)) {
                            if (isset($attrs['W:SZ'])) {
                                $side = strtolower(substr($tag, 2));
                                $bSize = round((float)$attrs['W:SZ'] / 8, 2);
                                $bColor = $attrs['W:COLOR'] ?? '';
                                $colorCss = ($bColor && $bColor !== 'auto') ? ' #' . $bColor : '';
                                $tcBorders[] = 'border-' . $side . ': ' . $bSize . 'pt solid' . $colorCss;
                            }
                        }
                    }
                }
            }

            // ПАРАМЕТРЫ СТРАНИЦЫ
            if ($tag === 'W:PGSZ' && isset($attrs['W:W'], $attrs['W:H'])) {
                $pageW = round((float)$attrs['W:W'] / 20, 2);
                $pageH = round((float)$attrs['W:H'] / 20, 2);
            }
            if ($tag === 'W:PGMAR' && isset($attrs['W:TOP'], $attrs['W:RIGHT'], $attrs['W:BOTTOM'], $attrs['W:LEFT'])) {
                $marTop = round((float)$attrs['W:TOP'] / 20, 2);
                $marRight = round((float)$attrs['W:RIGHT'] / 20, 2);
                $marBottom = round((float)$attrs['W:BOTTOM'] / 20, 2);
                $marLeft = round((float)$attrs['W:LEFT'] / 20, 2);
            }
        }

        return $this->wrapOutput($document, $pageW, $pageH, $marTop, $marRight, $marBottom, $marLeft);
    }

    private function cleanInlineTags(string $html): string
    {
        do {
            $prev = $html;
            $html = str_replace(['</strong><strong>', '</i><i>', '</u><u>'], '', $html);
            $html = preg_replace('/<\/span><span style="([^"]+)">/', '', $html);
        } while ($html !== $prev);

        $html = preg_replace('/<(strong|i|u)>(\s+)<\/\1>/', '$2', $html);
        $html = preg_replace('/<(strong|i|u)>(\s+)/', '$2<$1>', $html);

        return $html;
    }

    private function wrapOutput(string $document, float $w, float $h, float $top, float $right, float $bottom, float $left): string
    {
        $styleTagOpen  = '<' . 'style>';
        $styleTagClose = '</' . 'style>';
        $secTagOpen    = '<' . 'section class="docx">';
        $secTagClose   = '</' . 'section>';

        $css = '.docx-wrapper { background: gray; padding: 30px 30px 0 30px; display: flex; flex-flow: column; align-items: center; } '
             . '.docx-wrapper > section.docx { background: white; box-shadow: 0 0 10px rgba(0, 0, 0, 0.5); margin-bottom: 30px; '
             . 'padding: ' . $top . 'pt ' . $right . 'pt ' . $bottom . 'pt ' . $left . 'pt; width: ' . $w . 'pt; min-height: ' . $h . 'pt; box-sizing: border-box; } '
             . '.docx-wrapper p { margin: 0; } '
             . '@media print { .docx-wrapper { background: none; padding: 0; display: block; } '
             . '.docx-wrapper > section.docx { background: white; box-shadow: none; margin-bottom: 0; } section.docx { page-break-after: always; } }';

        return $styleTagOpen . $css . $styleTagClose
             . '<div class="docx-wrapper">' . $secTagOpen . $document . $secTagClose . '</div>';
    }
    private function relations(string $path): array
    {
        $relations = [];
        $relsFile = $path . '/word/_rels/document.xml.rels';
        if (!file_exists($relsFile)) {
            return $relations;
        }

        $xmlparser = xml_parser_create();
        xml_parse_into_struct($xmlparser, file_get_contents($relsFile), $values);
        if (PHP_VERSION_ID < 80000) {
            xml_parser_free($xmlparser);
        }

        foreach ($values as $value) {
            if ($value['tag'] === 'RELATIONSHIP' && isset($value['attributes']['ID'], $value['attributes']['TARGET'])) {
                $relations[$value['attributes']['ID']] = $value['attributes']['TARGET'];
            }
        }

        return $relations;
    }

    private function loadNumbering(string $path): array
    {
        $file = $path . '/word/numbering.xml';
        if (!file_exists($file)) {
            return [];
        }

        $xmlparser = xml_parser_create();
        xml_parse_into_struct($xmlparser, file_get_contents($file), $values);
        if (PHP_VERSION_ID < 80000) {
            xml_parser_free($xmlparser);
        }

        $abstracts = [];
        $numToAbstract = [];
        $curAbstract = '';
        $curIlvl = 0;
        $curNumId = '';

        foreach ($values as $v) {
            $tag = $v['tag'];
            $type = $v['type'];
            $attrs = $v['attributes'] ?? [];

            if ($tag === 'W:ABSTRACTNUM') {
                $curAbstract = ($type === 'open') ? ($attrs['W:ABSTRACTNUMID'] ?? '') : '';
            }
            if ($curAbstract !== '') {
                if ($tag === 'W:LVL' && isset($attrs['W:ILVL'])) {
                    $curIlvl = (int)$attrs['W:ILVL'];
                    $abstracts[$curAbstract][$curIlvl] = ['start' => 1, 'fmt' => 'decimal', 'text' => '%1.'];
                }
                if ($tag === 'W:START' && isset($attrs['W:VAL'])) {
                    $abstracts[$curAbstract][$curIlvl]['start'] = (int)$attrs['W:VAL'];
                }
                if ($tag === 'W:NUMFMT' && isset($attrs['W:VAL'])) {
                    $abstracts[$curAbstract][$curIlvl]['fmt'] = $attrs['W:VAL'];
                }
                if ($tag === 'W:LVLTEXT' && isset($attrs['W:VAL'])) {
                    $abstracts[$curAbstract][$curIlvl]['text'] = $attrs['W:VAL'];
                }
            }

            if ($tag === 'W:NUM') {
                $curNumId = ($type === 'open') ? ($attrs['W:NUMID'] ?? '') : '';
            }
            if ($curNumId !== '' && $tag === 'W:ABSTRACTNUMID' && isset($attrs['W:VAL'])) {
                $numToAbstract[$curNumId] = $attrs['W:VAL'];
            }
        }

        $result = [];
        foreach ($numToAbstract as $numId => $absId) {
            if (isset($abstracts[$absId])) {
                $result[$numId] = $abstracts[$absId];
            }
        }

        return $result;
    }

    private function nextListNumber(array $levels, string $numId, int $ilvl, array &$counters): string
    {
        if (!isset($levels[$ilvl])) {
            return '';
        }

        if (!isset($counters[$numId][$ilvl])) {
            $counters[$numId][$ilvl] = $levels[$ilvl]['start'];
        } else {
            $counters[$numId][$ilvl]++;
        }

        foreach ($counters[$numId] as $lvl => $val) {
            if ($lvl > $ilvl) {
                unset($counters[$numId][$lvl]);
            }
        }

        $cfg = $levels[$ilvl];
        if ($cfg['fmt'] === 'bullet') {
            return '•';
        }

        $text = $cfg['text'];
        for ($i = 0; $i <= $ilvl; $i++) {
            $numVal = $counters[$numId][$i] ?? ($levels[$i]['start'] ?? 1);
            $fmt = $levels[$i]['fmt'] ?? 'decimal';
            $formattedVal = $this->formatNumValue($numVal, $fmt);
            $text = str_replace('%' . ($i + 1), $formattedVal, $text);
        }

        return $text;
    }

    private function formatNumValue(int $num, string $fmt): string
    {
        if ($fmt === 'lowerLetter') {
            return chr(96 + (($num - 1) % 26) + 1);
        }
        if ($fmt === 'upperLetter') {
            return chr(64 + (($num - 1) % 26) + 1);
        }
        if ($fmt === 'lowerRoman' || $fmt === 'upperRoman') {
            $map = [
                1000 => 'M', 900 => 'CM', 500 => 'D', 400 => 'CD',
                100 => 'C', 90 => 'XC', 50 => 'L', 40 => 'XL',
                10 => 'X', 9 => 'IX', 5 => 'V', 4 => 'IV', 1 => 'I'
            ];
            $res = '';
            foreach ($map as $val => $rom) {
                while ($num >= $val) {
                    $res .= $rom;
                    $num -= $val;
                }
            }
            return ($fmt === 'lowerRoman') ? strtolower($res) : $res;
        }
        return (string)$num;
    }
}
