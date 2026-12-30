"""Chapter 9 in MAIN. Keep each symbol in its original run and source order."""
import re

PLATES={n:n+1 for n in (781,783,785,789,927)}
ORDER=[n for n in range(760,929) if n not in PLATES.values()]

# Editorial reading key, not a sixth printed figure. Positions refer to the
# nine symbols in M778 in source order. The last four run NW, SE, SW, NE.
ICONS=((6,'偏前、较强'),(2,'较强'),(9,'偏后、较强'),
       (4,'偏前'),(1,'典范音值'),(5,'偏后'),
       (8,'偏前、较弱'),(3,'较弱'),(7,'偏后、较弱'))


def icon_key(item):
    """Reuse the nine WPS characters verbatim, including their font."""
    assert item.key=='M777' and len(item.spans)==13
    for num,label in ICONS:
        piece,=item.spans[num+3]
        assert len(piece.text)==1
        yield num,piece,label


NOTES=(760,772,777,791,803,807,833,851,861,870,893,898,901,909,920,923)
COUNTS={
    766:1,772:10,777:13,778:9,788:3,789:3,795:4,796:6,797:9,798:3,799:5,
    800:2,801:4,802:5,803:11,804:3,805:3,806:3,807:11,808:3,809:1,811:4,
    812:5,813:6,814:9,815:6,816:7,817:9,818:5,823:2,824:5,827:12,828:6,
    829:12,830:6,831:8,832:14,833:7,834:15,836:12,838:6,839:8,842:3,843:8,
    844:1,845:1,846:9,847:4,848:4,849:4,850:8,851:2,853:6,854:4,855:7,
    856:14,857:11,858:4,859:8,860:2,861:4,863:8,864:15,865:9,867:14,
    868:10,869:4,870:1,871:12,872:3,873:1,876:10,877:3,878:8,879:3,880:7,
    881:1,882:4,885:17,886:12,887:10,888:1,889:1,894:5,896:25,897:16,
    898:16,900:16,901:17,902:19,903:11,904:3,905:9,906:4,907:12,908:18,
    909:5,910:9,911:14,917:5,919:15,920:8,921:7,923:3,925:5,926:36,
}

# Editorial prose, abbreviated figure numbers, and ordinary slashes occur
# among the phonetic delimiters. Keep the empty double brackets in §9.14.
PROSE={'[or ‹fricative›]','[laterally]',
       '[of the tongue]','[.1-3]','[for 527 contoids out of 772]','[lenis]'}
BRACKETS=r'\[\[[^\]]+\]\]|\[[^\]]+\]'
SLASHES=r'//[^/]+//|(?<![\w&])/[^/]{1,80}/'
PUA=r'[\ue000-\uf8ff\U000f0000-\U0010fffd]'
SPECIAL={
    777:PUA,778:PUA,
    861:r'≡ [¹²]∕₃',
    896:r'doña',
    897:PUA+r'|qìiq',
    898:'sí'+PUA+r'|podíl|sa’’aal',
    901:r'shū|rén|chéri \([^)]+\)|géiso \([^)]+\)',
    902:r'fariħ',
    903:'fa'+PUA+'{2}aaliiya-h',
    905:'um'+PUA+'aba|'+PUA+'ane'+PUA+'i',
    908:PUA+'o’e',
    911:r'lo’',
    923:PUA,
}


def ranges(n,text):
    parts=[BRACKETS,SLASHES]
    if n in SPECIAL:
        parts.append(SPECIAL[n])
    for m in re.finditer('|'.join(parts),text):
        # The WPS master encodes "cf" as one glyph. Test the reference itself.
        if n==830 and '§ 9.14' in m[0]:
            continue
        if m[0] not in PROSE:
            yield m.span()
