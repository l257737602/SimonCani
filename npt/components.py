"""Component recipes for 001 phones.sfd. No PDF paths in the build inputs."""
# Values are (advance, (NameMe suffix, contour index from zero, dx, dy), ...).
# Same orientation for every contour within each recipe, including counters.
RECIPES={
 671:(283,(12300,2,-322,0),(29209,0,8,-2)),
 1683:(802,(25153,0,0,0),(24840,0,103,148),(1768,0,103,0)),
 1734:(423,(21876,0,0,-1),(13600,0,-148,0)),
 1735:(336,(24305,2,0,0),(13600,0,-214,0)),
 1754:(522,(12901,2,-16,0),(22119,0,0,0)),
 1792:(411,(24332,0,0,0),(13600,0,-186,0)),
 1810:(426,(19026,0,0,0),(25732,1,0,0),(13600,0,-163,4)),
 1953:(756,(24245,0,0,0),(11100,2,125,0),(13600,0,121,0)),
 1959:(798,(13600,0,224,0),(24200,0,0,0)),
 2137:(522,(1766,0,128,0),(1766,1,128,0),(24164,0,0,0)),
 2148:(402,(16800,1,-227,36),(25253,1,0,0)),
 2154:(783,(13600,0,7,0),(22162,0,0,0),(24520,1,262,0)),
 2158:(785,(13600,0,6,0),(22855,0,-1,0),(12450,1,472,0)),
 2164:(540,(28283,0,-4,0),(24520,1,-3,0),(13600,0,-114,0)),
 2210:(540,(13600,0,-131,0),(22163,0,-1,0),(24520,1,-1,0)),
 2216:(526,(25177,0,0,0),(24520,1,-22,0),(13600,0,-151,0)),
 2217:(575,(28612,0,0,0),(24520,1,-236,0),(13600,0,-99,0)),
 2272:(561,(29212,0,0,0),(12450,1,-19,0),(29212,2,0,0)),
 2274:(519,(13600,0,-120,0),(22189,0,4,0),(12450,1,218,0))
}
# MAIN §8.11. The final example in the series has its dot ABOVE y.
VOWEL_RECIPES={1476:(463,(22047,0,0,0),(26797,1,103,721))}
def compose(sid,donors):
    width,*pieces=(VOWEL_RECIPES if sid in VOWEL_RECIPES else RECIPES)[sid]
    ops=[]
    for suffix,index,dx,dy in pieces:
        contours=[]
        for op,pts in donors['NameMe.'+str(suffix)][1]:
            if op=='m': contours.append([])
            contours[-1].append((op,pts))
        for op,pts in contours[index]:
            ops.append((op,tuple(a+(dy if j%2 else dx) for j,a in enumerate(pts))))
    return width,ops

# Optional typographic transcription of the placement actually printed.
# Inverted breve above, breve below, lenition, intensity and devoicing.
# This does not declare canIPA phones equivalent to the IPA sequences.
SERIES=[
 ('\u0311','mnɱɳɲŋɴpʈɖcɟɡqɢvszʂʐxɣrʀɾ',
   [1635,774,1646,1658,1664,1669,1670,1636,1725,1726,1734,1735,1743,1746,1747,1758,1065,1067,1791,1792,1786,1430,2084,2085,2088]),
 ('\u032e','btdkfθðl',[1637,775,776,1742,1757,1769,1770,2110]),
 ('\u0323','ts',[377,710]),
 ('\u0329','mnɴɾrʀ',[618,616,1706,2106,2107,615]),
 ('\u030d','ŋ',[836]),
 ('\u0325','mn',[739,1090]),
 ('\u030a','ɲŋ',[1696,1697])]
CONSONANT_FORMS={s:c+mark for mark,letters,ids in SERIES for c,s in zip(letters,ids,strict=True)}
assert len(CONSONANT_FORMS)==len(set(CONSONANT_FORMS.values()))==46
