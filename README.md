# MonoMass - Macros for Mass Spectrometrists
Macros for Mass Spectrometry Scientists 
These tools are currently limited to common elements seen in Pharmaceutical drug development, but will be expanded. 

Must have macro enabled excel document. 
To use open Excel and press Function + F11, copy the content of the text folder and paste, then close. 

MomoMass("chemical formula") outputs the mono isotopic mass when given a molecules chemical formula. 
FormulaAbundance("chemical formula",n) where n is mass above the monoisotopic mass i.e. 0, 1, 2 etc. outputs the % abundance for that molecule at the given mass. 
FormulaRelativeAbundance("chemical formula",n) where n is mass above the monoisotopic mass i.e. 0, 1, 2 etc. outputs the % abundance for that molecule at the given mass, normalised to 100% for the most abundant mass.
MolWeight("chemical formula") outputs the molecular weight when given a molecules chemical formula. 
