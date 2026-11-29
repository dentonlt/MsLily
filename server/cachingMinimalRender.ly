% MsLily2: minimal render file
% this is called by the MsLily2 server to cache lilypond

\version "2.26"

\paper { 
paper-height = 150 \mm
indent = 0 \mm
oddFooterMarkup =##f
oddHeaderMarkup =##f
bookTitleMarkup = ##f
scoreTitleMarkup = ##f
system-system-spacing.padding = #0
}

\layout { 
line-width = 159\mm %% MsLilyDynamicLineWidth
ragged-right = ##t
}

#(set-global-staff-size 22)
\pointAndClickOff

\score { { \relative c' { 
c1
} } }