import './shaped-metrics'
import carlitoRegular from '@genoffice/ui/fonts/Carlito-Regular.ttf?asset'
import carlitoBold from '@genoffice/ui/fonts/Carlito-Bold.ttf?asset'
import carlitoItalic from '@genoffice/ui/fonts/Carlito-Italic.ttf?asset'
import carlitoBoldItalic from '@genoffice/ui/fonts/Carlito-BoldItalic.ttf?asset'
import { setBundledSlidesFonts } from '@genoffice/backend-core/slides-fonts'

setBundledSlidesFonts({
  'Carlito-Regular': carlitoRegular,
  'Carlito-Bold': carlitoBold,
  'Carlito-Italic': carlitoItalic,
  'Carlito-BoldItalic': carlitoBoldItalic,
})

export * from '@genoffice/backend-core/slides-fonts'
