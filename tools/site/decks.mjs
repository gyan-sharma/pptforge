/**
 * The example presentations which the website and their pictures show.
 * `slides` describes each slide in a few words, for people who cannot see its picture
 */
export const DECKS = [
	{
		file: 'business-review',
		title: 'Quarterly business review',
		text: 'Cards with sparklines, a stacked chart, a table, a funnel and a timeline. Change the numbers at the top of the script, and every slide follows.',
		tags: ['Charts', 'Table', 'Sparklines from SVG paths', 'Slide master'],
		slides: ['cover with a drawing of rising bars', 'four key numbers with sparklines', 'stacked bar chart of revenue by segment', 'bar chart and table of revenue by region', 'sales funnel drawn with shapes', 'three priorities and a timeline'],
	},
	{
		file: 'pitch-deck',
		title: 'Seed pitch deck',
		text: 'The pitch of a solar startup: an illustrated cover, the steps of the product joined by connectors, market circles, a traction chart and the use of funds.',
		tags: ['Illustration', 'Connectors', 'Doughnut chart', 'Gradients'],
		slides: ['cover with a drawing of apartment buildings with solar panels under a sun', 'the problem in three numbers', 'how it works in three steps', 'market size as nested circles', 'bar chart of recurring revenue', 'the ask, with a doughnut chart and a timeline'],
	},
	{
		file: 'architecture',
		title: 'Architecture review',
		text: 'Diagrams as code: services are cards, and arrows are connectors which stay attached when someone moves a box in PowerPoint.',
		tags: ['Diagram', 'Attached connectors', 'Line chart', 'Tables'],
		slides: ['cover with a drawing of stacked layers', 'system diagram with clients, a gateway, services and data stores', 'request flow in five steps', 'line chart of latency and a table of objectives', 'delivery pipeline with the time of each stage', 'table of risks and next steps'],
	},
	{
		file: 'impact-report',
		title: 'Impact report',
		text: 'An infographic report: progress rings, pictograms and charts are all computed from a few numbers, on top of a landscape drawn with curves.',
		tags: ['Infographic', 'Progress rings', 'Pictograms', 'Stacked chart'],
		slides: ['cover with a drawing of hills, a sun and wind turbines', 'four numbers with progress rings', 'stacked column chart of emissions', 'doughnut chart of the electricity mix', 'water and waste as rows of icons', 'table of goals for 2030'],
	},
	{
		file: 'showcase',
		title: 'Feature tour',
		text: 'Six dark slides about the planets, which use most of what PPTForge can do: gradients, a scatter chart with a trendline, merged cells and curved connectors.',
		tags: ['Dark theme', 'Trendline', 'Merged cells', 'Curved connectors'],
		slides: ['cover with Saturn and its rings', 'the eight planets to scale', 'bar chart and doughnut chart', 'table of the planets', 'diagram of the life of a star', 'scatter chart with a trendline'],
		// These pictures have their own names, as the README shows them too
		images: ['cover', 'shapes', 'charts', 'table', 'connectors', 'trendline'],
	},
]
