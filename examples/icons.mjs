/**
 * Icons for the examples, drawn as lines in a square of 24 by 24.
 * `svgPath` turns each of them into a PowerPoint shape, so their color, size and line width can be changed in PowerPoint
 */
export const ICONS = {
	arrow: 'M5 12H19M13 6L19 12L13 18',
	bolt: 'M13 2L4 14H11L10 22L20 9H13Z',
	box: 'M12 2L21 7V17L12 22L3 17V7ZM3 7L12 12L21 7M12 12V22',
	building: 'M4 21V4H14V21M14 9H20V21M2 21H22M7.5 8H10.5M7.5 12H10.5M7.5 16H10.5M17 13V13.5M17 17V17.5',
	calendar: 'M4 5H20V21H4ZM4 10H20M8 3V7M16 3V7',
	chart: 'M5 20V11M12 20V5M19 20V14M2 20H22',
	check: 'M12 2A10 10 0 1 0 12 22A10 10 0 1 0 12 2ZM7.5 12.5L10.5 15.5L16.5 9',
	clock: 'M12 2A10 10 0 1 0 12 22A10 10 0 1 0 12 2ZM12 6V12L16 14.5',
	cloud: 'M7 19A4.5 4.5 0 0 1 6.4 10.1A6 6 0 0 1 18 11A4 4 0 0 1 17.5 19Z',
	code: 'M8 7L3 12L8 17M16 7L21 12L16 17M13.5 4L10.5 20',
	database: 'M4 6A8 3 0 1 0 20 6A8 3 0 1 0 4 6ZM4 6V18A8 3 0 0 0 20 18V6M4 12A8 3 0 0 0 20 12',
	dollar: 'M12 2V22M17 6.5H9.5A3 3 0 0 0 9.5 12.5H14.5A3 3 0 0 1 14.5 18.5H6.5',
	drop: 'M12 2.5C8 8 5.5 11.5 5.5 15A6.5 6.5 0 0 0 18.5 15C18.5 11.5 16 8 12 2.5Z',
	flag: 'M5 22V3M5 4H18L15 8.5L18 13H5',
	globe: 'M12 2A10 10 0 1 0 12 22A10 10 0 1 0 12 2ZM2 12H22M12 2A15 15 0 0 1 12 22M12 2A15 15 0 0 0 12 22',
	heart: 'M12 21C4 15 2 11 2 8A5 5 0 0 1 12 6.5A5 5 0 0 1 22 8C22 11 20 15 12 21Z',
	layers: 'M12 3L21 8L12 13L3 8ZM3 12.5L12 17.5L21 12.5M3 17L12 22L21 17',
	leaf: 'M5 19C5 9 11 4 20 4C20 13 15 19 5 19ZM5 19L13 11',
	lightbulb: 'M9 18H15M10 21H14M8.5 14.5A6 6 0 1 1 15.5 14.5C15 15.2 15 16 15 18H9C9 16 9 15.2 8.5 14.5Z',
	lock: 'M6 11H18V21H6ZM8.5 11V7.5A3.5 3.5 0 0 1 15.5 7.5V11',
	message: 'M4 4H20V16H11L6 20V16H4Z',
	people: 'M9 11A4 4 0 1 0 9 3A4 4 0 1 0 9 11ZM2 21A7 7 0 0 1 16 21M16 3.5A4 4 0 0 1 16 10.5M19 14.5A7 7 0 0 1 22 21',
	phone: 'M7 2H17V22H7ZM11 18.5H13',
	refresh: 'M20 11A8 8 0 0 0 5.5 7M4 3.5V7.5H8M4 13A8 8 0 0 0 18.5 17M20 20.5V16.5H16',
	rocket: 'M12 2C16 5 17.5 9.5 16.5 15H7.5C6.5 9.5 8 5 12 2ZM7.5 13L4 17H8M16.5 13L20 17H16M10 19L12 22L14 19M12 8.2A1.6 1.6 0 1 0 12 11.4A1.6 1.6 0 1 0 12 8.2Z',
	search: 'M11 3A8 8 0 1 0 11 19A8 8 0 1 0 11 3ZM16.8 16.8L21 21',
	server: 'M3 4H21V10H3ZM3 14H21V20H3ZM7 7H7.5M7 17H7.5',
	shield: 'M12 2L20 5V11C20 16 16.5 20 12 22C7.5 20 4 16 4 11V5ZM8.5 12L11 14.5L15.5 9.5',
	sliders: 'M4 6H14M18 6H20M4 12H8M12 12H20M4 18H13M17 18H20M16 4V8M10 10V14M15 16V20',
	star: 'M12 2.5L14.9 8.6L21.5 9.4L16.6 14L17.9 20.6L12 17.3L6.1 20.6L7.4 14L2.5 9.4L9.1 8.6Z',
	sun: 'M12 8A4 4 0 1 0 12 16A4 4 0 1 0 12 8ZM12 2V4.5M12 19.5V22M2 12H4.5M19.5 12H22M4.9 4.9L6.7 6.7M17.3 17.3L19.1 19.1M4.9 19.1L6.7 17.3M17.3 6.7L19.1 4.9',
	target: 'M12 2A10 10 0 1 0 12 22A10 10 0 1 0 12 2ZM12 6A6 6 0 1 0 12 18A6 6 0 1 0 12 6ZM12 10.5A1.5 1.5 0 1 0 12 13.5A1.5 1.5 0 1 0 12 10.5Z',
	trend: 'M3 17L9 10L13 14L21 6M15 6H21V12',
	truck: 'M2 6H14V17H2ZM14 10H19L22 13V17H14M6.5 17A2 2 0 1 0 6.5 21A2 2 0 1 0 6.5 17ZM17.5 17A2 2 0 1 0 17.5 21A2 2 0 1 0 17.5 17Z',
}

/**
 * Add an icon
 * @param target - slide or group
 * @param name - one of `ICONS`
 * @param options - `x`, `y` and `size` in inches, `color`, and the `width` of the line in points
 */
export function addIcon (target, name, { x, y, size = 0.4, color = '1F2937', width = 1.5 }) {
	if (!ICONS[name]) throw new Error(`Unknown icon "${name}". Use one of: ${Object.keys(ICONS).join(', ')}`)
	target.addShape('custGeom', { x, y, w: size, h: size, svgPath: ICONS[name], viewBox: [24, 24], line: { color, width }, decorative: true })
	return target
}
