// Univer sheets-ui scroll.render-controller: Shift maps the wheel to X at 3x speed.
// Some mouse drivers already remap Y to X; a trackpad may report both axes.
export function sheetShiftWheelDistance(deltaX: number, deltaY: number): number {
  return (deltaY || deltaX) * 3
}
