/**
 * `<y11n-chart>` works without a grid: import `y11n-spreadsheet/chart`, which
 * brings the chart alone, and give it its values. It has the same description,
 * table and keyboard access as in the grid.
 *
 * With `pointSelect`, Enter on a point fires `chart-point-select`.
 */
import 'y11n-spreadsheet/chart';

export default function chartElement() {
  const months = ['January', 'February', 'March', 'April', 'May', 'June'];
  const visitors = [1200, 1350, 1280, 1610, 1740, 1900];
  const members = [310, 330, 390, 420, null, 505];

  const chart = document.createElement('y11n-chart');
  chart.style.height = '320px';
  chart.data = {
    categoryName: 'Month',
    categories: months,
    series: [
      { name: 'Visitors', values: visitors, format: { type: 'number', decimals: 0, thousandsSep: true } },
      { name: 'Members', values: members },
    ],
  };
  chart.options = { type: 'line', title: 'Visitors and members' };
  chart.showDescription = true;

  const output = document.createElement('p');
  output.textContent = 'Press Enter on a point.';
  chart.pointSelect = true;
  chart.addEventListener('chart-point-select', (e) => {
    const { point } = (e as CustomEvent<{ series: number; point: number }>).detail;
    output.textContent = `You chose ${months[point]}.`;
  });

  const page = document.createElement('div');
  page.append(chart, output);
  return page;
}
