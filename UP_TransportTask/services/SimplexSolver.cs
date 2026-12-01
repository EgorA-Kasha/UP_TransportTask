using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace UP_TransportTask.services
{
    public class SimplexSolver
    {
        public static string Solve(double[] c, double[,] A, string[] signs, double[] b, bool isMax)
        {
            int m = A.GetLength(0);
            int n = A.GetLength(1);
            double[] cMod = (double[])c.Clone();
            double[,] aMod = (double[,])A.Clone();
            double[] bMod = (double[])b.Clone();
            string[] sMod = (string[])signs.Clone();

            if (isMax)
                for (int i = 0; i < n; i++) cMod[i] = -cMod[i];

            for (int i = 0; i < m; i++)
            {
                if (bMod[i] < 0)
                {
                    bMod[i] = -bMod[i];
                    for (int j = 0; j < n; j++) aMod[i, j] = -aMod[i, j];
                    if (sMod[i] == "<=") sMod[i] = ">=";
                    else if (sMod[i] == ">=") sMod[i] = "<=";
                }
            }

            int slackCount = 0, artCount = 0;
            for (int i = 0; i < m; i++)
            {
                if (sMod[i] == "<=") slackCount++;
                else if (sMod[i] == ">=") { slackCount++; artCount++; }
                else artCount++;
            }

            int totalVars = n + slackCount + artCount;
            int rows = m + 1;
            int cols = totalVars + 1;
            double[,] tab = new double[rows, cols];

            for (int i = 0; i < m; i++)
            {
                for (int j = 0; j < n; j++) tab[i, j] = aMod[i, j];
                tab[i, cols - 1] = bMod[i];
            }

            int slackIdx = n;
            int artIdx = n + slackCount;

            for (int i = 0; i < m; i++)
            {
                if (sMod[i] == "<=")
                {
                    tab[i, slackIdx] = 1;
                    slackIdx++;
                }
                else if (sMod[i] == ">=")
                {
                    tab[i, slackIdx] = -1;
                    slackIdx++;
                    tab[i, artIdx] = 1;
                    artIdx++;
                }
                else
                {
                    tab[i, artIdx] = 1;
                    artIdx++;
                }
            }

            for (int j = 0; j < n; j++) tab[rows - 1, j] = cMod[j];

            for (int i = 0; i < m; i++)
            {
                if (sMod[i] == ">=" || sMod[i] == "=")
                {
                    for (int j = 0; j < cols; j++) tab[rows - 1, j] -= 1000000 * tab[i, j];
                }
            }

            while (true)
            {
                int pivotCol = -1;
                double minVal = -1e-9;
                for (int j = 0; j < cols - 1; j++)
                {
                    if (tab[rows - 1, j] < minVal)
                    {
                        minVal = tab[rows - 1, j];
                        pivotCol = j;
                    }
                }

                if (pivotCol == -1) break;

                int pivotRow = -1;
                double minRatio = double.MaxValue;
                for (int i = 0; i < m; i++)
                {
                    if (tab[i, pivotCol] > 1e-9)
                    {
                        double ratio = tab[i, cols - 1] / tab[i, pivotCol];
                        if (ratio < minRatio)
                        {
                            minRatio = ratio;
                            pivotRow = i;
                        }
                    }
                }

                if (pivotRow == -1) return "Задача не ограничена";

                double pivotVal = tab[pivotRow, pivotCol];
                for (int j = 0; j < cols; j++) tab[pivotRow, j] /= pivotVal;

                for (int i = 0; i < rows; i++)
                {
                    if (i != pivotRow)
                    {
                        double factor = tab[i, pivotCol];
                        for (int j = 0; j < cols; j++) tab[i, j] -= factor * tab[pivotRow, j];
                    }
                }
            }

            for (int i = 0; i < m; i++)
            {
                for (int j = n + slackCount; j < n + slackCount + artCount; j++)
                {
                    if (Math.Abs(tab[i, j] - 1) < 1e-9)
                    {
                        bool isBasic = true;
                        for (int k = 0; k < m; k++)
                        {
                            if (k != i && Math.Abs(tab[k, j]) > 1e-9) { isBasic = false; break; }
                        }
                        if (isBasic && tab[i, cols - 1] > 1e-9) return "Задача не имеет решения (несовместна)";
                    }
                }
            }

            double[] solution = new double[n];
            for (int j = 0; j < n; j++)
            {
                int row = -1;
                for (int i = 0; i < m; i++)
                {
                    if (Math.Abs(tab[i, j] - 1) < 1e-9)
                    {
                        bool isBasic = true;
                        for (int k = 0; k < m; k++)
                        {
                            if (k != i && Math.Abs(tab[k, j]) > 1e-9) { isBasic = false; break; }
                        }
                        if (isBasic) { row = i; break; }
                    }
                }
                if (row != -1) solution[j] = tab[row, cols - 1];
            }

            double f = 0;
            for (int j = 0; j < n; j++) f += c[j] * solution[j];

            string res = "";
            for (int j = 0; j < n; j++) res += $"x{j + 1} = {Math.Round(solution[j], 4)}; ";
            res += $"F = {Math.Round(f, 4)}";
            return res;
        }
    }
}
