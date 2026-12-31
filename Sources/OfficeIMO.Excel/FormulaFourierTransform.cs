namespace OfficeIMO.Excel {
    /// <summary>The strength of each frequency in a series of any length.</summary>
    internal static class FormulaFourierTransform {
        /// <summary>The squared size of the transform for 0 to half the length of the series, where the constant part is left out.</summary>
        internal static double[] Power(double[] values) {
            // Bluestein's method: a transform of any length is a convolution, which transforms of a power of two calculate.
            int count = values.Length, size = 1;
            while (size < 2 * count) size *= 2;
            double[] chirpReal = new double[count], chirpImaginary = new double[count];
            double[] real = new double[size], imaginary = new double[size], filterReal = new double[size], filterImaginary = new double[size];
            for (int index = 0; index < count; index++) {
                double angle = Math.PI * ((long)index * index % (2L * count)) / count;
                chirpReal[index] = Math.Cos(angle);
                chirpImaginary[index] = Math.Sin(angle);
                real[index] = values[index] * chirpReal[index];
                imaginary[index] = -values[index] * chirpImaginary[index];
                filterReal[index] = filterReal[(size - index) % size] = chirpReal[index];
                filterImaginary[index] = filterImaginary[(size - index) % size] = chirpImaginary[index];
            }
            Transform(real, imaginary);
            Transform(filterReal, filterImaginary);
            for (int index = 0; index < size; index++) {
                double product = real[index] * filterReal[index] - imaginary[index] * filterImaginary[index];
                // The conjugate turns the forward transform below into the inverse one.
                imaginary[index] = -(real[index] * filterImaginary[index] + imaginary[index] * filterReal[index]);
                real[index] = product;
            }
            Transform(real, imaginary);
            var power = new double[count / 2 + 1];
            // The chirp the result is still multiplied by has the size one.
            for (int index = 1; index < power.Length; index++)
                power[index] = (real[index] * real[index] + imaginary[index] * imaginary[index]) / ((double)size * size);
            return power;
        }

        /// <summary>Transforms a series whose length is a power of two in place.</summary>
        private static void Transform(double[] real, double[] imaginary) {
            int size = real.Length;
            for (int index = 1, reversed = 0; index < size; index++) {
                int bit = size >> 1;
                for (; (reversed & bit) != 0; bit >>= 1) reversed ^= bit;
                reversed ^= bit;
                if (index >= reversed) continue;
                (real[index], real[reversed]) = (real[reversed], real[index]);
                (imaginary[index], imaginary[reversed]) = (imaginary[reversed], imaginary[index]);
            }
            for (int half = 1; half < size; half *= 2) {
                for (int step = 0; step < half; step++) {
                    double angle = -Math.PI * step / half, cosine = Math.Cos(angle), sine = Math.Sin(angle);
                    for (int first = step; first < size; first += 2 * half) {
                        int second = first + half;
                        double partReal = real[second] * cosine - imaginary[second] * sine, partImaginary = real[second] * sine + imaginary[second] * cosine;
                        real[second] = real[first] - partReal;
                        imaginary[second] = imaginary[first] - partImaginary;
                        real[first] += partReal;
                        imaginary[first] += partImaginary;
                    }
                }
            }
        }
    }
}
