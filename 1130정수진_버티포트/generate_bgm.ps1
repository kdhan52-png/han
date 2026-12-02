# Generates a clean, melodic 10-second futuristic ambient synth BGM WAV file (44.1kHz, 16-bit stereo)
$outWav = "c:\Users\user\Desktop\AI활용연수3주차\1130정수진_버티포트\chungcheong_uam_bgm_10s.wav"

$sampleRate = 44100
$duration = 10.0
$totalSamples = [int]($sampleRate * $duration)

$code = @"
using System;
using System.IO;

public class BgmSynthesizer {
    public static void Generate(string path) {
        int sampleRate = 44100;
        double duration = 10.0;
        int n = (int)(sampleRate * duration);

        // Chord progression (Cadd9 -> G/B -> Am7 -> Fmaj7 -> Cmaj9) over 10 seconds (2s each)
        double[][] chords = new double[][] {
            new double[] { 261.63, 329.63, 392.00, 587.33 }, // 0-2s: Cadd9
            new double[] { 246.94, 392.00, 493.88, 587.33 }, // 2-4s: G/B
            new double[] { 220.00, 329.63, 392.00, 523.25 }, // 4-6s: Am7
            new double[] { 174.61, 261.63, 329.63, 440.00 }, // 6-8s: Fmaj7
            new double[] { 261.63, 329.63, 392.00, 493.88 }  // 8-10s: Cmaj7
        };

        // Arpeggio notes (16th notes at 120 BPM = 0.25s per eighth note)
        double[] arpNotes = new double[] {
            523.25, 659.25, 783.99, 1046.50,
            493.88, 587.33, 783.99, 987.77,
            440.00, 523.25, 659.25, 880.00,
            349.23, 440.00, 523.25, 698.46,
            523.25, 659.25, 783.99, 987.77
        };

        short[] pcm = new short[n * 2];

        for (int i = 0; i < n; i++) {
            double t = (double)i / sampleRate;
            int chordIdx = Math.Min(4, (int)(t / 2.0));
            double chordLocalT = t - chordIdx * 2.0;

            // Global envelope (fade in 0.5s, fade out last 1.0s)
            double masterEnv = 1.0;
            if (t < 0.5) masterEnv = t / 0.5;
            else if (t > 9.0) masterEnv = Math.Max(0.0, (10.0 - t) / 1.0);

            // Warm Pad (detuned sine/triangle blend)
            double padL = 0, padR = 0;
            double[] c = chords[chordIdx];
            for (int k = 0; k < c.Length; k++) {
                double freq = c[k];
                double env = Math.Min(1.0, chordLocalT / 0.15) * (0.85 + 0.15 * Math.Sin(2 * Math.PI * 1.5 * t));
                padL += Math.Sin(2 * Math.PI * (freq * 0.998) * t) * 0.12 * env;
                padR += Math.Sin(2 * Math.PI * (freq * 1.002) * t) * 0.12 * env;
                // Sub octave warmth
                if (k == 0) {
                    double sub = Math.Sin(2 * Math.PI * (freq * 0.5) * t) * 0.16 * env;
                    padL += sub;
                    padR += sub;
                }
            }

            // Sparkle Arpeggio starting at t=1.5s
            double arpL = 0, arpR = 0;
            if (t >= 1.5 && t < 9.5) {
                double stepDur = 0.25;
                int stepIdx = (int)((t - 1.5) / stepDur);
                double stepT = (t - 1.5) - stepIdx * stepDur;
                int arpBlock = Math.Min(4, (int)(t / 2.0));
                double noteFreq = arpNotes[arpBlock * 4 + (stepIdx % 4)];
                double arpEnv = Math.Exp(-stepT * 10.0) * 0.16;
                double sig = Math.Sin(2 * Math.PI * noteFreq * t) + 0.3 * Math.Sin(2 * Math.PI * (noteFreq * 2.0) * t);
                double pan = (stepIdx % 2 == 0) ? 0.35 : 0.65;
                arpL = sig * arpEnv * (1.0 - pan + 0.2);
                arpR = sig * arpEnv * (pan + 0.2);
            }

            // Hub Arrival Chime at t=5.0s (Sejong Hub Transfer)
            double chime = 0;
            if (t >= 5.0 && t < 7.5) {
                double ct = t - 5.0;
                double cEnv = Math.Exp(-ct * 2.5) * 0.25;
                chime = (Math.Sin(2 * Math.PI * 1046.50 * ct) + 0.5 * Math.Sin(2 * Math.PI * 1567.98 * ct)) * cEnv;
            }

            // Subtle futuristic pulse kick every 0.5s between 2.0s and 9.0s
            double pulse = 0;
            if (t >= 2.0 && t < 9.0) {
                double beatT = (t - 2.0) % 0.5;
                if (beatT < 0.15) {
                    double kFreq = 110.0 * Math.Exp(-beatT * 22.0) + 45.0;
                    pulse = Math.Sin(2 * Math.PI * kFreq * beatT) * Math.Exp(-beatT * 18.0) * 0.22;
                }
            }

            double mixL = Math.Max(-0.95, Math.Min(0.95, (padL + arpL + chime + pulse) * masterEnv));
            double mixR = Math.Max(-0.95, Math.Min(0.95, (padR + arpR + chime + pulse) * masterEnv));

            pcm[i * 2] = (short)(mixL * 32767);
            pcm[i * 2 + 1] = (short)(mixR * 32767);
        }

        using (var fs = new FileStream(path, FileMode.Create))
        using (var bw = new BinaryWriter(fs)) {
            int byteRate = sampleRate * 2 * 2;
            int dataSize = pcm.Length * 2;
            bw.Write(System.Text.Encoding.ASCII.GetBytes("RIFF"));
            bw.Write(36 + dataSize);
            bw.Write(System.Text.Encoding.ASCII.GetBytes("WAVE"));
            bw.Write(System.Text.Encoding.ASCII.GetBytes("fmt "));
            bw.Write(16);
            bw.Write((short)1); // PCM
            bw.Write((short)2); // Stereo
            bw.Write(sampleRate);
            bw.Write(byteRate);
            bw.Write((short)4);
            bw.Write((short)16);
            bw.Write(System.Text.Encoding.ASCII.GetBytes("data"));
            bw.Write(dataSize);
            foreach (short s in pcm) bw.Write(s);
        }
    }
}
"@

Add-Type -TypeDefinition $code
[BgmSynthesizer]::Generate($outWav)
Write-Host "Generated BGM WAV: $outWav"
