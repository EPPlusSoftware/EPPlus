/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB. 
  This software is licensed under PolyForm Noncommercial License 1.0.0 
  and may only be used for noncommercial purposes 
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  08/12/2026         EPPlus Software AB           EPPlus 9
 *************************************************************************************************/
namespace EPPlus.DrawingRenderer.RenderItems
{
    /// <summary>
    /// A diffuse light of a bevel light rig. The light multiplies the fill color.
    /// </summary>
    internal class BevelLight
    {
        /// <param name="azimuth">Direction towards the light in the plane of the drawing, in degrees clockwise from the positive x axis (y down).</param>
        /// <param name="elevation">Angle above the plane of the drawing, in degrees. 90 is straight towards the viewer.</param>
        /// <param name="r">Intensity of the red channel</param>
        /// <param name="g">Intensity of the green channel</param>
        /// <param name="b">Intensity of the blue channel</param>
        internal BevelLight(double azimuth, double elevation, double r, double g, double b)
        {
            Azimuth = azimuth;
            Elevation = elevation;
            var az = azimuth * Math.PI / 180;
            var el = elevation * Math.PI / 180;
            X = Math.Cos(el) * Math.Cos(az);
            Y = Math.Cos(el) * Math.Sin(az);
            Z = Math.Sin(el);
            R = r;
            G = g;
            B = b;
        }
        internal BevelLight(double azimuth, double elevation, double weight) : this(azimuth, elevation, weight, weight, weight)
        {
        }
        internal double Azimuth { get; }
        internal double Elevation { get; }
        /// <summary>
        /// Unit vector towards the light, x right, y down, z towards the viewer.
        /// </summary>
        internal double X { get; }
        internal double Y { get; }
        internal double Z { get; }
        internal double R { get; }
        internal double G { get; }
        internal double B { get; }
        internal virtual BevelLight Rotate(double degrees)
        {
            return new BevelLight(Azimuth + degrees, Elevation, R, G, B);
        }
    }

    /// <summary>
    /// A specular highlight of a bevel light rig, Intensity * max(0, n . H)^Exponent. The highlight is added to the fill color.
    /// </summary>
    internal class BevelHighlight : BevelLight
    {
        /// <param name="azimuth">Direction of the half vector in the plane of the drawing, in degrees clockwise from the positive x axis (y down).</param>
        /// <param name="elevation">Angle of the half vector above the plane of the drawing, in degrees.</param>
        /// <param name="exponent">The shininess. A high value gives a small, sharp highlight.</param>
        /// <param name="r">Intensity of the red channel</param>
        /// <param name="g">Intensity of the green channel</param>
        /// <param name="b">Intensity of the blue channel</param>
        internal BevelHighlight(double azimuth, double elevation, double exponent, double r, double g, double b) : base(azimuth, elevation, r, g, b)
        {
            Exponent = exponent;
        }
        internal BevelHighlight(double azimuth, double elevation, double exponent, double intensity) : this(azimuth, elevation, exponent, intensity, intensity, intensity)
        {
        }
        internal double Exponent { get; }
        internal override BevelLight Rotate(double degrees)
        {
            return new BevelHighlight(Azimuth + degrees, Elevation, Exponent, R, G, B);
        }
    }

    /// <summary>
    /// The lights used to shade a bevel, fitted against Excel's rendering with an orthographic front camera.
    /// The color of a surface with normal n is fill * (Ambient + sum(Light * max(0, n . L))) + sum(Highlight * max(0, n . H)^Exponent), per channel.
    /// The flat face is also lit, so it is slightly brighter than the fill color, as in Excel (about fill * 1.045 + 0.019 for ThreePt).
    /// </summary>
    internal class BevelLightRig
    {
        internal BevelLightRig(double ambient, BevelLight[] lights, BevelHighlight[] highlights) : this(ambient, ambient, ambient, lights, highlights)
        {
        }
        internal BevelLightRig(double ambientR, double ambientG, double ambientB, BevelLight[] lights, BevelHighlight[] highlights)
        {
            AmbientR = ambientR;
            AmbientG = ambientG;
            AmbientB = ambientB;
            Lights = lights;
            Highlights = highlights;
        }
        internal double AmbientR { get; }
        internal double AmbientG { get; }
        internal double AmbientB { get; }
        internal BevelLight[] Lights { get; }
        internal BevelHighlight[] Highlights { get; }

        /// <summary>
        /// The diffuse multiplier of the flat face (normal towards the viewer) for a channel.
        /// </summary>
        internal double GetFaceDiffuse(int channel)
        {
            var sum = channel == 0 ? AmbientR : (channel == 1 ? AmbientG : AmbientB);
            foreach (var l in Lights) sum += Math.Max(0, l.Z) * (channel == 0 ? l.R : (channel == 1 ? l.G : l.B));
            return sum;
        }

        /// <summary>
        /// The highlight of the flat face (normal towards the viewer) for a channel.
        /// </summary>
        internal double GetFaceHighlight(int channel)
        {
            var sum = 0D;
            foreach (var h in Highlights) sum += Math.Pow(Math.Max(0, h.Z), h.Exponent) * (channel == 0 ? h.R : (channel == 1 ? h.G : h.B));
            return sum;
        }

        /// <summary>
        /// Rotates the rig around the axis towards the viewer, clockwise.
        /// </summary>
        internal BevelLightRig Rotate(double degrees)
        {
            if (degrees % 360 == 0) return this;
            var lights = new BevelLight[Lights.Length];
            for (int i = 0; i < Lights.Length; i++) lights[i] = Lights[i].Rotate(degrees);
            var highlights = new BevelHighlight[Highlights.Length];
            for (int i = 0; i < Highlights.Length; i++) highlights[i] = (BevelHighlight)Highlights[i].Rotate(degrees);
            return new BevelLightRig(AmbientR, AmbientG, AmbientB, lights, highlights);
        }

        /// <summary>
        /// The rotation of a light rig direction. Excel rotates the whole rig, top is the default.
        /// </summary>
        internal static double GetRotation(RenderLightDirection direction)
        {
            switch (direction)
            {
                case RenderLightDirection.TopRight: return 45;
                case RenderLightDirection.Right: return 90;
                case RenderLightDirection.BottomRight: return 135;
                case RenderLightDirection.Bottom: return 180;
                case RenderLightDirection.BottomLeft: return 225;
                case RenderLightDirection.Left: return 270;
                case RenderLightDirection.TopLeft: return 315;
                default: return 0;
            }
        }

        /// <summary>
        /// Gets the light rig for a bevel, with the material applied and rotated to the light direction.
        /// </summary>
        internal static BevelLightRig Get(RenderBevelEffect bevel)
        {
            if (!_rigs.TryGetValue(bevel.LightRig, out var rig)) rig = ThreePoint;
            return rig.ApplyMaterial(bevel.Material).Rotate(GetRotation(bevel.LightDirection) + bevel.LightRotation);
        }

        /// <summary>
        /// Applies a material. The rigs are fitted with the default material, warmMatte.
        /// The other materials are approximated by scaling the diffuse lights, the highlights and the shininess, fitted with the threePt rig.
        /// Clear, translucentPowder (translucent) and legacyWireframe (outline only) are not supported and use warmMatte.
        /// </summary>
        internal BevelLightRig ApplyMaterial(RenderMaterialType material)
        {
            if (!_materials.TryGetValue(material, out var f)) return this;
            double kd = f[0], ka = f[1], ks = f[2], kn = f[3];
            var lights = new BevelLight[Lights.Length];
            for (int i = 0; i < Lights.Length; i++)
            {
                var l = Lights[i];
                lights[i] = new BevelLight(l.Azimuth, l.Elevation, l.R * kd, l.G * kd, l.B * kd);
            }
            var highlights = new BevelHighlight[Highlights.Length];
            for (int i = 0; i < Highlights.Length; i++)
            {
                var h = Highlights[i];
                highlights[i] = new BevelHighlight(h.Azimuth, h.Elevation, h.Exponent * kn, h.R * ks, h.G * ks, h.B * ks);
            }
            return new BevelLightRig(AmbientR * kd + ka, AmbientG * kd + ka, AmbientB * kd + ka, lights, highlights);
        }

        /// <summary>
        /// Material factors relative to warmMatte: diffuse scale, ambient offset, highlight scale, shininess scale. 
        /// The comment is the rms error against Excel with the threePt rig (0-1 color range).
        /// </summary>
        private static readonly Dictionary<RenderMaterialType, double[]> _materials = new Dictionary<RenderMaterialType, double[]>()
        {
            { RenderMaterialType.DkEdge, new[] { 1.143, -0.188, 1.642, 1.406 } },       //0.046
            { RenderMaterialType.Flat, new[] { 0.075, 0.909, 1.960, 3.680 } },          //0.031
            { RenderMaterialType.LegacyMatte, new[] { 1.007, -0.021, 0.105, 0.533 } },  //0.010
            { RenderMaterialType.LegacyMetal, new[] { 0.828, -0.101, 1.492, 1.313 } },  //0.032
            { RenderMaterialType.LegacyPlastic, new[] { 1.298, -0.211, 3.418, 1.334 } },//0.041
            { RenderMaterialType.Matte, new[] { 1.008, -0.023, 0.109, 0.512 } },        //0.011
            { RenderMaterialType.Metal, new[] { 0.716, 0.237, 3.442, 1.187 } },         //0.032
            { RenderMaterialType.Plastic, new[] { 0.945, 0.024, 1.831, 1.159 } },       //0.017
            { RenderMaterialType.Powder, new[] { 0.390, 0.244, 1.611, 0.050 } },        //0.087, rough approximation
            { RenderMaterialType.SoftEdge, new[] { 0.846, 0.127, 1.522, 1.331 } },      //0.034
            { RenderMaterialType.Softmetal, new[] { 0.987, 0.022, 2.310, 1.023 } },     //0.019
        };

        /// <summary>
        /// Excel's "threePt" light rig with the default material. Fitted on circle bevels in all directions (rms 0.013).
        /// A key light from the upper left, a fill light from below and three highlights, one of them a broad, grazing light from below.
        /// </summary>
        internal static BevelLightRig ThreePoint { get; } = new BevelLightRig(0.056,
            new[]
            {
                new BevelLight(248.90, 45.04, 1.067),
                new BevelLight(78.21, 27.44, 0.483)
            },
            new[]
            {
                new BevelHighlight(248.61, 66.79, 30.44, 0.339),
                new BevelHighlight(75.56, 57.57, 30.20, 0.138),
                new BevelHighlight(119.51, -43.10, 1.562, 1.263)
            });

        /// <summary>
        /// The preset rigs, fitted per channel against Excel with the default material. The comment is the rms error (0-1 color range).
        /// </summary>
        private static readonly Dictionary<RenderLightRigType, BevelLightRig> _rigs = new Dictionary<RenderLightRigType, BevelLightRig>()
        {
            { RenderLightRigType.ThreePt, ThreePoint },
            { RenderLightRigType.Balanced, new BevelLightRig(0.158, 0.157, 0.148, new[] { new BevelLight(290.554, 1.518, 0.937, 0.95, 0.967), new BevelLight(128.824, 48.615, 0.984, 1.002, 1.018) }, new[] { new BevelHighlight(289.828, 45.629, 22.171, 0.279, 0.28, 0.281), new BevelHighlight(127.69, 68.283, 30.194, 0.309, 0.308, 0.313), new BevelHighlight(5.286, -33.064, 1.29, 0.352, 0.44, 0.558) }) }, //rms 0.006
            { RenderLightRigType.BrightRoom, new BevelLightRig(0.886, 0.901, 0.92, new[] { new BevelLight(185.928, -0.806, 1.437, 1.408, 1.365), new BevelLight(67.043, 0, 0.587, 0.567, 0.509) }, new[] { new BevelHighlight(318.234, 82.912, 26.429, 0.032, 0.05, 0.058), new BevelHighlight(104.417, 61.565, 30.611, 0.263, 0.251, 0.24), new BevelHighlight(332.614, -1.382, 1.24, 0.275, 0.442, 0.627) }) }, //rms 0.007
            { RenderLightRigType.Chilly, new BevelLightRig(0.224, 0.245, 0.271, new[] { new BevelLight(277.802, 62.248, 0.225, 0.233, 0.218), new BevelLight(135.248, 21.233, 0.865, 0.887, 1.013) }, new[] { new BevelHighlight(286.063, 26.688, 6.446, 0.07, 0.109, 0.161), new BevelHighlight(142.9, 41.836, 2.209, 0.181, 0.258, 0.368), new BevelHighlight(330.177, 35.886, 7.308, 0.142, 0.199, 0.27) }) }, //rms 0.006
            { RenderLightRigType.Contrasting, new BevelLightRig(0.739, 0.842, 0.884, new[] { new BevelLight(337.927, 22.338, 0.264, 0.16, 0.112), new BevelLight(201.703, 21.961, 0.264, 0.16, 0.112) }, new[] { new BevelHighlight(359.336, 44.99, 22.986, 0.271, 0.269, 0.274), new BevelHighlight(180.674, 44.743, 22.865, 0.272, 0.27, 0.275), new BevelHighlight(90.131, 24.16, 1.831, 0.074, 0.073, 0.075) }) }, //rms 0.006
            { RenderLightRigType.Flat, new BevelLightRig(-1, -0.364, 0.089, new[] { new BevelLight(318.146, 18.68, 2.166, 1.473, 0.985), new BevelLight(183.779, 31.343, 2.114, 1.444, 0.957) }, new[] { new BevelHighlight(356.098, 26.789, 13.478, 0.455, 0.54, 0.549), new BevelHighlight(138.76, 50.39, 22.45, 1.016, 0.993, 0.989), new BevelHighlight(64.096, 17.355, 2.027, 0.655, 0.733, 0.715) }) }, //rms 0.017
            { RenderLightRigType.Flood, new BevelLightRig(0.08, 0.098, 0.119, new[] { new BevelLight(134.547, 10.119, 1.07, 1.056, 1.025), new BevelLight(280.456, 26.052, 0.652, 0.585, 0.546) }, new[] { new BevelHighlight(141.786, 51.76, 26.338, 0.328, 0.334, 0.367), new BevelHighlight(193.435, 48.678, 23.636, 0.294, 0.265, 0.483), new BevelHighlight(195.328, 21.589, 1.437, 0.398, 0.664, 0.973) }) }, //rms 0.013
            { RenderLightRigType.Freezing, new BevelLightRig(0.038, 0.033, 0.057, new[] { new BevelLight(213.033, 64.972, 0.313, 0.405, 0.406), new BevelLight(137.463, 17.414, 1.121, 1.152, 1.494) }, new[] { new BevelHighlight(349.148, 39.56, 21.341, 0.249, 0.297, 0.324), new BevelHighlight(138.876, 48.719, 21.294, 0.149, 0.167, 0.157), new BevelHighlight(349.853, -9.958, 1, 0.289, 0.584, 0.965) }) }, //rms 0.007
            { RenderLightRigType.Glow, new BevelLightRig(0.986, 0.991, 0.99, new[] { new BevelLight(179.981, -0.194, 1.002, 1.005, 1.024), new BevelLight(0.974, 0, 0.683, 0.686, 0.695) }, new[] { new BevelHighlight(180.07, 43.721, 22.263, 0.276, 0.287, 0.024), new BevelHighlight(0.41, 44.489, 22.471, 0.194, 0.194, 0.14), new BevelHighlight(311.323, 27.617, 5.308, 0.011, 0.014, 0.02) }) }, //rms 0.004
            { RenderLightRigType.Harsh, new BevelLightRig(0.27, 0.277, 0.28, new[] { new BevelLight(134.879, 16.913, 0.879, 0.881, 0.875), new BevelLight(218.897, 17.99, 0.879, 0.883, 0.876) }, new[] { new BevelHighlight(134.956, 53.247, 24.895, 0.246, 0.25, 0.273), new BevelHighlight(3.324, 79.331, 25.586, 0.014, 0.021, 0.026), new BevelHighlight(219.081, 54.078, 24.961, 0.248, 0.25, 0.274) }) }, //rms 0.004
            { RenderLightRigType.LegacyFlat1, new BevelLightRig(0.604, 0.613, 0.583, new[] { new BevelLight(88.007, 77.194, 0.17, 0.169, 0.175), new BevelLight(264.192, 87.144, 0.485, 0.52, 0.7) }, new[] { new BevelHighlight(113.259, 34.523, 34.394, 0, 0.001, 0.003), new BevelHighlight(116.636, 89.751, 34.716, 0.172, 0.162, 0.449), new BevelHighlight(247.196, 88.173, 1.562, 0.066, 0.088, 0) }) }, //rms 0.002
            { RenderLightRigType.LegacyFlat2, new BevelLightRig(0.462, 0.464, 0.466, new[] { new BevelLight(228.459, 10.124, 0.409, 0.415, 0.418), new BevelLight(297.743, 52.145, 0.227, 0.219, 0.213) }, new[] { new BevelHighlight(226.145, 48.537, 25.598, 0.156, 0.156, 0.156), new BevelHighlight(38.313, 8.699, 1.525, 0.093, 0.155, 0.231), new BevelHighlight(315.137, -6.747, 1.368, 0.038, 0.068, 0.106) }) }, //rms 0.004
            { RenderLightRigType.LegacyFlat3, new BevelLightRig(0.576, 0.585, 0.593, new[] { new BevelLight(179.863, 13.193, 0.288, 0.279, 0.274), new BevelLight(359.928, -9.763, 0.262, 0.283, 0.295) }, new[] { new BevelHighlight(180.137, 50.211, 25.719, 0.16, 0.158, 0.161), new BevelHighlight(358.836, 15.222, 1, 0.015, 0.014, 0.011), new BevelHighlight(178.174, 77.942, 1, 0.033, 0.053, 0.074) }) }, //rms 0.003
            { RenderLightRigType.LegacyFlat4, new BevelLightRig(0.475, 0.478, 0.481, new[] { new BevelLight(129.96, 8.124, 0.402, 0.406, 0.406), new BevelLight(52.909, 54.8, 0.242, 0.234, 0.228) }, new[] { new BevelHighlight(134.68, 47.487, 26.086, 0.159, 0.159, 0.16), new BevelHighlight(54.659, -12.3, 1.173, 0.027, 0.049, 0.078), new BevelHighlight(325.147, -4.084, 1.204, 0.091, 0.153, 0.227) }) }, //rms 0.004
            { RenderLightRigType.LegacyHarsh1, new BevelLightRig(0.029, 0.044, 0.043, new[] { new BevelLight(323.728, 77.094, 0.442, 0.444, 0.447), new BevelLight(142.495, 79.858, 0.604, 0.6, 0.594) }, new[] { new BevelHighlight(169.644, 89.657, 500, 0.006, 0.011, 0), new BevelHighlight(109.615, 89.77, 31.295, 0.232, 0.222, 0.228), new BevelHighlight(103.675, -62.472, 1, 0.034, 0, 0) }) }, //rms 0.002
            { RenderLightRigType.LegacyHarsh2, new BevelLightRig(0.048, 0.052, 0.056, new[] { new BevelLight(224.993, 7.828, 0.789, 0.793, 0.792), new BevelLight(359.929, 11.192, 0.218, 0.217, 0.215) }, new[] { new BevelHighlight(213.493, 48.367, 30.517, 0.126, 0.125, 0.124), new BevelHighlight(70.143, 83.719, 52.469, 0.002, 0, 0.006), new BevelHighlight(234.591, 48.795, 29.38, 0.145, 0.144, 0.147) }) }, //rms 0.002
            { RenderLightRigType.LegacyHarsh3, new BevelLightRig(0.052, 0.046, 0.053, new[] { new BevelLight(0.049, 12.579, 0.211, 0.221, 0.216), new BevelLight(179.977, 11.153, 0.788, 0.798, 0.794) }, new[] { new BevelHighlight(345.318, 41.491, 500, 0.002, 0.003, 0.002), new BevelHighlight(190.066, 50.113, 30.216, 0.136, 0.138, 0.138), new BevelHighlight(169.357, 49.662, 30.763, 0.129, 0.131, 0.129) }) }, //rms 0.002
            { RenderLightRigType.LegacyHarsh4, new BevelLightRig(0.048, 0.052, 0.055, new[] { new BevelLight(0.045, 11.186, 0.217, 0.217, 0.216), new BevelLight(135.089, 7.761, 0.787, 0.791, 0.791) }, new[] { new BevelHighlight(304.958, 85.152, 61.022, 0.002, 0, 0.007), new BevelHighlight(144.541, 48.268, 29.492, 0.144, 0.143, 0.145), new BevelHighlight(123.567, 48.11, 29.739, 0.125, 0.125, 0.124) }) }, //rms 0.002
            { RenderLightRigType.LegacyNormal1, new BevelLightRig(0.31, 0.326, 0.31, new[] { new BevelLight(271.435, 78.641, 0.35, 0.386, 0.366), new BevelLight(93.779, 80.157, 0.525, 0.478, 0.52) }, new[] { new BevelHighlight(228.942, 21.251, 2.199, 0.007, 0, 0.012), new BevelHighlight(105.314, 89.778, 33.499, 0.205, 0.205, 0.208), new BevelHighlight(318.586, -1.746, 1.044, 0.006, 0, 0.014) }) }, //rms 0.002
            { RenderLightRigType.LegacyNormal2, new BevelLightRig(0.211, 0.218, 0.22, new[] { new BevelLight(42.404, 10.268, 0.187, 0.179, 0.179), new BevelLight(322.4, 50.603, 0.125, 0.131, 0.129) }, new[] { new BevelHighlight(225.412, 48.902, 24.544, 0.184, 0.182, 0.182), new BevelHighlight(314.595, -5.165, 1.242, 0.035, 0.053, 0.079), new BevelHighlight(225.67, 10.251, 1, 0.197, 0.321, 0.47) }) }, //rms 0.003
            { RenderLightRigType.LegacyNormal3, new BevelLightRig(0.333, 0.327, 0.33, new[] { new BevelLight(2.183, 12.982, 0.054, 0.033, 0.026), new BevelLight(179.924, 10.59, 0.486, 0.475, 0.472) }, new[] { new BevelHighlight(359.658, -13.901, 1.003, 0.044, 0.087, 0.133), new BevelHighlight(180.025, 50.224, 25.231, 0.189, 0.185, 0.187), new BevelHighlight(181.971, 74.88, 1, 0.015, 0.038, 0.057) }) }, //rms 0.003
            { RenderLightRigType.LegacyNormal4, new BevelLightRig(0.213, 0.219, 0.221, new[] { new BevelLight(318.444, 10.477, 0.185, 0.18, 0.18), new BevelLight(134.18, 10.189, 0.636, 0.633, 0.634) }, new[] { new BevelHighlight(37.089, 50.525, 1, 0.038, 0.066, 0.095), new BevelHighlight(134.596, 48.375, 24.316, 0.184, 0.181, 0.182), new BevelHighlight(46.144, -6.599, 1.223, 0.035, 0.052, 0.078) }) }, //rms 0.003
            { RenderLightRigType.Morning, new BevelLightRig(0.246, 0.26, 0.222, new[] { new BevelLight(141.158, 17.05, 1.358, 1.313, 1.266), new BevelLight(346.268, 14.187, 0.423, 0.39, 0.352) }, new[] { new BevelHighlight(131.625, 48.124, 14.393, 0.193, 0.202, 0.256), new BevelHighlight(347.099, 38.07, 15.739, 0.252, 0.235, 0.201), new BevelHighlight(178.718, 56.74, 5.213, 0.082, 0.132, 0.154) }) }, //rms 0.009
            { RenderLightRigType.Soft, new BevelLightRig(0.527, 0.527, 0.525, new[] { new BevelLight(225.136, 35.408, 0.076, 0.083, 0.094), new BevelLight(315.046, 63.948, 0.399, 0.407, 0.416) }, new[] { new BevelHighlight(226.099, 0.315, 1.551, 0.057, 0.087, 0.114), new BevelHighlight(289.403, 66.812, 30.013, 0.233, 0.232, 0.23), new BevelHighlight(314.52, 0.579, 1.306, 0.063, 0.098, 0.136) }) }, //rms 0.003
            { RenderLightRigType.Sunrise, new BevelLightRig(0.035, 0.025, 0.027, new[] { new BevelLight(202.11, 58.346, 0.439, 0.451, 0.361), new BevelLight(135.681, 17.282, 1.399, 1.253, 1.091) }, new[] { new BevelHighlight(319.059, 73.057, 27.724, 0.01, 0.014, 0.019), new BevelHighlight(138.418, 49.032, 23.443, 0.187, 0.18, 0.162), new BevelHighlight(349.209, -9.638, 1, 0.457, 0.657, 0.72) }) }, //rms 0.005
            { RenderLightRigType.Sunset, new BevelLightRig(0.019, -0.005, -0.002, new[] { new BevelLight(145.614, 66.689, 0.486, 0.547, 0.4), new BevelLight(137.076, 17.213, 1.329, 0.668, 0.585) }, new[] { new BevelHighlight(334.945, -9.151, 1, 0.205, 0.285, 0.23), new BevelHighlight(138.367, 48.695, 24.223, 0.191, 0.042, 0.042), new BevelHighlight(313.039, -31.566, 1, 0.037, 0.104, 0.102) }) }, //rms 0.004
            { RenderLightRigType.TwoPt, new BevelLightRig(0.24, 0.257, 0.255, new[] { new BevelLight(283.68, 23.05, 0.293, 0.277, 0.286), new BevelLight(127.706, 47.27, 0.836, 0.818, 0.824) }, new[] { new BevelHighlight(283.327, 55.311, 24.423, 0.079, 0.087, 0.087), new BevelHighlight(127.676, 68.466, 29.797, 0.243, 0.245, 0.247), new BevelHighlight(324.499, 46.374, 14.952, 0.007, 0.011, 0.013) }) }, //rms 0.003
        };
    }

    /// <summary>
    /// The profiles of the bevel presets. 
    /// The height z goes from 0 at the outer edge (u = 0) to where the bevel meets the face (u = 1), in units of the bevel height.
    /// Angle and Circle are exact. The other profiles are sampled from Excel's rendering at u = i / 48 (recovered slopes integrated). 
    /// Near vertical parts can not be measured from the shading, so the end height is below 1 for some profiles and some go below 0, 
    /// only the slopes matter for the shading.
    /// </summary>
    internal static class BevelProfile
    {
        private static readonly Dictionary<RenderBevelType, double[]> _tables = new Dictionary<RenderBevelType, double[]>()
        {
            { RenderBevelType.ArtDeco, new double[] { 0, 0.041, 0.074, 0.102, 0.124, 0.143, 0.16, 0.174, 0.185, 0.195, 0.204, 0.21, 0.216, 0.22, 0.222, 0.246, 0.336, 0.405, 0.455, 0.498, 0.534, 0.565, 0.594, 0.62, 0.643, 0.665, 0.685, 0.703, 0.72, 0.736, 0.75, 0.764, 0.776, 0.788, 0.798, 0.807, 0.816, 0.823, 0.83, 0.836, 0.842, 0.846, 0.85, 0.853, 0.855, 0.857, 0.858, 0.858, 0.858 } },
            { RenderBevelType.Convex, new double[] { 0, 0.012, 0.02, 0.024, 0.025, 0.025, 0.027, 0.03, 0.034, 0.04, 0.046, 0.053, 0.061, 0.07, 0.079, 0.09, 0.102, 0.114, 0.128, 0.143, 0.158, 0.174, 0.191, 0.209, 0.228, 0.248, 0.268, 0.29, 0.312, 0.335, 0.36, 0.385, 0.411, 0.439, 0.468, 0.498, 0.53, 0.565, 0.603, 0.644, 0.691, 0.749, 0.831, 0.899, 0.919, 0.928, 0.932, 0.934, 0.934 } },
            { RenderBevelType.CoolSlant, new double[] { 0, 0.065, 0.126, 0.181, 0.234, 0.285, 0.335, 0.383, 0.431, 0.478, 0.525, 0.571, 0.617, 0.66, 0.698, 0.731, 0.756, 0.777, 0.795, 0.81, 0.823, 0.833, 0.841, 0.848, 0.852, 0.855, 0.856, 0.857, 0.857, 0.857, 0.857, 0.857, 0.857, 0.857, 0.857, 0.857, 0.857, 0.857, 0.857, 0.857, 0.857, 0.857, 0.857, 0.857, 0.857, 0.857, 0.857, 0.857, 0.857 } },
            { RenderBevelType.Cross, new double[] { 0, 0.016, 0.027, 0.032, 0.033, 0.033, 0.033, 0.033, 0.033, 0.033, 0.033, 0.033, 0.033, 0.033, 0.033, 0.033, 0.033, 0.033, 0.033, 0.036, 0.044, 0.057, 0.085, 0.134, 0.177, 0.197, 0.207, 0.213, 0.214, 0.214, 0.214, 0.214, 0.214, 0.214, 0.214, 0.214, 0.214, 0.214, 0.214, 0.214, 0.214, 0.214, 0.214, 0.214, 0.214, 0.214, 0.214, 0.214, 0.214 } },
            { RenderBevelType.Divot, new double[] { 0, 0.096, 0.181, 0.247, 0.306, 0.359, 0.405, 0.447, 0.486, 0.521, 0.553, 0.58, 0.603, 0.624, 0.644, 0.661, 0.677, 0.692, 0.706, 0.718, 0.73, 0.739, 0.748, 0.755, 0.761, 0.766, 0.766, 0.766, 0.766, 0.766, 0.766, 0.766, 0.766, 0.766, 0.766, 0.766, 0.766, 0.766, 0.766, 0.766, 0.787, 0.827, 0.84, 0.848, 0.853, 0.856, 0.858, 0.859, 0.859 } },
            { RenderBevelType.HardEdge, new double[] { 0, 0.112, 0.223, 0.332, 0.442, 0.552, 0.662, 0.77, 0.803, 0.813, 0.818, 0.821, 0.821, 0.821, 0.821, 0.821, 0.821, 0.821, 0.821, 0.821, 0.821, 0.821, 0.821, 0.821, 0.821, 0.821, 0.821, 0.821, 0.821, 0.818, 0.807, 0.767, 0.725, 0.705, 0.688, 0.674, 0.663, 0.653, 0.644, 0.636, 0.63, 0.626, 0.621, 0.618, 0.616, 0.614, 0.613, 0.613, 0.613 } },
            { RenderBevelType.RelaxedInset, new double[] { 0, 0.096, 0.176, 0.241, 0.297, 0.345, 0.388, 0.427, 0.46, 0.492, 0.522, 0.549, 0.573, 0.596, 0.617, 0.637, 0.655, 0.673, 0.689, 0.704, 0.719, 0.732, 0.744, 0.754, 0.738, 0.713, 0.688, 0.663, 0.638, 0.614, 0.589, 0.566, 0.543, 0.523, 0.503, 0.485, 0.468, 0.453, 0.44, 0.43, 0.421, 0.414, 0.408, 0.404, 0.401, 0.399, 0.398, 0.398, 0.398 } },
            { RenderBevelType.Riblet, new double[] { 0, 0.065, 0.123, 0.173, 0.216, 0.256, 0.292, 0.325, 0.357, 0.386, 0.414, 0.44, 0.465, 0.49, 0.514, 0.537, 0.56, 0.582, 0.603, 0.623, 0.643, 0.662, 0.679, 0.694, 0.707, 0.718, 0.727, 0.735, 0.74, 0.744, 0.747, 0.749, 0.75, 0.75, 0.751, 0.751, 0.751, 0.751, 0.751, 0.751, 0.751, 0.751, 0.757, 0.786, 0.819, 0.83, 0.835, 0.836, 0.836 } },
            { RenderBevelType.Slope, new double[] { 0, 0.11, 0.219, 0.329, 0.439, 0.548, 0.639, 0.69, 0.733, 0.764, 0.781, 0.793, 0.802, 0.807, 0.81, 0.812, 0.813, 0.813, 0.813, 0.813, 0.813, 0.813, 0.813, 0.813, 0.813, 0.811, 0.809, 0.805, 0.799, 0.789, 0.775, 0.756, 0.718, 0.673, 0.61, 0.508, 0.398, 0.289, 0.179, 0.069, -0.041, -0.146, -0.206, -0.231, -0.245, -0.255, -0.26, -0.261, -0.261 } },
            { RenderBevelType.SoftRound, new double[] { 0, 0.164, 0.304, 0.408, 0.487, 0.543, 0.576, 0.575, 0.561, 0.535, 0.503, 0.466, 0.429, 0.392, 0.356, 0.322, 0.289, 0.259, 0.23, 0.202, 0.176, 0.152, 0.13, 0.108, 0.088, 0.07, 0.052, 0.036, 0.021, 0.007, -0.005, -0.017, -0.028, -0.037, -0.046, -0.054, -0.061, -0.068, -0.073, -0.078, -0.083, -0.086, -0.089, -0.092, -0.094, -0.095, -0.096, -0.096, -0.096 } },
        };

        internal static double GetHeight(RenderBevelType type, double u)
        {
            u = Math.Max(0, Math.Min(1, u));
            switch (type)
            {
                case RenderBevelType.Angle:
                    return u;
                case RenderBevelType.Circle:
                    var v = 1 - u;
                    return Math.Sqrt(Math.Max(0, 1 - v * v));
                default:
                    var t = _tables[type];
                    var x = u * (t.Length - 1);
                    var i = Math.Min(t.Length - 2, (int)x);
                    return t[i] + (t[i + 1] - t[i]) * (x - i);
            }
        }

        /// <summary>
        /// The slope dz/du of the profile.
        /// </summary>
        internal static double GetSlope(RenderBevelType type, double u)
        {
            const double e = 1e-3;
            double u0 = Math.Max(0, u - e), u1 = Math.Min(1, u + e);
            if (u1 <= u0) return 0;
            return (GetHeight(type, u1) - GetHeight(type, u0)) / (u1 - u0);
        }

        /// <summary>
        /// The number of steps in the distance field. Profiles with sharp details need a finer distance field.
        /// </summary>
        internal static int GetResolution(RenderBevelType type)
        {
            switch (type)
            {
                case RenderBevelType.Angle:
                case RenderBevelType.Circle:
                case RenderBevelType.CoolSlant:
                    return 6;
                case RenderBevelType.Convex:
                case RenderBevelType.RelaxedInset:
                case RenderBevelType.SoftRound:
                    return 10;
                default:
                    return 16;
            }
        }
    }
}