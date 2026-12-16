/*
 * Copyright (C) Ascensio System SIA, 2009-2026
 *
 * This program is a free software product. You can redistribute it and/or
 * modify it under the terms of the GNU Affero General Public License (AGPL)
 * version 3 as published by the Free Software Foundation, together with the
 * additional terms provided in the LICENSE file.
 *
 * This program is distributed WITHOUT ANY WARRANTY; without even the implied
 * warranty of MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE. For
 * details, see the GNU AGPL at: https://www.gnu.org/licenses/agpl-3.0.html
 *
 * You can contact Ascensio System SIA by email at info@onlyoffice.com
 * or by postal mail at 20A-6 Ernesta Birznieka-Upisha Street, Riga,
 * LV-1050, Latvia, European Union.
 *
 * The interactive user interfaces in modified versions of the Program
 * are required to display Appropriate Legal Notices in accordance with
 * Section 5 of the GNU AGPL version 3.
 *
 * No trademark rights are granted under this License.
 *
 * All non-code elements of the Product, including illustrations,
 * icon sets, and technical writing content, are licensed under the
 * Creative Commons Attribution-ShareAlike 4.0 International License:
 * https://creativecommons.org/licenses/by-sa/4.0/legalcode
 *
 * This license applies only to such non-code elements and does not
 * modify or replace the licensing terms applicable to the Program's
 * source code, which remains licensed under the GNU Affero General
 * Public License v3.
 *
 * SPDX-License-Identifier: AGPL-3.0-only
 */

"use strict";

(function (window)
{
	const c_oAscSmartArtTypesToNameBinRelationShip = {};
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.AccentedPicture] = "Accented_Picture";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.AccentProcess] = "Accent_Process";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.AlternatingFlow] = "Alternating_Flow";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.AlternatingHexagonList] = "Alternating_Hexagons";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.AlternatingPictureBlocks] = "Alternating_Picture_Blocks";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.AlternatingPictureCircles] = "Alternating_Picture_Circles";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.ArchitectureLayout] = "Architecture_Layout";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.ArrowRibbon] = "Arrow_Ribbon";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.AscendingPictureAccentProcess] = "Ascending_Picture_Accent_Process";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.Balance] = "Balance";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.BasicBendingProcess] = "Basic_Bending_Process";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.BasicBlockList] = "Basic_Block_List";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.BasicChevronProcess] = "Basic_Chevron_Process";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.BasicCycle] = "Basic_Cycle";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.BasicMatrix] = "Basic_Matrix";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.BasicPie] = "Basic_Pie";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.BasicProcess] = "Basic_Process";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.BasicPyramid] = "Basic_Pyramid";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.BasicRadial] = "Basic_Radial";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.BasicTarget] = "Basic_Target";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.BasicTimeline] = "Basic_Timeline";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.BasicVenn] = "Basic_Venn";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.BendingPictureAccentList] = "Bending_Picture_Accent_List";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.BendingPictureBlocks] = "Bending_Picture_Blocks";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.BendingPictureCaption] = "Bending_Picture_Caption";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.BendingPictureCaptionList] = "Bending_Picture_Caption_List";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.BendingPictureSemiTransparentText] = "Bending_Picture_Semi-Transparent_Text";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.BlockCycle] = "Block_Cycle";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.BubblePictureList] = "Bubble_Picture_List";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.CaptionedPictures] = "Captioned_Pictures";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.ChevronAccentProcess] = "Chevron_Accent_Process";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.ChevronList] = "Chevron_List";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.CircleAccentTimeline] = "Circle_Accent_Timeline";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.CircleArrowProcess] = "Circle_Arrow_Process";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.CirclePictureHierarchy] = "Circle_Picture_Hierarchy";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.CircleProcess] = "Circle_Process";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.CircleRelationship] = "Circle_Relationship";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.CircularBendingProcess] = "Circular_Bending_Process";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.CircularPictureCallout] = "Circular_Picture_Callout";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.ClosedChevronProcess] = "Closed_Chevron_Process";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.ContinuousArrowProcess] = "Continuous_Arrow_Process";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.ContinuousBlockProcess] = "Continuous_Block_Process";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.ContinuousCycle] = "Continuous_Cycle";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.ContinuousPictureList] = "Continuous_Picture_List";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.ConvergingArrows] = "Converging_Arrows";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.ConvergingRadial] = "Converging_Radial";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.ConvergingText] = "Converging_Text";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.CounterbalanceArrows] = "Counterbalance_Arrows";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.CycleMatrix] = "Cycle_Matrix";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.DescendingBlockList] = "Descending_Block_List";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.DescendingProcess] = "Descending_Process";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.DetailedProcess] = "Detailed_Process";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.DivergingArrows] = "Diverging_Arrows";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.DivergingRadial] = "Diverging_Radial_";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.Equation] = "Equation";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.FramedTextPicture] = "Framed_Text_Picture";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.Funnel] = "Funnel";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.Gear] = "Gear";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.GridMatrix] = "Grid_Matrix";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.GroupedList] = "Grouped_List";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.HalfCircleOrganizationChart] = "Half_Circle_Organization_Chart";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.HexagonCluster] = "Hexagon_Cluster";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.HexagonRadial] = "Hexagon_Radial";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.Hierarchy] = "Hierarchy";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.HierarchyList] = "Hierarchy_List";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.HorizontalBulletList] = "Horizontal_Bullet_List";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.HorizontalHierarchy] = "Horizontal_Hierarchy";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.HorizontalLabeledHierarchy] = "Horizontal_Labeled_Hierarchy";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.HorizontalMultiLevelHierarchy] = "Horizontal_Multi-Level_Hierarchy";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.HorizontalOrganizationChart] = "Horizontal_Organization_Chart";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.HorizontalPictureList] = "Horizontal_Picture_List";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.IncreasingArrowsProcess] = "Increasing_Arrows_Process";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.IncreasingCircleProcess] = "Increasing_Circle_Process";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.InterconnectedBlockProcess] = "Interconnected_Block_Process";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.InterconnectedRings] = "Interconnected_Rings";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.InvertedPyramid] = "Inverted_Pyramid";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.LabeledHierarchy] = "Labeled_Hierarchy";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.LinearVenn] = "Linear_Venn";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.LinedList] = "Lined_List";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.MultiDirectionalCycle] = "Multidirectional_Cycle";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.NameAndTitleOrganizationChart] = "Name_and_Title_Organization_Chart";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.NestedTarget] = "Nested_Target";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.NonDirectionalCycle] = "Nondirectional_Cycle";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.OpposingArrows] = "Opposing_Arrows";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.OpposingIdeas] = "Opposing_Ideas";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.OrganizationChart] = "Organization_Chart";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.PhasedProcess] = "Phased_Process";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.PictureAccentBlocks] = "Picture_Accent_Blocks";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.PictureAccentList] = "Picture_Accent_List";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.PictureAccentProcess] = "Picture_Accent_Process";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.PictureCaptionList] = "Picture_Caption_List";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.PictureFrame] = "Picture_Frame";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.PictureGrid] = "Picture_Grid";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.PictureLineup] = "Picture_Lineup";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.PictureOrganizationChart] = "Picture_Organization_Chart";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.PictureStrips] = "Picture_Strips";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.PieProcess] = "Pie_Process";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.PlusAndMinus] = "Plus_and_Minus";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.ProcessArrows] = "Process_Arrows";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.ProcessList] = "Process_List";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.PyramidList] = "Pyramid_List";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.RadialCluster] = "Radial_Cluster";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.RadialCycle] = "Radial_Cycle";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.RadialList] = "Radial_List";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.RadialPictureList] = "Radial_Picture_List";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.RadialVenn] = "Radial_Venn";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.RandomToResultProcess] = "Random_to_Result_Process";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.RepeatingBendingProcess] = "Repeating_Bending_Process";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.ReverseList] = "Reverse_List";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.SegmentedCycle] = "Segmented_Cycle";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.SegmentedProcess] = "Segmented_Process";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.SegmentedPyramid] = "Segmented_Pyramid";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.SnapshotPictureList] = "Snapshot_Picture_List";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.SpiralPicture] = "Spiral_Picture";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.SquareAccentList] = "Square_Accent_List";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.StackedList] = "Stacked_List";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.StackedVenn] = "Stacked_Venn";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.StaggeredProcess] = "Staggered_Process";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.StepDownProcess] = "Step_Down_Process";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.StepUpProcess] = "Step_Up_Process";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.SubStepProcess] = "Sub-Step_Process";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.TabbedArc] = "Tabbed_Arc";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.TableHierarchy] = "Table_Hierarchy";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.TableList] = "Table_List";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.TabList] = "Tab_List";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.TargetList] = "Target_List";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.TextCycle] = "Text_Cycle";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.ThemePictureAccent] = "Theme_Picture_Accent";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.ThemePictureAlternatingAccent] = "Theme_Picture_Alternating_Accent";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.ThemePictureGrid] = "Theme_Picture_Grid";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.TitledMatrix] = "Titled_Matrix";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.TitledPictureAccentList] = "Titled_Picture_Accent_List";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.TitledPictureBlocks] = "Titled_Picture_Blocks";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.TitlePictureLineup] = "Title_Picture_Lineup";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.TrapezoidList] = "Trapezoid_List";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.UpwardArrow] = "Upward_Arrow";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.VaryingWidthList] = "Varying_Width_List";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.VerticalAccentList] = "Vertical_Accent_List";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.VerticalArrowList] = "Vertical_Arrow_List";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.VerticalBendingProcess] = "Vertical_Bending_Process";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.VerticalBlockList] = "Vertical_Block_List";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.VerticalBoxList] = "Vertical_Box_List";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.VerticalBracketList] = "Vertical_Bracket_List";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.VerticalBulletList] = "Vertical_Bullet_List";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.VerticalChevronList] = "Vertical_Chevron_List";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.VerticalCircleList] = "Vertical_Circle_List";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.VerticalCurvedList] = "Vertical_Curved_List";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.VerticalEquation] = "Vertical_Equation";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.VerticalPictureAccentList] = "Vertical_Picture_Accent_List";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.VerticalPictureList] = "Vertical_Picture_List";
	c_oAscSmartArtTypesToNameBinRelationShip[Asc.c_oAscSmartArtTypes.VerticalProcess] = "Vertical_Process";

	const hasOwn = Object.prototype.hasOwnProperty;

	function toByteView(arrStream) {
		if (Array.isArray(arrStream)) return arrStream;
		if (ArrayBuffer.isView(arrStream) && arrStream.BYTES_PER_ELEMENT === 1) {
			return new Uint8Array(arrStream.buffer, arrStream.byteOffset, arrStream.byteLength);
		}
		return null;
	}

	function copyBytes(arrBytes, nStart, nLength) {
		if (!Array.isArray(arrBytes)) return new Uint8Array(arrBytes.subarray(nStart, nStart + nLength));
		const oOut = new Uint8Array(nLength);
		for (let i = 0; i < nLength; i++) oOut[i] = arrBytes[nStart + i];
		return oOut;
	}

	function CSmartArtBinCache() {
		this.dataBin = {};
		this.drawingBin = { shifts: {}, bin: undefined };
		this.drawingPromise = null;
		this.dataPromises = {};
		this.drawingNeedBust = false;
		this.dataNeedBust = {};
		this.retryCounter = 0;
	}

	CSmartArtBinCache.prototype.hasSmartArtType = function (nSmartArtType) {
		return (typeof nSmartArtType === 'number' || typeof nSmartArtType === 'string') &&
			hasOwn.call(c_oAscSmartArtTypesToNameBinRelationShip, nSmartArtType);
	};

	CSmartArtBinCache.prototype.getDataBinary = function (nSmartArtType) {
		return (typeof nSmartArtType === 'number' || typeof nSmartArtType === 'string') &&
			hasOwn.call(this.dataBin, nSmartArtType) ? this.dataBin[nSmartArtType] : undefined;
	};

	CSmartArtBinCache.prototype.getDrawingInfo = function (nSmartArtType) {
		if (this.drawingBin.bin && (typeof nSmartArtType === 'number' || typeof nSmartArtType === 'string') &&
			hasOwn.call(this.drawingBin.shifts, nSmartArtType)) {
			return {pos: this.drawingBin.shifts[nSmartArtType], bin: this.drawingBin.bin};
		}
	};

	CSmartArtBinCache.prototype._getRequestUrl = function (sBaseUrl, bBypassCache) {
		const sProtocol = window.location && window.location.protocol;
		if (!bBypassCache || (sProtocol !== 'http:' && sProtocol !== 'https:')) return sBaseUrl;
		const sToken = (++this.retryCounter) + '-' + Date.now() + '-' + Math.floor(Math.random() * 0x100000000).toString(36);
		return sBaseUrl + (sBaseUrl.indexOf('?') === -1 ? '?' : '&') + '_r=' + sToken;
	};

	CSmartArtBinCache.prototype._loadResource = function (sBaseUrl, nDataType, fParse) {
		const oThis = this;
		const bIsData = nDataType !== null;
		const bBypassCache = bIsData ? (hasOwn.call(this.dataNeedBust, nDataType) && this.dataNeedBust[nDataType]) : this.drawingNeedBust;
		let bSettled = false;
		let oPromise;
		oPromise = new Promise(function (resolve, reject) {
			function finish(oError) {
				if (bSettled) return;
				bSettled = true;
				if (bIsData) {
					if (oThis.dataPromises[nDataType] === oPromise) delete oThis.dataPromises[nDataType];
					if (oError) oThis.dataNeedBust[nDataType] = true;
					else delete oThis.dataNeedBust[nDataType];
				} else {
					if (oThis.drawingPromise === oPromise) oThis.drawingPromise = null;
					oThis.drawingNeedBust = Boolean(oError);
				}
				if (oError) reject(oError);
				else resolve();
			}
			try {
				AscCommon.loadFileContent(oThis._getRequestUrl(sBaseUrl, bBypassCache), function (httpRequest) {
					if (!httpRequest || !httpRequest.response) return finish(new Error('Failed to load SmartArt resource'));
					try {
						fParse(AscCommon.initStreamFromResponse(httpRequest));
						finish(null);
					} catch (oErr) {
						finish(oErr || new Error('Failed to parse SmartArt resource'));
					}
				}, 'arraybuffer');
			} catch (oErr) {
				finish(oErr || new Error('Failed to request SmartArt resource'));
			}
		});
		if (!bSettled) {
			if (bIsData) this.dataPromises[nDataType] = oPromise;
			else this.drawingPromise = oPromise;
		}
		return oPromise;
	};

	CSmartArtBinCache.prototype.checkLoadDrawing = function () {
		if (this.drawingBin.bin) return Promise.resolve();
		if (window["NATIVE_EDITOR_ENJINE"]) return Promise.reject(new Error('SmartArt drawings are not preloaded'));
		if (this.drawingPromise) return this.drawingPromise;
		const oThis = this;
		return this._loadResource('../../../../sdkjs/common/SmartArts/SmartArtDrawing/SmartArtDrawings.bin', null, function (arrStream) {
			oThis.initDrawingFromBin(arrStream);
		});
	};

	CSmartArtBinCache.prototype.initDrawingFromBin = function (arrStream) {
		const arrBytes = toByteView(arrStream);
		const nSize = arrBytes ? arrBytes.length : 0;
		if (!arrBytes || nSize < 15) throw new Error('Invalid SmartArt drawings binary');

		const oFileStream = new AscCommon.FileStream(arrBytes, nSize);
		const nTag1 = oFileStream.GetUChar();
		const nLength = oFileStream.GetULong();
		if (nTag1 !== 0 || nLength <= 0 || 5 + nLength + 5 > nSize) throw new Error('Invalid SmartArt drawings header');

		oFileStream.Seek2(5 + nLength);
		const nTag2 = oFileStream.GetUChar();
		const nShiftsLength = oFileStream.GetULong();
		const nEnd = oFileStream.cur + nShiftsLength;
		if (nTag2 !== 1 || nShiftsLength < 5 || nEnd > nSize) throw new Error('Invalid SmartArt drawings shift table');

		const oShifts = {};
		let nParsedCount = 0;
		while (oFileStream.cur + 5 <= nEnd) {
			const nType = oFileStream.GetUChar();
			const nShift = oFileStream.GetULong();
			const nRecOff = 5 + nShift;
			if (nShift + 5 > nLength || arrBytes[nRecOff] !== 0) throw new Error('Invalid SmartArt drawing shift');
			const nRecLen = (arrBytes[nRecOff + 1] | (arrBytes[nRecOff + 2] << 8) | (arrBytes[nRecOff + 3] << 16) | (arrBytes[nRecOff + 4] << 24)) >>> 0;
			if (nShift + 5 + nRecLen > nLength) throw new Error('Invalid SmartArt drawing record length');
			oShifts[nType] = nShift;
			nParsedCount++;
		}
		if (nParsedCount === 0) throw new Error('Empty SmartArt drawings shift table');

		this.drawingBin.bin = copyBytes(arrBytes, 5, nLength);
		this.drawingBin.shifts = oShifts;
	};

	CSmartArtBinCache.prototype.initDataFromBin = function (nSmartArtType, arrStream) {
		if (!this.hasSmartArtType(nSmartArtType)) throw new Error('Unknown SmartArt type');
		const arrBytes = toByteView(arrStream);
		const nSize = arrBytes ? arrBytes.length : 0;
		if (!arrBytes || nSize < 24) throw new Error('Invalid SmartArt data binary');

		const oFileStream = new AscCommon.FileStream(arrBytes, nSize);
		for (let nExpectedTag = 1; nExpectedTag <= 4; nExpectedTag++) {
			if (oFileStream.cur + 5 > nSize) throw new Error('Invalid SmartArt data block header');
			const nTag = oFileStream.GetUChar();
			const nLength = oFileStream.GetULong();
			if (nTag !== nExpectedTag || nLength <= 0 || oFileStream.cur + nLength > nSize) throw new Error('Invalid SmartArt data block');
			oFileStream.Seek2(oFileStream.cur + nLength);
		}
		if (oFileStream.cur !== nSize) throw new Error('Unexpected trailing bytes in SmartArt data binary');

		this.dataBin[nSmartArtType] = copyBytes(arrBytes, 0, nSize);
	};

	CSmartArtBinCache.prototype.checkLoadData = function (nSmartArtType) {
		if (!this.hasSmartArtType(nSmartArtType)) return Promise.reject(new Error('Unknown SmartArt type'));
		if (hasOwn.call(this.dataBin, nSmartArtType)) return Promise.resolve();
		if (window["NATIVE_EDITOR_ENJINE"]) return Promise.reject(new Error('SmartArt data is not preloaded'));
		if (hasOwn.call(this.dataPromises, nSmartArtType)) return this.dataPromises[nSmartArtType];
		const oThis = this;
		const sUrl = '../../../../sdkjs/common/SmartArts/SmartArtData/' + c_oAscSmartArtTypesToNameBinRelationShip[nSmartArtType] + '.bin';
		return this._loadResource(sUrl, nSmartArtType, function (arrStream) {
			oThis.initDataFromBin(nSmartArtType, arrStream);
		});
	};

	window["AscCommon"] = window.AscCommon = window["AscCommon"] || {};

	window["AscCommon"].g_oBinarySmartArts = new CSmartArtBinCache();
}(window));
