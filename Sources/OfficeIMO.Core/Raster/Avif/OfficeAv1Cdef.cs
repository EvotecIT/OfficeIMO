namespace OfficeIMO.Drawing;

/// <summary>Owns CDEF skip/index maps and an immutable snapshot of pre-CDEF samples.</summary>
internal sealed class OfficeAv1Cdef {
    // AV1 7.15.1 Cdef_Uv_Dir for 4:2:2, whose halved width turns the luma direction.
    private static readonly byte[] HalfWidthDirections={7,0,2,4,5,6,6,6};
    private readonly OfficeAv1StillFrame _frame;
    private readonly int _rows,_cols,_regions,_bits,_damping,_bitDepth;
    private readonly int[,] _strengths;
    private readonly byte[] _skip,_indices;
    private readonly int[] _partial=new int[120],_cost=new int[8];
    private readonly CancellationToken _cancellation;
    internal static long ContextBytes(OfficeAv1StillFrame frame,bool monochrome,int sb,bool sharedSnapshot=false) {
        long pixels=frame.PlaneSamples((long)((frame.Width+sb-1)/sb*sb)*((frame.Height+sb-1)/sb*sb),monochrome);
        return (sharedSnapshot?0:pixels*2)+(long)frame.MiRows*frame.MiCols+((frame.MiRows+15)/16)*((frame.MiCols+15)/16)+2048;
    }
    internal OfficeAv1Cdef(OfficeAv1StillFrame frame,bool monochrome,int sb,OfficeRasterDecodeOptions options,bool sharedSnapshot=false) {
        options.CancellationToken.ThrowIfCancellationRequested();
        if(frame.BitDepth is not (8 or 10 or 12)) throw new FormatException("Invalid AV1 CDEF bit depth.");
        if(options.RetainedManagedBytes>OfficeRasterGuards.MaxDecodedBytes-ContextBytes(frame,monochrome,sb,sharedSnapshot))
            throw new FormatException("AV1 CDEF contexts exceed retained memory.");
        if(frame.CdefBits<0 || frame.CdefBits>3 || frame.CdefDamping<3 || frame.CdefDamping>6)
            throw new FormatException("Invalid AV1 CDEF parameters.");
        _frame=frame;_bitDepth=frame.BitDepth;
        _strengths=(int[,])frame.CdefStrengths.Clone();_bits=frame.CdefBits;_damping=frame.CdefDamping+_bitDepth-8;
        for(int i=0;i<(1<<_bits);i++) for(int j=0;j<4;j++) {
            int s=_strengths[i,j];
            if((j&1)==0?(s<0 || s>15):(s!=0 && s!=1 && s!=2 && s!=4))
                throw new FormatException("Invalid AV1 CDEF strength.");
        }
        _rows=frame.MiRows;_cols=frame.MiCols;_regions=(_cols+15)/16;_cancellation=options.CancellationToken;
        _skip=new byte[checked(_rows*_cols)];_indices=new byte[((_rows+15)/16)*_regions];
        for(int i=0;i<_indices.Length;i++) _indices[i]=255;
    }
    internal void Leaf(OfficeAv1TileBlock block) {
        var b=block.Region;int index=block.Prelude.CdefIndex;
        if(index < -1 || index >= (1<<_bits)) throw new FormatException("Invalid AV1 CDEF index.");
        int endRow=Math.Min(_rows,b.MiRow+b.Height/4),endCol=Math.Min(_cols,b.MiCol+b.Width/4);
        for(int r=b.MiRow;r<endRow;r++) {
            _cancellation.ThrowIfCancellationRequested();
            for(int c=b.MiCol;c<endCol;c++) _skip[r*_cols+c]=block.Prelude.Skip?(byte)1:(byte)0;
        }
        if(index<0) return;
        for(int r=b.MiRow/16;r<=(endRow-1)/16;r++) for(int c=b.MiCol/16;c<=(endCol-1)/16;c++) {
            int slot=r*_regions+c;
            if(_indices[slot]!=255 && _indices[slot]!=index) throw new FormatException("Inconsistent AV1 CDEF region index.");
            _indices[slot]=(byte)index;
        }
    }
    /// <summary>All neighborhoods read a separately charged snapshot; modified pixels never feed later blocks.</summary>
    /// <param name="planes">Deblocked planes, filtered in place.</param>
    /// <param name="stride">Luma samples per row.</param>
    /// <param name="snapshot">An unmodified copy of the planes that restoration already keeps, or null to make one.</param>
    internal void Apply(ushort[][] planes,int stride,ushort[][]? snapshot=null) {
        var input=snapshot??new ushort[planes.Length][];
        for(int p=0;snapshot==null && p<planes.Length;p++) {
            _cancellation.ThrowIfCancellationRequested();int pitch=stride>>_frame.SubX(p);
            input[p]=new ushort[planes[p].Length];
            for(int y=0;y<planes[p].Length/pitch;y++) {
                _cancellation.ThrowIfCancellationRequested();Array.Copy(planes[p],y*pitch,input[p],y*pitch,pitch);
            }
        }
        for(int r=0;r<_rows;r+=2) {
            _cancellation.ThrowIfCancellationRequested();
            for(int c=0;c<_cols;c+=2) {
                int index=_indices[r/16*_regions+c/16];
                if(index==255 || (_skip[r*_cols+c]!=0 && _skip[r*_cols+c+1]!=0 &&
                   _skip[(r+1)*_cols+c]!=0 && _skip[(r+1)*_cols+c+1]!=0)) continue;
                int direction=OfficeAv1CdefFilter.FindDirection(input[0],stride,r*4*stride+c*4,_bitDepth,_partial,_cost,out int variance);
                for(int p=0;p<planes.Length;p++) {
                    int subX=_frame.SubX(p),subY=_frame.SubY(p),primary=_strengths[index,p==0?0:2]<<(_bitDepth-8),secondary=_strengths[index,p==0?1:3]<<(_bitDepth-8);
                    int dir=primary==0?0:subX>subY?HalfWidthDirections[direction]:direction;
                    if(p==0) primary=OfficeAv1CdefFilter.AdjustStrength(primary,variance);
                    OfficeAv1CdefFilter.Apply(input[p],planes[p],stride>>subX,c*4>>subX,r*4>>subY,8>>subX,8>>subY,
                        _cols*4>>subX,_rows*4>>subY,primary,secondary,p==0?_damping:_damping-1,dir,_bitDepth);
                }
            }
        }
    }
}
